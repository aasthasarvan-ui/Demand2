import React, { useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  Bot,
  Check,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  ClipboardList,
  Copy,
  ExternalLink,
  GripHorizontal,
  Maximize2,
  Minimize2,
  PictureInPicture2,
  Pin,
  RotateCcw,
  Undo2,
  X,
} from 'lucide-react';
import { ArchiveRecord, CleanedOrderRow, DemandMatrixData } from '../types/demand';
import {
  buildDemandMatrixFromArchiveIds,
  buildSapVl01nGridText,
  enrichMatrixOrderMetadata,
  normalizePlantCode,
  normalizeSkuKey,
} from '../utils/demandEngine';
import { COPIED_EVENT_NAME, CopiedNoticeDetail, copyTextToClipboard } from '../utils/clipboard';
import {
  getSoCopyProgress,
  normalizeSalesOrderKey,
  useCopiedSalesOrders,
} from '../utils/soCopyTracker';
import { playSoundFx } from '../utils/soundFx';

interface DocumentPictureInPictureApi {
  requestWindow: (opts?: { width?: number; height?: number }) => Promise<Window>;
  window?: Window | null;
}

function getDocPipApi(): DocumentPictureInPictureApi | undefined {
  if (typeof window === 'undefined') return undefined;
  return (window as unknown as { documentPictureInPicture?: DocumentPictureInPictureApi })
    .documentPictureInPicture;
}

function cloneStylesToPipWindow(targetWin: Window): void {
  const targetDoc = targetWin.document;
  try {
    Array.from(document.styleSheets).forEach((sheet) => {
      try {
        if (sheet.cssRules) {
          const styleEl = targetDoc.createElement('style');
          const cssText = Array.from(sheet.cssRules)
            .map((rule) => rule.cssText)
            .join('\n');
          styleEl.textContent = cssText;
          targetDoc.head.appendChild(styleEl);
        }
      } catch {
        if (sheet.href) {
          const linkEl = targetDoc.createElement('link');
          linkEl.rel = 'stylesheet';
          linkEl.href = sheet.href;
          targetDoc.head.appendChild(linkEl);
        }
      }
    });
  } catch {
    // ignore stylesheet sync errors
  }

  const baseStyle = targetDoc.createElement('style');
  baseStyle.textContent = `
    html, body {
      margin: 0;
      padding: 0;
      background: #f8fafc;
      font-family: ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    }
    * { box-sizing: border-box; }
  `;
  targetDoc.head.appendChild(baseStyle);
}

interface FloatingSapPunchStripProps {
  open: boolean;
  onClose: () => void;
  matrix: DemandMatrixData | null;
  archive?: ArchiveRecord[];
  cleanedData?: CleanedOrderRow[];
  materialSlocs?: Record<string, string>;
  onOpenMarkObd?: (demandId?: string) => void;
  onOpenFioriBot?: () => void;
  onOpenDemandView?: () => void;
  onLoadDemand?: (demandId: string) => void;
  onOpenSapPunchSheet?: () => void;
}

interface SoPunchGroup {
  soKey: string;
  salesOrder: string;
  partyLabel: string;
  agNo: string;
  drCode: string;
  totalQty: number;
  lines: Array<{
    itemNo: string;
    materialCode: string;
    productDescription: string;
    qty: number;
    sloc: string;
    plant: string;
  }>;
}

const POS_STORAGE_KEY = 'gaadidispatch_floating_sap_strip_pos_v1';
const DEFAULT_WIDTH = 384;
const DEFAULT_MIN_HEIGHT = 120;
const HEADER_VISIBLE_HEIGHT = 52;

function clampStripPosition(
  x: number,
  y: number,
  widgetWidth = DEFAULT_WIDTH,
  _widgetHeight = DEFAULT_MIN_HEIGHT,
  viewportWidth = typeof window !== 'undefined' ? window.innerWidth : 1280,
  viewportHeight = typeof window !== 'undefined' ? window.innerHeight : 720
): { x: number; y: number } {
  const pad = 8;
  const effW = Math.min(
    Math.max(240, widgetWidth || DEFAULT_WIDTH),
    Math.max(240, viewportWidth - pad * 2)
  );
  const minX = pad;
  const maxX = Math.max(pad, viewportWidth - effW - pad);
  const maxY = Math.max(pad, viewportHeight - HEADER_VISIBLE_HEIGHT);
  return {
    x: Math.min(maxX, Math.max(minX, Math.round(x))),
    y: Math.min(maxY, Math.max(pad, Math.round(y))),
  };
}

function getDefaultPosition(): { x: number; y: number } {
  if (typeof window === 'undefined') return { x: 24, y: 140 };
  try {
    const raw = window.localStorage.getItem(POS_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as { x?: number; y?: number };
      if (typeof parsed.x === 'number' && typeof parsed.y === 'number') {
        return clampStripPosition(parsed.x, parsed.y);
      }
    }
  } catch {
    // ignore storage errors
  }
  return clampStripPosition(window.innerWidth - DEFAULT_WIDTH - 24, 140);
}

export const FloatingSapPunchStrip: React.FC<FloatingSapPunchStripProps> = ({
  open,
  onClose,
  matrix,
  archive = [],
  cleanedData = [],
  materialSlocs = {},
  onOpenMarkObd,
  onOpenFioriBot,
  onOpenDemandView,
  onLoadDemand,
  onOpenSapPunchSheet,
}) => {
  const [pos, setPos] = useState<{ x: number; y: number }>(() => getDefaultPosition());
  const [minimized, setMinimized] = useState(false);
  const [selectedDemandId, setSelectedDemandId] = useState<string>('');
  const [pendingOnlyDemands, setPendingOnlyDemands] = useState(false);
  const [manualSoKey, setManualSoKey] = useState<string>('');
  const [recentCopyTag, setRecentCopyTag] = useState<string>('');
  const [pipTarget, setPipTarget] = useState<{ win: Window; container: HTMLElement } | null>(null);
  const [pipNotice, setPipNotice] = useState<string>('');

  const { copiedSos, markCopied, markManyCopied, resetCopied } = useCopiedSalesOrders();

  const widgetRef = useRef<HTMLDivElement | null>(null);
  const pipWindowRef = useRef<Window | null>(null);
  const livePosRef = useRef<{ x: number; y: number }>(pos);
  livePosRef.current = pos;

  const isDraggingRef = useRef<boolean>(false);
  const dragCleanupRef = useRef<(() => void) | null>(null);
  const pipSupported = Boolean(getDocPipApi()?.requestWindow);

  // Build ordered list of switchable demands (Archive demands + Current unsaved draft if any)
  const allDemandChoices = useMemo(() => {
    interface StripDemandChoice {
      demandId: string;
      colorCode: string;
      vehicleNo: string;
      totalBags: number;
      soCount: number;
      obdState: 'OPEN' | 'PARTIAL' | 'PUNCHED';
      isCurrent: boolean;
      isDraft: boolean;
    }

    const byId = new Map<
      string,
      {
        demandId: string;
        colorCode: string;
        vehicleNo: string;
        totalBags: number;
        soSet: Set<string>;
        punchedCount: number;
        lineCount: number;
      }
    >();
    const order: string[] = [];

    for (const rec of archive) {
      const did = (rec.demandId || '').trim();
      if (!did) continue;
      let entry = byId.get(did);
      if (!entry) {
        entry = {
          demandId: did,
          colorCode: (rec.colorCode || '').trim().toUpperCase(),
          vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
          totalBags: 0,
          soSet: new Set<string>(),
          punchedCount: 0,
          lineCount: 0,
        };
        byId.set(did, entry);
        order.push(did);
      }
      entry.totalBags += Number(rec.qty) || 0;
      entry.lineCount += 1;
      const soKey = normalizeSalesOrderKey(rec.salesOrder);
      if (soKey) entry.soSet.add(soKey);
      if ((rec.sapObdNo || '').trim() || /SAP\s*PUNCHED|BILLED/i.test(rec.status || '')) {
        entry.punchedCount += 1;
      }
    }

    const currentSingleId =
      matrix && !matrix.isMultiDemand ? (matrix.demandId || '').trim() : '';

    const list: StripDemandChoice[] = order.map((did) => {
      const e = byId.get(did)!;
      const obdState: 'OPEN' | 'PARTIAL' | 'PUNCHED' =
        e.punchedCount === 0
          ? 'OPEN'
          : e.punchedCount >= e.lineCount
          ? 'PUNCHED'
          : 'PARTIAL';
      return {
        demandId: e.demandId,
        colorCode: e.colorCode || '—',
        vehicleNo: e.vehicleNo || '—',
        totalBags: Math.round(e.totalBags * 100) / 100,
        soCount: e.soSet.size,
        obdState,
        isCurrent: Boolean(currentSingleId && currentSingleId.toUpperCase() === did.toUpperCase()),
        isDraft: false,
      };
    });

    if (currentSingleId && !byId.has(currentSingleId)) {
      const soSet = new Set<string>();
      let draftBags = 0;
      for (const row of matrix!.rows) {
        const sk = normalizeSalesOrderKey(row.salesOrder);
        if (sk) soSet.add(sk);
        for (const prod of matrix!.products) {
          draftBags += Number(row.quantities[prod.key]) || 0;
        }
      }
      list.push({
        demandId: currentSingleId,
        colorCode: (matrix!.colorCode || 'DRAFT').trim().toUpperCase(),
        vehicleNo: (matrix!.vehicleNo || '—').trim().toUpperCase(),
        totalBags: Math.round(draftBags * 100) / 100,
        soCount: soSet.size,
        obdState: 'OPEN',
        isCurrent: true,
        isDraft: true,
      });
    }

    return list;
  }, [archive, matrix]);

  const demandChoices = useMemo(() => {
    if (!pendingOnlyDemands) return allDemandChoices;
    const filtered = allDemandChoices.filter((d) => d.obdState !== 'PUNCHED' || d.isCurrent);
    return filtered.length > 0 ? filtered : allDemandChoices;
  }, [allDemandChoices, pendingOnlyDemands]);

  // Keep synced with currentMatrix whenever the user loads/generates a new demand in main app
  useEffect(() => {
    setSelectedDemandId('');
    setManualSoKey('');
  }, [matrix?.demandId]);

  const effectiveDemandId = useMemo(() => {
    if (selectedDemandId && allDemandChoices.some((d) => d.demandId === selectedDemandId)) {
      return selectedDemandId;
    }
    if (matrix && !matrix.isMultiDemand && matrix.demandId) {
      return matrix.demandId;
    }
    if (demandChoices.length > 0) {
      return demandChoices[demandChoices.length - 1].demandId;
    }
    return '';
  }, [selectedDemandId, allDemandChoices, matrix, demandChoices]);

  const activeDemandChoiceIdx = useMemo(
    () => demandChoices.findIndex((d) => d.demandId === effectiveDemandId),
    [demandChoices, effectiveDemandId]
  );

  const isViewingDifferentDemand = Boolean(
    effectiveDemandId &&
      matrix &&
      !matrix.isMultiDemand &&
      matrix.demandId &&
      effectiveDemandId.toUpperCase() !== matrix.demandId.toUpperCase()
  );

  const effectiveMatrix = useMemo<DemandMatrixData | null>(() => {
    if (!effectiveDemandId) return matrix && !matrix.isMultiDemand ? matrix : null;
    if (
      matrix &&
      !matrix.isMultiDemand &&
      matrix.demandId &&
      matrix.demandId.toUpperCase() === effectiveDemandId.toUpperCase()
    ) {
      return matrix;
    }
    const rebuilt = buildDemandMatrixFromArchiveIds(archive, [effectiveDemandId]);
    if (!rebuilt) return null;
    return enrichMatrixOrderMetadata(rebuilt, cleanedData, archive);
  }, [effectiveDemandId, matrix, archive, cleanedData]);

  const soGroups = useMemo<SoPunchGroup[]>(() => {
    if (!effectiveMatrix || effectiveMatrix.rows.length === 0) return [];
    const map = new Map<string, SoPunchGroup>();
    const order: string[] = [];

    for (const row of effectiveMatrix.rows) {
      const rawSo = (row.salesOrder || '').trim();
      const soKey = normalizeSalesOrderKey(rawSo);
      if (!soKey) continue;

      let group = map.get(soKey);
      if (!group) {
        group = {
          soKey,
          salesOrder: rawSo,
          partyLabel: row.partyName || row.drCode || rawSo,
          agNo: row.agNo || '',
          drCode: row.drCode || '',
          totalQty: 0,
          lines: [],
        };
        map.set(soKey, group);
        order.push(soKey);
      }

      for (const prod of effectiveMatrix.products) {
        const qty = Number(row.quantities[prod.key]) || 0;
        if (qty <= 0) continue;
        const matUp = prod.materialCode.trim().toUpperCase();
        const sloc = materialSlocs[matUp] || materialSlocs[normalizeSkuKey(matUp)] || 'FG01';
        const plant = normalizePlantCode(row.plantCodes?.[prod.key] || row.plantCode);
        group.totalQty += qty;
        group.lines.push({
          itemNo: (row.lineItemNos?.[prod.key] || '').trim(),
          materialCode: prod.materialCode || '',
          productDescription: prod.productDescription || prod.materialCode || '',
          qty,
          sloc,
          plant,
        });
      }
    }

    return order.map((k) => map.get(k)!);
  }, [effectiveMatrix, materialSlocs]);

  const orderedSoKeys = useMemo(() => soGroups.map((g) => g.soKey), [soGroups]);
  const progress = useMemo(
    () => getSoCopyProgress(orderedSoKeys, copiedSos),
    [orderedSoKeys, copiedSos]
  );

  // Reset SO stepper when switching between demands inside the strip
  useEffect(() => {
    setManualSoKey('');
  }, [effectiveDemandId]);

  const activeGroupIndex = useMemo(() => {
    if (soGroups.length === 0) return -1;
    if (manualSoKey) {
      const found = soGroups.findIndex((g) => g.soKey === manualSoKey);
      if (found >= 0) return found;
    }
    if (progress.nextSo) {
      const nextIdx = soGroups.findIndex((g) => g.soKey === progress.nextSo);
      if (nextIdx >= 0) return nextIdx;
    }
    return 0;
  }, [soGroups, manualSoKey, progress.nextSo]);

  const activeGroup = activeGroupIndex >= 0 ? soGroups[activeGroupIndex] : null;

  // Viewport clamping on open / minimize / resize
  useEffect(() => {
    if (!open) return;
    const clampToWidget = () => {
      if (isDraggingRef.current) return;
      const el = widgetRef.current;
      const w = el?.offsetWidth || DEFAULT_WIDTH;
      const h = el?.offsetHeight || DEFAULT_MIN_HEIGHT;
      setPos((prev) => {
        const next = clampStripPosition(prev.x, prev.y, w, h);
        livePosRef.current = next;
        if (next.x === prev.x && next.y === prev.y) return prev;
        return next;
      });
    };
    const rafId = window.requestAnimationFrame(clampToWidget);
    window.addEventListener('resize', clampToWidget);
    return () => {
      window.cancelAnimationFrame(rafId);
      window.removeEventListener('resize', clampToWidget);
    };
  }, [open, minimized]);

  useEffect(() => {
    if (!open && dragCleanupRef.current) {
      dragCleanupRef.current();
    }
    return () => {
      if (dragCleanupRef.current) {
        dragCleanupRef.current();
      }
    };
  }, [open]);

  const closePipWindow = () => {
    const win = pipWindowRef.current;
    pipWindowRef.current = null;
    setPipTarget(null);
    if (win && !win.closed) {
      try {
        win.close();
      } catch {
        // ignore close errors
      }
    }
  };

  useEffect(() => {
    if (!open && pipWindowRef.current) {
      closePipWindow();
    }
  }, [open]);

  useEffect(() => {
    return () => {
      if (pipWindowRef.current && !pipWindowRef.current.closed) {
        try {
          pipWindowRef.current.close();
        } catch {
          // ignore
        }
      }
      pipWindowRef.current = null;
    };
  }, []);

  useEffect(() => {
    if (pipTarget?.win && !pipTarget.win.closed) {
      pipTarget.win.document.title =
        effectiveMatrix && !effectiveMatrix.isMultiDemand
          ? `SAP Quick-Punch · ${effectiveMatrix.colorCode} (${effectiveMatrix.vehicleNo})`
          : 'SAP Quick-Punch (Always on Top)';
    }
  }, [pipTarget, effectiveMatrix]);

  const handleTogglePip = async () => {
    setPipNotice('');
    if (pipTarget && !pipTarget.win.closed) {
      closePipWindow();
      return;
    }

    const api = getDocPipApi();
    if (!api || typeof api.requestWindow !== 'function') {
      setPipNotice(
        'Always-on-Top Pop-Out sirf desktop Chrome/Edge (v116+) me chalta hai. Standalone Chrome tab me app kholein.'
      );
      return;
    }

    try {
      const pipWin = await api.requestWindow({ width: 410, height: 575 });
      pipWin.document.title =
        effectiveMatrix && !effectiveMatrix.isMultiDemand
          ? `SAP Quick-Punch · ${effectiveMatrix.colorCode} (${effectiveMatrix.vehicleNo})`
          : 'SAP Quick-Punch (Always on Top)';
      cloneStylesToPipWindow(pipWin);
      const container = pipWin.document.createElement('div');
      container.id = 'gd-pip-sap-strip-root';
      container.className = 'w-full min-h-screen bg-white text-xs';
      pipWin.document.body.appendChild(container);

      const handlePageHide = () => {
        pipWindowRef.current = null;
        setPipTarget(null);
      };
      pipWin.addEventListener('pagehide', handlePageHide, { once: true });

      pipWindowRef.current = pipWin;
      setMinimized(false);
      setPipTarget({ win: pipWin, container });
      playSoundFx('scanner_beep');
    } catch (err) {
      const msg = err instanceof Error ? err.message : '';
      const inIframe = typeof window !== 'undefined' && window.self !== window.top;
      setPipNotice(
        inIframe
          ? 'Preview iframe me browser ne Pop-Out block kiya hai. Is app ko direct Chrome/Edge tab me kholne par "Always on Top" window SAP HANA ke upar chipak kar khulegi.'
          : msg
          ? `Pop-Out open nahi ho paya (${msg}). Direct Chrome/Edge tab me try karein.`
          : 'Pop-Out browser policy se blocked hai. Direct Chrome/Edge tab me kholein.'
      );
    }
  };

  const beginDragSession = (
    startClientX: number,
    startClientY: number,
    mode: 'pointer' | 'mouse',
    pointerId?: number
  ) => {
    if (dragCleanupRef.current) {
      dragCleanupRef.current();
    }
    isDraggingRef.current = true;
    const startPosX = livePosRef.current.x;
    const startPosY = livePosRef.current.y;
    const elWidth = widgetRef.current?.offsetWidth || DEFAULT_WIDTH;
    const elHeight = widgetRef.current?.offsetHeight || DEFAULT_MIN_HEIGHT;
    let rafId = 0;
    let pendingTarget = { x: startPosX, y: startPosY };

    const applyTransformNow = () => {
      rafId = 0;
      livePosRef.current = pendingTarget;
      if (widgetRef.current) {
        widgetRef.current.style.transform = `translate3d(${pendingTarget.x}px, ${pendingTarget.y}px, 0)`;
      }
      setPos(pendingTarget);
    };

    const handleMoveCoords = (clientX: number, clientY: number) => {
      pendingTarget = clampStripPosition(
        startPosX + (clientX - startClientX),
        startPosY + (clientY - startClientY),
        elWidth,
        elHeight
      );
      if (!rafId) rafId = window.requestAnimationFrame(applyTransformNow);
    };

    const onPointerMove = (ev: PointerEvent) => {
      if (pointerId !== undefined && ev.pointerId !== pointerId) return;
      handleMoveCoords(ev.clientX, ev.clientY);
    };
    const onMouseMove = (ev: MouseEvent) => handleMoveCoords(ev.clientX, ev.clientY);

    let dragFinished = false;
    const detachAll = () => {
      if (rafId) {
        window.cancelAnimationFrame(rafId);
        applyTransformNow();
      }
      isDraggingRef.current = false;
      dragCleanupRef.current = null;
      window.removeEventListener('pointermove', onPointerMove, true);
      window.removeEventListener('pointerup', onPointerEnd, true);
      window.removeEventListener('pointercancel', onPointerEnd, true);
      document.removeEventListener('pointermove', onPointerMove, true);
      document.removeEventListener('pointerup', onPointerEnd, true);
      document.removeEventListener('pointercancel', onPointerEnd, true);
      window.removeEventListener('mousemove', onMouseMove, true);
      window.removeEventListener('mouseup', onMouseEnd, true);
      document.removeEventListener('mousemove', onMouseMove, true);
      document.removeEventListener('mouseup', onMouseEnd, true);
      window.removeEventListener('blur', onWindowBlur);
      document.body.style.userSelect = '';
    };

    const finishAndPersist = () => {
      if (dragFinished) return;
      dragFinished = true;
      detachAll();
      const committed = livePosRef.current;
      setPos(committed);
      try {
        window.localStorage.setItem(POS_STORAGE_KEY, JSON.stringify(committed));
      } catch {
        // ignore
      }
    };

    function onPointerEnd(ev: PointerEvent) {
      if (pointerId !== undefined && ev.pointerId !== pointerId) return;
      finishAndPersist();
    }
    function onMouseEnd() {
      finishAndPersist();
    }
    function onWindowBlur() {
      finishAndPersist();
    }

    dragCleanupRef.current = () => {
      dragFinished = true;
      detachAll();
    };

    document.body.style.userSelect = 'none';
    if (mode === 'pointer') {
      window.addEventListener('pointermove', onPointerMove, true);
      window.addEventListener('pointerup', onPointerEnd, true);
      window.addEventListener('pointercancel', onPointerEnd, true);
      document.addEventListener('pointermove', onPointerMove, true);
      document.addEventListener('pointerup', onPointerEnd, true);
      document.addEventListener('pointercancel', onPointerEnd, true);
    } else {
      window.addEventListener('mousemove', onMouseMove, true);
      window.addEventListener('mouseup', onMouseEnd, true);
      document.addEventListener('mousemove', onMouseMove, true);
      document.addEventListener('mouseup', onMouseEnd, true);
    }
    window.addEventListener('blur', onWindowBlur);
  };

  const handleStartDrag = (e: React.PointerEvent<HTMLDivElement>) => {
    if ((e.target as HTMLElement).closest('button, input, select, a, label')) return;
    if (e.pointerType === 'mouse' && e.button !== 0) return;
    e.preventDefault();
    try {
      e.currentTarget.setPointerCapture?.(e.pointerId);
    } catch {
      // ignore
    }
    beginDragSession(e.clientX, e.clientY, 'pointer', e.pointerId);
  };

  const handleStartMouseDragFallback = (e: React.MouseEvent<HTMLDivElement>) => {
    if (isDraggingRef.current) return;
    if ((e.target as HTMLElement).closest('button, input, select, a, label')) return;
    if (e.button !== 0) return;
    e.preventDefault();
    beginDragSession(e.clientX, e.clientY, 'mouse');
  };

  const resetPosition = () => {
    const elWidth = widgetRef.current?.offsetWidth || DEFAULT_WIDTH;
    const elHeight = widgetRef.current?.offsetHeight || DEFAULT_MIN_HEIGHT;
    const next = clampStripPosition(window.innerWidth - elWidth - 24, 140, elWidth, elHeight);
    livePosRef.current = next;
    setPos(next);
    try {
      window.localStorage.setItem(POS_STORAGE_KEY, JSON.stringify(next));
    } catch {
      // ignore
    }
  };

  const flashCopied = (tag: string) => {
    setRecentCopyTag(tag);
    window.setTimeout(() => {
      setRecentCopyTag((cur) => (cur === tag ? '' : cur));
    }, 1500);
  };

  const copyFromActiveContext = async (text: string, label: string): Promise<boolean> => {
    const clean = text ?? '';
    if (!clean) return false;

    const notifyCopied = () => {
      if (typeof window !== 'undefined' && label) {
        const firstLine = clean.split('\n')[0] || '';
        const lineCount = clean.split('\n').length;
        const preview =
          lineCount > 1
            ? `${lineCount} lines copied`
            : firstLine.length > 42
            ? `${firstLine.slice(0, 42)}…`
            : firstLine;
        window.dispatchEvent(
          new CustomEvent<CopiedNoticeDetail>(COPIED_EVENT_NAME, {
            detail: { label, preview },
          })
        );
      }
    };

    const pipWin = pipWindowRef.current || pipTarget?.win;
    if (pipWin && !pipWin.closed) {
      try {
        if (
          pipWin.navigator?.clipboard &&
          typeof pipWin.navigator.clipboard.writeText === 'function'
        ) {
          await pipWin.navigator.clipboard.writeText(clean);
          notifyCopied();
          return true;
        }
      } catch {
        // fallback to pip document execCommand below
      }
      try {
        const ta = pipWin.document.createElement('textarea');
        ta.value = clean;
        ta.setAttribute('readonly', '');
        ta.style.position = 'fixed';
        ta.style.top = '-9999px';
        ta.style.left = '-9999px';
        ta.style.opacity = '0';
        pipWin.document.body.appendChild(ta);
        ta.focus();
        ta.select();
        ta.setSelectionRange(0, clean.length);
        const copied = pipWin.document.execCommand('copy');
        pipWin.document.body.removeChild(ta);
        if (copied) {
          notifyCopied();
          return true;
        }
      } catch {
        // fallback to parent helper
      }
    }
    return copyTextToClipboard(clean, label);
  };

  const handleCopyOneSo = async (group: SoPunchGroup, advanceNext = true) => {
    const ok = await copyFromActiveContext(group.salesOrder, `SO ${group.salesOrder}`);
    if (!ok) return;
    markCopied(group.soKey);
    if (advanceNext) {
      setManualSoKey('');
    }
    playSoundFx('scanner_beep');
    flashCopied(`so:${group.soKey}`);
  };

  const handleCopyNextUncopiedSo = async () => {
    if (soGroups.length === 0) return;
    // Prefer currently focused uncopied SO if manually stepped, else next uncopied in order
    let targetGroup: SoPunchGroup | null = null;
    if (activeGroup && !copiedSos.has(activeGroup.soKey)) {
      targetGroup = activeGroup;
    } else if (progress.nextSo) {
      targetGroup = soGroups.find((g) => g.soKey === progress.nextSo) || null;
    }
    if (!targetGroup) {
      flashCopied('all_done_already');
      return;
    }
    await handleCopyOneSo(targetGroup, true);
  };

  const handleCopyGroupLines = async (group: SoPunchGroup) => {
    if (group.lines.length === 0) return;
    const tsv = group.lines
      .map((l) => [l.materialCode, String(l.qty), l.sloc].join('\t'))
      .join('\n');
    const ok = await copyFromActiveContext(
      tsv,
      `VL01N Items (${group.salesOrder} · ${group.lines.length} lines)`
    );
    if (ok) {
      playSoundFx('scanner_beep');
      flashCopied(`lines:${group.soKey}`);
    }
  };

  const handleCopyAllSos = async () => {
    if (soGroups.length === 0) return;
    const list = soGroups.map((g) => g.salesOrder);
    const ok = await copyFromActiveContext(list.join('\n'), `All Sales Orders (${list.length})`);
    if (ok) {
      markManyCopied(list);
      setManualSoKey('');
      playSoundFx('scanner_beep');
      flashCopied('all_sos');
    }
  };

  const handleCopyFullVl01n = async () => {
    if (!effectiveMatrix) return;
    const text = buildSapVl01nGridText(effectiveMatrix, materialSlocs);
    const ok = await copyFromActiveContext(text, 'SAP VL01N Grid');
    if (ok) {
      playSoundFx('scanner_beep');
      flashCopied('vl01n');
    }
  };

  const handleCopyAppUrl = async () => {
    if (typeof window === 'undefined') return;
    const url = window.location.href;
    const ok = await copyFromActiveContext(url, 'App URL');
    if (ok) {
      flashCopied('app_url');
    }
  };

  // Live ref for keyboard shortcuts inside Document PiP Pop-Out window & focused Floating Strip
  const shortcutStateRef = useRef({
    soGroups,
    activeGroup,
    activeGroupIndex,
    orderedSoKeys,
    demandChoices,
    activeDemandChoiceIdx,
    effectiveDemandId,
    isViewingDifferentDemand,
    handleCopyNextUncopiedSo,
    handleCopyAllSos,
    handleCopyGroupLines,
    handleCopyFullVl01n,
    resetCopied,
    onOpenMarkObd,
  });
  shortcutStateRef.current = {
    soGroups,
    activeGroup,
    activeGroupIndex,
    orderedSoKeys,
    demandChoices,
    activeDemandChoiceIdx,
    effectiveDemandId,
    isViewingDifferentDemand,
    handleCopyNextUncopiedSo,
    handleCopyAllSos,
    handleCopyGroupLines,
    handleCopyFullVl01n,
    resetCopied,
    onOpenMarkObd,
  };

  // Bind keyboard shortcuts directly on the Pop-Out (Document PiP) window so Alt+N / Alt+C / Alt+Shift+Z work seamlessly
  useEffect(() => {
    if (!open || !pipTarget?.win || pipTarget.win.closed) return;
    const pipWin = pipTarget.win;

    const handlePipKeyDown = (e: KeyboardEvent) => {
      if (e.ctrlKey || e.metaKey) return;
      const st = shortcutStateRef.current;
      const key = (e.key || '').toLowerCase();
      const code = e.code || '';

      if (e.altKey) {
        if (e.shiftKey) {
          if (key === 'z' || code === 'KeyZ') {
            e.preventDefault();
            e.stopPropagation();
            if (st.orderedSoKeys.length > 0) {
              st.resetCopied(st.orderedSoKeys);
              setManualSoKey('');
              flashCopied('reset_marks');
            }
            return;
          }
          if (key === 'l' || code === 'KeyL') {
            e.preventDefault();
            e.stopPropagation();
            void st.handleCopyFullVl01n();
            return;
          }
          return;
        }

        if (key === 'n' || code === 'KeyN') {
          e.preventDefault();
          e.stopPropagation();
          void st.handleCopyNextUncopiedSo();
          return;
        }
        if (key === 'c' || code === 'KeyC') {
          e.preventDefault();
          e.stopPropagation();
          void st.handleCopyAllSos();
          return;
        }
        if (key === 'l' || code === 'KeyL') {
          e.preventDefault();
          e.stopPropagation();
          if (st.activeGroup) {
            void st.handleCopyGroupLines(st.activeGroup);
          }
          return;
        }
        if (key === 'o' || code === 'KeyO') {
          if (st.onOpenMarkObd) {
            e.preventDefault();
            e.stopPropagation();
            try {
              window.focus();
            } catch {
              // ignore
            }
            st.onOpenMarkObd(st.effectiveDemandId || undefined);
          }
          return;
        }
        if ((e.key === 'ArrowLeft' || code === 'ArrowLeft') && st.soGroups.length > 1) {
          e.preventDefault();
          e.stopPropagation();
          const cur = st.activeGroupIndex >= 0 ? st.activeGroupIndex : 0;
          const prevIdx = (cur - 1 + st.soGroups.length) % st.soGroups.length;
          setManualSoKey(st.soGroups[prevIdx].soKey);
          return;
        }
        if ((e.key === 'ArrowRight' || code === 'ArrowRight') && st.soGroups.length > 1) {
          e.preventDefault();
          e.stopPropagation();
          const cur = st.activeGroupIndex >= 0 ? st.activeGroupIndex : 0;
          const nextIdx = (cur + 1) % st.soGroups.length;
          setManualSoKey(st.soGroups[nextIdx].soKey);
          return;
        }
        if (
          (e.key === 'PageUp' || code === 'PageUp' || code === 'BracketLeft') &&
          st.demandChoices.length > 1
        ) {
          e.preventDefault();
          e.stopPropagation();
          const cur = st.activeDemandChoiceIdx >= 0 ? st.activeDemandChoiceIdx : 0;
          const prevIdx = (cur - 1 + st.demandChoices.length) % st.demandChoices.length;
          setSelectedDemandId(st.demandChoices[prevIdx].demandId);
          return;
        }
        if (
          (e.key === 'PageDown' || code === 'PageDown' || code === 'BracketRight') &&
          st.demandChoices.length > 1
        ) {
          e.preventDefault();
          e.stopPropagation();
          const cur = st.activeDemandChoiceIdx >= 0 ? st.activeDemandChoiceIdx : 0;
          const nextIdx = (cur + 1) % st.demandChoices.length;
          setSelectedDemandId(st.demandChoices[nextIdx].demandId);
          return;
        }
      }
    };

    pipWin.addEventListener('keydown', handlePipKeyDown, true);
    return () => {
      pipWin.removeEventListener('keydown', handlePipKeyDown, true);
    };
  }, [open, pipTarget]);

  // Also intercept Alt+N / Alt+C / Alt+Shift+Z on main window when the Floating Strip is focused or viewing another demand
  useEffect(() => {
    if (!open || pipTarget?.win) return;
    const handleInPageStripKeyDown = (e: KeyboardEvent) => {
      if (!e.altKey || e.ctrlKey || e.metaKey) return;
      const st = shortcutStateRef.current;
      const focusedInsideStrip = Boolean(
        widgetRef.current &&
          document.activeElement &&
          widgetRef.current.contains(document.activeElement)
      );
      if (!focusedInsideStrip && !st.isViewingDifferentDemand) return;
      if (st.soGroups.length === 0) return;

      const key = (e.key || '').toLowerCase();
      const code = e.code || '';

      if (e.shiftKey && (key === 'z' || code === 'KeyZ')) {
        e.preventDefault();
        e.stopImmediatePropagation();
        st.resetCopied(st.orderedSoKeys);
        setManualSoKey('');
        flashCopied('reset_marks');
        return;
      }
      if (!e.shiftKey && (key === 'n' || code === 'KeyN')) {
        e.preventDefault();
        e.stopImmediatePropagation();
        void st.handleCopyNextUncopiedSo();
        return;
      }
      if (!e.shiftKey && (key === 'c' || code === 'KeyC')) {
        e.preventDefault();
        e.stopImmediatePropagation();
        void st.handleCopyAllSos();
      }
    };
    window.addEventListener('keydown', handleInPageStripKeyDown, true);
    return () => {
      window.removeEventListener('keydown', handleInPageStripKeyDown, true);
    };
  }, [open, pipTarget]);

  if (!open) return null;

  const isPipActive = Boolean(pipTarget && !pipTarget.win.closed);

  const renderStripBody = (insidePip: boolean) => (
    <div className="p-3 space-y-2.5">
      {pipNotice && (
        <div className="p-2 rounded-md border border-amber-300 bg-amber-50 text-[11px] text-amber-950 space-y-1.5">
          <div>{pipNotice}</div>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() => void handleCopyAppUrl()}
              className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-white border border-amber-300 hover:bg-amber-100 text-amber-950 font-semibold text-[10px]"
            >
              <Copy className="w-3 h-3" />
              {recentCopyTag === 'app_url' ? 'URL Copied!' : 'Copy App URL'}
            </button>
            <button
              type="button"
              onClick={() => setPipNotice('')}
              className="px-2 py-0.5 text-[10px] font-medium text-amber-800 hover:underline"
            >
              Dismiss
            </button>
          </div>
        </div>
      )}
      {/* Demand Switcher Bar: Pichla / Dropdown / Agla Demand (Bina Current Planning Change Kiye) */}
      {demandChoices.length > 0 && (
        <div className="p-2 rounded-lg bg-slate-50 border border-slate-200 space-y-1.5">
          <div className="flex items-center gap-1">
            <button
              type="button"
              disabled={demandChoices.length <= 1}
              onClick={() => {
                const cur = activeDemandChoiceIdx >= 0 ? activeDemandChoiceIdx : 0;
                const prevIdx = (cur - 1 + demandChoices.length) % demandChoices.length;
                setSelectedDemandId(demandChoices[prevIdx].demandId);
              }}
              title="Pichla Demand select karein"
              className="px-1.5 py-1 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-semibold inline-flex items-center gap-0.5 text-[10.5px] disabled:opacity-40 shrink-0"
            >
              <ChevronLeft className="w-3 h-3" />
              <span>Pichla</span>
            </button>
            <select
              value={effectiveDemandId}
              onChange={(e) => setSelectedDemandId(e.target.value)}
              title="Kisi bhi Demand ko select karke uska Sales Order copy karein"
              className="flex-1 min-w-0 px-2 py-1 text-[11px] font-mono-num font-semibold border border-slate-300 rounded bg-white text-slate-900 focus:outline-none focus:ring-1 focus:ring-blue-600"
            >
              {demandChoices.map((d) => {
                const tag =
                  d.obdState === 'PUNCHED'
                    ? '✓ OBD'
                    : d.obdState === 'PARTIAL'
                    ? 'Partial'
                    : 'Open';
                const curStar = d.isCurrent ? '★ ' : '';
                return (
                  <option key={d.demandId} value={d.demandId}>
                    {curStar}
                    {d.colorCode} · {d.vehicleNo} · {d.totalBags}b ({d.soCount} SO · {tag})
                  </option>
                );
              })}
            </select>
            <button
              type="button"
              disabled={demandChoices.length <= 1}
              onClick={() => {
                const cur = activeDemandChoiceIdx >= 0 ? activeDemandChoiceIdx : 0;
                const nextIdx = (cur + 1) % demandChoices.length;
                setSelectedDemandId(demandChoices[nextIdx].demandId);
              }}
              title="Agla Demand select karein"
              className="px-1.5 py-1 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-semibold inline-flex items-center gap-0.5 text-[10.5px] disabled:opacity-40 shrink-0"
            >
              <span>Agla</span>
              <ChevronRight className="w-3 h-3" />
            </button>
          </div>
          <div className="flex flex-wrap items-center justify-between gap-1.5 text-[10px] text-slate-600">
            <div className="flex items-center gap-2">
              <span className="font-mono-num font-semibold text-slate-700">
                Demand {activeDemandChoiceIdx >= 0 ? activeDemandChoiceIdx + 1 : 1}/
                {demandChoices.length}
              </span>
              <label className="inline-flex items-center gap-1 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={pendingOnlyDemands}
                  onChange={(e) => setPendingOnlyDemands(e.target.checked)}
                  className="rounded border-slate-300 text-blue-700"
                />
                <span>Pending OBD only</span>
              </label>
            </div>
            <div className="flex items-center gap-1">
              {isViewingDifferentDemand && (
                <>
                  <button
                    type="button"
                    onClick={() => setSelectedDemandId('')}
                    title="Wapas Current Demand par aayein"
                    className="px-1.5 py-0.5 rounded bg-blue-50 border border-blue-300 text-blue-800 hover:bg-blue-100 font-semibold"
                  >
                    ↩ Current
                  </button>
                  {onLoadDemand && (
                    <button
                      type="button"
                      onClick={() => {
                        if (insidePip) {
                          try {
                            window.focus();
                          } catch {
                            // ignore
                          }
                        }
                        onLoadDemand(effectiveDemandId);
                      }}
                      title="Is demand ko Demand View mein open karein"
                      className="px-1.5 py-0.5 rounded bg-white border border-slate-300 text-slate-700 hover:bg-slate-100 font-medium"
                    >
                      Open
                    </button>
                  )}
                </>
              )}
            </div>
          </div>
        </div>
      )}

          {!effectiveMatrix || effectiveMatrix.isMultiDemand || soGroups.length === 0 ? (
            <div className="p-3 rounded-lg border border-dashed border-slate-300 bg-slate-50 text-center space-y-2">
              <div className="text-slate-700 font-medium">
                {effectiveMatrix?.isMultiDemand
                  ? 'All-Merged view active. Upar dropdown se koi Single Demand select karein.'
                  : 'Koi active Demand load nahi hai (Quick Input ya Archive se ek gaadi kholein).'}
              </div>
              {onOpenDemandView && (
                <button
                  type="button"
                  onClick={onOpenDemandView}
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-blue-700 hover:bg-blue-800 text-white rounded"
                >
                  Open Demand View
                  <ExternalLink className="w-3 h-3" />
                </button>
              )}
            </div>
          ) : (
            <>
              {/* Progress Bar + Prev / Next SO Stepper */}
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-2 font-mono-num text-[11px]">
                  <span className="font-semibold text-slate-700">
                    Copied{' '}
                    <strong className="text-emerald-700">
                      {progress.copiedCount}/{progress.totalCount}
                    </strong>
                  </span>
                  {progress.copiedCount > 0 && (
                    <button
                      type="button"
                      onClick={() => resetCopied(orderedSoKeys)}
                      title="Reset copied SO marks for this demand"
                      className="inline-flex items-center gap-0.5 px-1.5 py-0.5 text-[10px] font-medium text-slate-600 hover:text-slate-900 bg-slate-100 border border-slate-200 rounded"
                    >
                      <Undo2 className="w-2.5 h-2.5" />
                      Reset
                    </button>
                  )}
                </div>

                <div className="inline-flex items-center gap-1">
                  <button
                    type="button"
                    disabled={soGroups.length <= 1}
                    onClick={() => {
                      const prevIdx =
                        (activeGroupIndex - 1 + soGroups.length) % soGroups.length;
                      setManualSoKey(soGroups[prevIdx].soKey);
                    }}
                    title="Previous Sales Order"
                    className="p-1 rounded border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-40"
                  >
                    <ChevronLeft className="w-3.5 h-3.5" />
                  </button>
                  <span className="font-mono-num text-[11px] text-slate-600 px-1">
                    {activeGroupIndex + 1}/{soGroups.length}
                  </span>
                  <button
                    type="button"
                    disabled={soGroups.length <= 1}
                    onClick={() => {
                      const nextIdx = (activeGroupIndex + 1) % soGroups.length;
                      setManualSoKey(soGroups[nextIdx].soKey);
                    }}
                    title="Next Sales Order"
                    className="p-1 rounded border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-40"
                  >
                    <ChevronRight className="w-3.5 h-3.5" />
                  </button>
                </div>
              </div>

              {/* Active / Next SO Spotlight */}
              {activeGroup && (
                <div
                  className={`p-2.5 rounded-lg border space-y-2 ${
                    copiedSos.has(activeGroup.soKey)
                      ? 'bg-emerald-50/70 border-emerald-300'
                      : 'bg-amber-50/75 border-amber-300'
                  }`}
                >
                  <div className="flex items-start justify-between gap-2">
                    <div className="min-w-0">
                      <div className="flex items-center gap-1.5">
                        <span className="font-mono-num text-sm font-bold text-slate-900">
                          {activeGroup.salesOrder}
                        </span>
                        <span
                          className={`px-1.5 py-0.2 rounded text-[10px] font-semibold border ${
                            copiedSos.has(activeGroup.soKey)
                              ? 'bg-emerald-100 text-emerald-900 border-emerald-300'
                              : 'bg-amber-200 text-amber-950 border-amber-400'
                          }`}
                        >
                          {copiedSos.has(activeGroup.soKey) ? 'Copied' : 'Next'}
                        </span>
                      </div>
                      <div className="text-[11px] text-slate-700 font-medium truncate mt-0.5">
                        {activeGroup.agNo ? `AG ${activeGroup.agNo} · ` : ''}
                        {activeGroup.drCode ? `${activeGroup.drCode} · ` : ''}
                        {activeGroup.partyLabel}
                      </div>
                    </div>
                    <span className="font-mono-num text-xs font-bold text-slate-900 shrink-0">
                      {activeGroup.totalQty} bags
                    </span>
                  </div>

                  {/* Line-item breakdown for SAP VL01N */}
                  {activeGroup.lines.length > 0 && (
                    <div className="bg-white border border-slate-200 rounded divide-y divide-slate-100 max-h-28 overflow-y-auto">
                      {activeGroup.lines.map((ln, idx) => (
                        <div
                          key={`${ln.materialCode}_${idx}`}
                          className="px-2 py-1 flex items-center justify-between gap-2 text-[11px]"
                        >
                          <div className="min-w-0 truncate">
                            <span className="font-mono-num font-semibold text-slate-900">
                              {ln.materialCode}
                            </span>
                            <span className="text-slate-500 ml-1.5 truncate">
                              {ln.productDescription}
                            </span>
                          </div>
                          <div className="font-mono-num shrink-0 flex items-center gap-1.5">
                            <strong className="text-slate-900">{ln.qty}</strong>
                            <span className="text-[10px] px-1 rounded bg-slate-100 text-slate-600 border border-slate-200">
                              {ln.sloc}
                            </span>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}

                  {/* 1-Click Copy SO & Copy VL01N Items */}
                  <div className="grid grid-cols-2 gap-1.5">
                    <button
                      type="button"
                      onClick={() => void handleCopyOneSo(activeGroup, true)}
                      title="Copy Sales Order & advance to next (Shortcut: Alt + N)"
                      className="py-1.5 px-2 rounded bg-slate-900 hover:bg-slate-800 text-white font-semibold flex items-center justify-center gap-1 whitespace-nowrap transition-colors"
                    >
                      {recentCopyTag === `so:${activeGroup.soKey}` ? (
                        <Check className="w-3.5 h-3.5 text-emerald-400" />
                      ) : (
                        <Copy className="w-3.5 h-3.5" />
                      )}
                      <span>
                        {recentCopyTag === `so:${activeGroup.soKey}`
                          ? 'SO Copied!'
                          : recentCopyTag === 'all_done_already'
                          ? 'All SOs Done'
                          : progress.nextSo
                          ? 'Copy Next SO'
                          : 'Copy SO'}
                      </span>
                      <kbd className="ml-0.5 px-1 py-0.2 rounded bg-slate-700 text-slate-200 font-mono-num text-[9px] font-medium">
                        Alt+N
                      </kbd>
                    </button>
                    <button
                      type="button"
                      disabled={activeGroup.lines.length === 0}
                      onClick={() => void handleCopyGroupLines(activeGroup)}
                      title="Copy Material + Qty + SLoc TSV for this Sales Order (Shortcut: Alt + L)"
                      className="py-1.5 px-2 rounded bg-blue-700 hover:bg-blue-800 text-white font-semibold flex items-center justify-center gap-1 whitespace-nowrap disabled:opacity-45 transition-colors"
                    >
                      {recentCopyTag === `lines:${activeGroup.soKey}` ? (
                        <Check className="w-3.5 h-3.5 text-emerald-300" />
                      ) : (
                        <Copy className="w-3.5 h-3.5" />
                      )}
                      <span>
                        {recentCopyTag === `lines:${activeGroup.soKey}`
                          ? 'Items Copied!'
                          : `VL01N Lines (${activeGroup.lines.length})`}
                      </span>
                    </button>
                  </div>
                </div>
              )}

              {/* Quick SO List Pills/Chips for jumping directly */}
              <div className="flex flex-wrap gap-1 max-h-16 overflow-y-auto">
                {soGroups.map((g, idx) => {
                  const isCur = idx === activeGroupIndex;
                  const isDone = copiedSos.has(g.soKey);
                  return (
                    <button
                      key={g.soKey}
                      type="button"
                      onClick={() => setManualSoKey(g.soKey)}
                      title={`${g.partyLabel} (${g.totalQty} bags)`}
                      className={`px-1.5 py-0.5 rounded font-mono-num text-[10px] font-semibold border transition-colors ${
                        isCur
                          ? 'bg-slate-900 text-white border-slate-900'
                          : isDone
                          ? 'bg-emerald-50 text-emerald-800 border-emerald-300'
                          : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                      }`}
                    >
                      {isDone ? '✓ ' : ''}
                      {g.salesOrder}
                    </button>
                  );
                })}
              </div>

              {/* Bottom SAP Actions */}
              <div className="pt-2 border-t border-slate-200 space-y-1.5">
                <div className="flex flex-wrap items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => void handleCopyAllSos()}
                    title="Copy all Sales Orders in this demand (Shortcut: Alt + C)"
                    className="flex-1 py-1 px-2 rounded border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-950 font-semibold whitespace-nowrap text-[11px]"
                  >
                    {recentCopyTag === 'all_sos'
                      ? '✓ Copied All SOs'
                      : `All SOs (${soGroups.length})`}
                  </button>
                  <button
                    type="button"
                    onClick={() => void handleCopyFullVl01n()}
                    title="Copy full VL01N Grid (Shortcut: Alt + Shift + L)"
                    className="flex-1 py-1 px-2 rounded border border-blue-300 bg-blue-50 hover:bg-blue-100 text-blue-900 font-semibold whitespace-nowrap text-[11px]"
                  >
                    {recentCopyTag === 'vl01n' ? '✓ Grid Copied' : 'Full VL01N'}
                  </button>
                  {onOpenFioriBot && (
                    <button
                      type="button"
                      onClick={() => {
                        if (insidePip) {
                          try {
                            window.focus();
                          } catch {
                            // ignore
                          }
                        }
                        onOpenFioriBot();
                      }}
                      title="Open Chrome SAP Fiori VL01N Auto-Punch Bot"
                      className="py-1 px-2 rounded border border-indigo-300 bg-indigo-50 hover:bg-indigo-100 text-indigo-900 font-semibold inline-flex items-center gap-1 whitespace-nowrap text-[11px]"
                    >
                      <Bot className="w-3 h-3" />
                      Fiori Bot
                    </button>
                  )}
                  {onOpenMarkObd && (
                    <button
                      type="button"
                      onClick={() => {
                        if (insidePip) {
                          try {
                            window.focus();
                          } catch {
                            // ignore
                          }
                        }
                        onOpenMarkObd(effectiveMatrix?.demandId || undefined);
                      }}
                      title="Mark SAP OBD (Shortcut: Alt + O)"
                      className="py-1 px-2 rounded border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-900 font-semibold inline-flex items-center gap-1 whitespace-nowrap text-[11px]"
                    >
                      <CheckCircle2 className="w-3 h-3" />
                      Mark OBD
                    </button>
                  )}
                  {onOpenSapPunchSheet && (
                    <button
                      type="button"
                      onClick={() => {
                        if (insidePip) {
                          try {
                            window.focus();
                          } catch {
                            // ignore
                          }
                        }
                        onOpenSapPunchSheet();
                      }}
                      title="Open Full SAP Punch List Tab"
                      className="py-1 px-2 rounded border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 font-medium whitespace-nowrap text-[11px]"
                    >
                      Sheet →
                    </button>
                  )}
                </div>
                <div className="text-[10px] text-slate-500 flex flex-wrap items-center justify-between gap-1 font-mono-num">
                  <span>
                    {recentCopyTag === 'reset_marks'
                      ? '✓ Copy marks reset'
                      : 'Alt+N Next SO · Alt+C All SOs · Alt+L Lines · Alt+Shift+Z Reset'}
                  </span>
                </div>
              </div>
            </>
          )}
    </div>
  );

  return (
    <>
      {!isPipActive ? (
        <div
          ref={widgetRef}
          style={{
            left: 0,
            top: 0,
            transform: `translate3d(${pos.x}px, ${pos.y}px, 0)`,
            willChange: 'transform',
          }}
          className="no-print fixed z-50 w-96 max-w-[95vw] bg-white border border-slate-300 rounded-xl shadow-2xl overflow-hidden text-xs"
        >
          {/* Draggable Header */}
          <div
            onPointerDown={handleStartDrag}
            onMouseDown={handleStartMouseDragFallback}
            onDoubleClick={resetPosition}
            title="Drag anywhere on screen · Double-click to reset corner"
            className="px-3 py-2 bg-slate-900 text-white flex items-center justify-between gap-2 cursor-grab active:cursor-grabbing select-none touch-none"
          >
            <div className="flex items-center gap-1.5 font-semibold min-w-0">
              <GripHorizontal className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <ClipboardList className="w-3.5 h-3.5 text-sky-400 shrink-0" />
              <span className="truncate">SAP Quick-Punch</span>
              {effectiveMatrix && !effectiveMatrix.isMultiDemand && (
                <span className="ml-1 font-mono-num text-[10px] px-1.5 py-0.5 rounded bg-slate-800 text-sky-300 truncate max-w-[115px]">
                  {effectiveMatrix.colorCode} · {effectiveMatrix.vehicleNo}
                </span>
              )}
            </div>
            <div className="flex items-center gap-1 shrink-0">
              <button
                type="button"
                onClick={() => void handleTogglePip()}
                title={
                  pipSupported
                    ? 'Pop-out Always-on-Top window (SAP S/4HANA ke upar float rahega)'
                    : 'Pop-out Always-on-Top (Chrome/Edge v116+)'
                }
                aria-label="Pop-out Always on Top"
                className="inline-flex items-center gap-1 px-1.5 py-0.5 text-[10px] font-semibold bg-sky-600 hover:bg-sky-500 text-white rounded whitespace-nowrap"
              >
                <PictureInPicture2 className="w-3 h-3" />
                <span>Pop-out</span>
              </button>
              <button
                type="button"
                onClick={resetPosition}
                title="Reset corner position"
                aria-label="Reset SAP Strip position"
                className="p-1 text-slate-400 hover:text-white hover:bg-slate-800 rounded"
              >
                <RotateCcw className="w-3 h-3" />
              </button>
              <button
                type="button"
                onClick={() => setMinimized((v) => !v)}
                title={minimized ? 'Expand SAP Strip' : 'Minimize SAP Strip'}
                aria-label={minimized ? 'Expand SAP Strip' : 'Minimize SAP Strip'}
                className="p-1 text-slate-300 hover:text-white hover:bg-slate-800 rounded"
              >
                {minimized ? <Maximize2 className="w-3 h-3" /> : <Minimize2 className="w-3 h-3" />}
              </button>
              <button
                type="button"
                onClick={onClose}
                title="Close SAP Strip (Esc)"
                aria-label="Close SAP Quick-Punch Strip"
                className="p-1 text-slate-300 hover:text-white hover:bg-slate-800 rounded"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
          </div>

          {!minimized && renderStripBody(false)}
        </div>
      ) : (
        <div
          ref={widgetRef}
          style={{
            left: 0,
            top: 0,
            transform: `translate3d(${pos.x}px, ${pos.y}px, 0)`,
            willChange: 'transform',
          }}
          className="no-print fixed z-50 w-72 bg-slate-900 text-white border border-sky-500/60 rounded-xl shadow-xl px-3 py-2 text-xs flex items-center justify-between gap-2"
        >
          <div className="flex items-center gap-1.5 min-w-0">
            <Pin className="w-3.5 h-3.5 text-sky-400 shrink-0" />
            <span className="font-semibold truncate">Popped Out (Always on Top)</span>
          </div>
          <div className="flex items-center gap-1 shrink-0">
            <button
              type="button"
              onClick={closePipWindow}
              className="px-2 py-0.5 text-[10px] font-semibold bg-slate-700 hover:bg-slate-600 text-white rounded whitespace-nowrap"
            >
              Dock Back
            </button>
            <button
              type="button"
              onClick={onClose}
              aria-label="Close SAP Quick-Punch Strip"
              className="p-1 text-slate-300 hover:text-white hover:bg-slate-800 rounded"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>
      )}

      {isPipActive &&
        pipTarget &&
        createPortal(
          <div className="w-full min-h-screen bg-white text-xs">
            <div className="px-3 py-2 bg-slate-900 text-white flex items-center justify-between gap-2 border-b border-slate-800">
              <div className="flex items-center gap-1.5 font-semibold min-w-0">
                <Pin className="w-3.5 h-3.5 text-sky-400 shrink-0" />
                <span className="truncate">SAP Quick-Punch</span>
                {effectiveMatrix && !effectiveMatrix.isMultiDemand && (
                  <span className="ml-1 font-mono-num text-[10px] px-1.5 py-0.5 rounded bg-slate-800 text-sky-300 truncate max-w-[140px]">
                    {effectiveMatrix.colorCode} · {effectiveMatrix.vehicleNo}
                  </span>
                )}
              </div>
              <button
                type="button"
                onClick={closePipWindow}
                title="Dock window back inside app"
                className="px-2 py-0.5 text-[10px] font-semibold bg-slate-700 hover:bg-slate-600 text-white rounded whitespace-nowrap shrink-0"
              >
                Dock Back
              </button>
            </div>
            {renderStripBody(true)}
          </div>,
          pipTarget.container
        )}
    </>
  );
};
