import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Calculator,
  Check,
  Copy,
  GripHorizontal,
  Maximize2,
  Minimize2,
  Package,
  RefreshCw,
  RotateCcw,
  Search,
  Truck,
  X,
} from 'lucide-react';
import {
  ArchiveRecord,
  DemandLogisticsMeta,
  DemandMatrixData,
  VehicleDirectoryEntry,
} from '../types/demand';
import {
  getDemandMetaEntry,
  getDistinctDemandSummaries,
  parseUnitWeightKg,
} from '../utils/demandEngine';
import { copyTextToClipboard } from '../utils/clipboard';

export interface CalcLoadRequest {
  nonce: number;
  mode: 'demand' | 'vehicle';
  demandId?: string;
  vehicleNo?: string;
}

interface FloatingCalculatorWidgetProps {
  open: boolean;
  onClose: () => void;
  defaultBagWeightKg?: number;
  currentMatrix?: DemandMatrixData | null;
  archive?: ArchiveRecord[];
  demandMeta?: Record<string, DemandLogisticsMeta>;
  vehicleDirectory?: VehicleDirectoryEntry[];
  initialRequest?: CalcLoadRequest | null;
}

type CalcSourceMode = 'manual' | 'demand' | 'vehicle';
type FreightMode = 'per_mt' | 'per_bag' | 'fixed';

const POS_STORAGE_KEY = 'gaadidispatch_floating_calc_pos_v2';
const DEFAULT_WIDTH = 384;
const DEFAULT_MIN_HEIGHT = 120;
const HEADER_VISIBLE_HEIGHT = 52;

export function clampCalculatorPosition(
  x: number,
  y: number,
  widgetWidth = DEFAULT_WIDTH,
  _widgetHeight = DEFAULT_MIN_HEIGHT,
  viewportWidth = typeof window !== 'undefined' ? window.innerWidth : 1280,
  viewportHeight = typeof window !== 'undefined' ? window.innerHeight : 720
): { x: number; y: number } {
  const pad = 8;
  const effW = Math.min(Math.max(220, widgetWidth || DEFAULT_WIDTH), Math.max(220, viewportWidth - pad * 2));
  const minX = pad;
  const maxX = Math.max(pad, viewportWidth - effW - pad);
  const maxY = Math.max(pad, viewportHeight - HEADER_VISIBLE_HEIGHT);
  return {
    x: Math.min(maxX, Math.max(minX, Math.round(x))),
    y: Math.min(maxY, Math.max(pad, Math.round(y))),
  };
}

function getDefaultPosition(): { x: number; y: number } {
  if (typeof window === 'undefined') return { x: 24, y: 76 };
  try {
    const raw = localStorage.getItem(POS_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as { x?: number; y?: number };
      if (typeof parsed.x === 'number' && typeof parsed.y === 'number') {
        return clampCalculatorPosition(parsed.x, parsed.y);
      }
    }
  } catch {
    // ignore storage errors
  }
  return clampCalculatorPosition(window.innerWidth - DEFAULT_WIDTH - 24, 76);
}

export const FloatingCalculatorWidget: React.FC<FloatingCalculatorWidgetProps> = ({
  open,
  onClose,
  defaultBagWeightKg = 50,
  currentMatrix = null,
  archive = [],
  demandMeta = {},
  vehicleDirectory = [],
  initialRequest = null,
}) => {
  const [pos, setPos] = useState<{ x: number; y: number }>(() => getDefaultPosition());
  const [minimized, setMinimized] = useState(false);
  const [sourceMode, setSourceMode] = useState<CalcSourceMode>('manual');
  const [sourceSearch, setSourceSearch] = useState<string>('');
  const [selectedDemandId, setSelectedDemandId] = useState<string>('');
  const [selectedVehicleNo, setSelectedVehicleNo] = useState<string>('');
  const [selectedVehicleEntryKey, setSelectedVehicleEntryKey] = useState<string>('');

  // Mixed bag inputs: 50 kg + 25 kg + optional Other pack kg
  const [bags50Input, setBags50Input] = useState<string>('200');
  const [bags25Input, setBags25Input] = useState<string>('160');
  const [showOtherPack, setShowOtherPack] = useState(false);
  const [otherPackKgInput, setOtherPackKgInput] = useState<string>('20');
  const [bagsOtherInput, setBagsOtherInput] = useState<string>('0');

  const [capacityMtInput, setCapacityMtInput] = useState<string>('');
  const [freightMode, setFreightMode] = useState<FreightMode>('per_bag');
  const [ratePerMtInput, setRatePerMtInput] = useState<string>('600');
  const [ratePer50BagInput, setRatePer50BagInput] = useState<string>('30');
  const [fixedFreightInput, setFixedFreightInput] = useState<string>('0');
  const [copiedSummary, setCopiedSummary] = useState(false);

  const widgetRef = useRef<HTMLDivElement | null>(null);
  const livePosRef = useRef<{ x: number; y: number }>(pos);
  livePosRef.current = pos;

  const isDraggingRef = useRef<boolean>(false);
  const dragCleanupRef = useRef<(() => void) | null>(null);

  const demandSummaries = useMemo(
    () =>
      [...getDistinctDemandSummaries(archive)]
        .filter((d) => (Number(d.totalQty) || 0) > 0)
        .reverse(),
    [archive]
  );

  const canonVehKey = (v: string) =>
    (v || '')
      .trim()
      .toUpperCase()
      .replace(/[^A-Z0-9]/g, '');

  const vehicleOptions = useMemo(() => {
    const dirByVeh = new Map<string, VehicleDirectoryEntry>();
    for (const v of vehicleDirectory) {
      const k = canonVehKey(v.vehicleNo);
      if (k && !dirByVeh.has(k)) dirByVeh.set(k, v);
    }

    // Group active (> 0 bag) demands per canonical vehicle so multi-trip vehicles get numbered Trip 1/N, Trip 2/N
    // while keeping each trip strictly separate (never merged) and excluding 0-bag directory-only vehicles.
    const groupedByVeh = new Map<string, typeof demandSummaries>();
    const seenDemandIds = new Set<string>();
    for (const d of demandSummaries) {
      const dUp = (d.demandId || '').trim().toUpperCase();
      if (!dUp || seenDemandIds.has(dUp)) continue;
      const vKey = canonVehKey(d.vehicleNo);
      if (!vKey || (Number(d.totalQty) || 0) <= 0) continue;
      seenDemandIds.add(dUp);
      const list = groupedByVeh.get(vKey);
      if (list) list.push(d);
      else groupedByVeh.set(vKey, [d]);
    }

    const entries: Array<{
      entryKey: string;
      vehicleNo: string;
      displayVehicleNo: string;
      demandId: string;
      colorCode: string;
      tripIndex: number;
      tripTotal: number;
      totalBags: number;
      capacityMt: number;
      transporterName: string;
      freightAmt: number;
      freightHint: string;
      routesText: string;
      dateTime: string;
    }> = [];

    for (const d of demandSummaries) {
      const dUp = (d.demandId || '').trim().toUpperCase();
      const vKey = canonVehKey(d.vehicleNo);
      if (!vKey || !dUp || (Number(d.totalQty) || 0) <= 0) continue;
      const entryKey = `${vKey}::${dUp}`;
      if (entries.some((e) => e.entryKey === entryKey)) continue;

      const vehTripsNewestFirst = groupedByVeh.get(vKey) || [d];
      const tripTotal = vehTripsNewestFirst.length;
      const posNewest = vehTripsNewestFirst.findIndex(
        (x) => x.demandId.trim().toUpperCase() === dUp
      );
      // demandSummaries is newest-first; Trip 1 is oldest, Trip N is newest
      const tripIndex = posNewest >= 0 ? tripTotal - posNewest : 1;

      const dir = dirByVeh.get(vKey);
      const m = getDemandMetaEntry(demandMeta, d.demandId);
      const capacityMt = m?.truckCapacityMt || dir?.defaultCapacityMt || 0;
      const freightAmt = Number(m?.freightAmount) || 0;
      const rateTxt =
        m?.freightRate && m.freightRate > 0
          ? m.freightMode === 'PER_BAG'
            ? `₹${m.freightRate}/b`
            : m.freightMode === 'PER_MT'
            ? `₹${m.freightRate}/MT`
            : `₹${m.freightRate}`
          : dir && dir.freightRate > 0
          ? dir.freightMode === 'PER_BAG'
            ? `₹${dir.freightRate}/b`
            : dir.freightMode === 'PER_MT'
            ? `₹${dir.freightRate}/MT`
            : `₹${dir.freightRate}`
          : '';

      entries.push({
        entryKey,
        vehicleNo: vKey,
        displayVehicleNo: d.vehicleNo.trim().toUpperCase() || vKey,
        demandId: d.demandId,
        colorCode: d.colorCode,
        tripIndex,
        tripTotal,
        totalBags: Number(d.totalQty) || 0,
        capacityMt,
        transporterName: m?.transporterName || dir?.transporterName || '',
        freightAmt,
        freightHint: rateTxt,
        routesText: d.route || '',
        dateTime: d.dateTime || '',
      });
    }

    return entries;
  }, [demandSummaries, vehicleDirectory, demandMeta]);

  const filteredDemandSummaries = useMemo(() => {
    const q = sourceSearch.trim().toLowerCase();
    if (!q) return demandSummaries;
    return demandSummaries.filter((d) => {
      const m = getDemandMetaEntry(demandMeta, d.demandId);
      return (
        d.demandId.toLowerCase().includes(q) ||
        d.vehicleNo.toLowerCase().includes(q) ||
        d.colorCode.toLowerCase().includes(q) ||
        (d.route || '').toLowerCase().includes(q) ||
        (m?.transporterName || '').toLowerCase().includes(q) ||
        (d.sapObdNo || '').toLowerCase().includes(q)
      );
    });
  }, [demandSummaries, demandMeta, sourceSearch]);

  const filteredVehicleOptions = useMemo(() => {
    const q = sourceSearch.trim().toLowerCase();
    const qNorm = q.replace(/[^a-z0-9]/g, '');
    if (!q) return vehicleOptions;
    return vehicleOptions.filter(
      (v) =>
        v.vehicleNo.toLowerCase().includes(qNorm || q) ||
        v.displayVehicleNo.toLowerCase().includes(q) ||
        v.colorCode.toLowerCase().includes(q) ||
        v.demandId.toLowerCase().includes(q) ||
        v.transporterName.toLowerCase().includes(q) ||
        v.routesText.toLowerCase().includes(q)
    );
  }, [vehicleOptions, sourceSearch]);

  // Keep position clamped on open, minimize toggle, and viewport resize (never fight active drag)
  useEffect(() => {
    if (!open) return;
    const clampToWidget = () => {
      if (isDraggingRef.current) return;
      const el = widgetRef.current;
      const w = el?.offsetWidth || DEFAULT_WIDTH;
      const h = el?.offsetHeight || DEFAULT_MIN_HEIGHT;
      setPos((prev) => {
        const next = clampCalculatorPosition(prev.x, prev.y, w, h);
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

  // Clean up any active drag session on close/unmount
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
      const dx = clientX - startClientX;
      const dy = clientY - startClientY;
      pendingTarget = clampCalculatorPosition(
        startPosX + dx,
        startPosY + dy,
        elWidth,
        elHeight
      );
      if (!rafId) {
        rafId = window.requestAnimationFrame(applyTransformNow);
      }
    };

    const onPointerMove = (ev: PointerEvent) => {
      if (pointerId !== undefined && ev.pointerId !== pointerId) return;
      handleMoveCoords(ev.clientX, ev.clientY);
    };

    const onMouseMove = (ev: MouseEvent) => {
      handleMoveCoords(ev.clientX, ev.clientY);
    };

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
        localStorage.setItem(POS_STORAGE_KEY, JSON.stringify(committed));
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
      // ignore if capture is unsupported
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
    const next = clampCalculatorPosition(window.innerWidth - elWidth - 24, 76, elWidth, elHeight);
    livePosRef.current = next;
    setPos(next);
    try {
      localStorage.setItem(POS_STORAGE_KEY, JSON.stringify(next));
    } catch {
      // ignore
    }
  };

  const applySplitBreakdown = (
    items: Array<{ qty: number; desc: string }>,
    capMt: number,
    metaFreightAmt?: number,
    dirEntry?: VehicleDirectoryEntry,
    metaEntry?: DemandLogisticsMeta
  ) => {
    let cnt50 = 0;
    let cnt25 = 0;
    let cntOther = 0;
    let otherKgSum = 0;

    for (const it of items) {
      const q = Math.max(0, Number(it.qty) || 0);
      if (q <= 0) continue;
      const unitKg = parseUnitWeightKg(it.desc, defaultBagWeightKg || 50).kg;
      if (Math.abs(unitKg - 50) < 0.01) {
        cnt50 += q;
      } else if (Math.abs(unitKg - 25) < 0.01) {
        cnt25 += q;
      } else {
        cntOther += q;
        otherKgSum += q * unitKg;
      }
    }

    setBags50Input(String(Math.round(cnt50)));
    setBags25Input(String(Math.round(cnt25)));
    if (cntOther > 0) {
      setShowOtherPack(true);
      setBagsOtherInput(String(Math.round(cntOther)));
      const avgOtherKg = Math.round((otherKgSum / cntOther) * 100) / 100;
      setOtherPackKgInput(String(avgOtherKg));
    } else {
      setBagsOtherInput('0');
    }

    const effectiveCap = capMt > 0 ? capMt : dirEntry?.defaultCapacityMt || 0;
    setCapacityMtInput(effectiveCap > 0 ? String(effectiveCap) : '');

    if (metaEntry?.freightRate && metaEntry.freightRate > 0) {
      if (metaEntry.freightMode === 'PER_BAG') {
        setFreightMode('per_bag');
        setRatePer50BagInput(String(metaEntry.freightRate));
        return;
      }
      if (metaEntry.freightMode === 'PER_MT') {
        setFreightMode('per_mt');
        setRatePerMtInput(String(metaEntry.freightRate));
        return;
      }
      setFreightMode('fixed');
      setFixedFreightInput(String(Math.round(metaEntry.freightRate)));
      return;
    }

    if (metaFreightAmt && metaFreightAmt > 0) {
      setFreightMode('fixed');
      setFixedFreightInput(String(Math.round(metaFreightAmt)));
    } else if (dirEntry && dirEntry.freightRate > 0) {
      if (dirEntry.freightMode === 'PER_MT') {
        setFreightMode('per_mt');
        setRatePerMtInput(String(dirEntry.freightRate));
      } else if (dirEntry.freightMode === 'PER_BAG') {
        setFreightMode('per_bag');
        setRatePer50BagInput(String(dirEntry.freightRate));
      } else {
        setFreightMode('fixed');
        setFixedFreightInput(String(dirEntry.freightRate));
      }
    }
  };

  const loadFromDemandId = (demandId: string) => {
    if (!demandId) return;
    setSelectedDemandId(demandId);
    const idUp = demandId.trim().toUpperCase();

    if (
      currentMatrix &&
      !currentMatrix.isMultiDemand &&
      currentMatrix.demandId.trim().toUpperCase() === idUp
    ) {
      const items: Array<{ qty: number; desc: string }> = [];
      for (const row of currentMatrix.rows) {
        for (const prod of currentMatrix.products) {
          const q = Number(row.quantities[prod.key]) || 0;
          if (q > 0) items.push({ qty: q, desc: prod.productDescription });
        }
      }
      const meta = getDemandMetaEntry(demandMeta, currentMatrix.demandId);
      const curVehKey = canonVehKey(currentMatrix.vehicleNo);
      const dir = vehicleDirectory.find((v) => canonVehKey(v.vehicleNo) === curVehKey);
      applySplitBreakdown(items, meta?.truckCapacityMt || 0, meta?.freightAmount, dir, meta);
      return;
    }

    const lines = archive.filter((r) => r.demandId.trim().toUpperCase() === idUp);
    if (lines.length === 0) return;
    const vehKey = canonVehKey(lines[0].vehicleNo || '');
    const meta = getDemandMetaEntry(demandMeta, lines[0].demandId);
    const dir = vehicleDirectory.find((v) => canonVehKey(v.vehicleNo) === vehKey);
    applySplitBreakdown(
      lines.map((r) => ({ qty: r.qty, desc: r.productDescription })),
      meta?.truckCapacityMt || 0,
      meta?.freightAmount,
      dir,
      meta
    );
  };

  const loadFromVehicleEntryKey = (entryKey: string) => {
    if (!entryKey) return;
    const sepIdx = entryKey.indexOf('::');
    const rawVeh = sepIdx >= 0 ? entryKey.slice(0, sepIdx) : entryKey;
    const demandIdUp = sepIdx >= 0 ? entryKey.slice(sepIdx + 2).trim().toUpperCase() : '';
    const vKey = canonVehKey(rawVeh);
    setSelectedVehicleEntryKey(entryKey);
    setSelectedVehicleNo(vKey);

    const lines = demandIdUp
      ? archive.filter((r) => r.demandId.trim().toUpperCase() === demandIdUp)
      : archive.filter((r) => canonVehKey(r.vehicleNo) === vKey);
    const dir = vehicleDirectory.find((v) => canonVehKey(v.vehicleNo) === vKey);
    const targetDemandId = lines[0]?.demandId || demandIdUp;
    if (targetDemandId) setSelectedDemandId(targetDemandId);

    const meta = targetDemandId ? getDemandMetaEntry(demandMeta, targetDemandId) : undefined;
    const capMt = meta?.truckCapacityMt || dir?.defaultCapacityMt || 0;
    const freightAmt = meta?.freightAmount && meta.freightAmount > 0 ? meta.freightAmount : undefined;

    applySplitBreakdown(
      lines.map((r) => ({ qty: r.qty, desc: r.productDescription })),
      capMt,
      freightAmt,
      dir,
      meta
    );
  };

  const loadFromVehicleNo = (vehNo: string, preferredDemandId?: string) => {
    if (!vehNo) return;
    const vKey = canonVehKey(vehNo);
    const prefUp = (preferredDemandId || '').trim().toUpperCase();
    const curUp =
      currentMatrix && !currentMatrix.isMultiDemand
        ? currentMatrix.demandId.trim().toUpperCase()
        : '';
    const matchedEntry =
      (prefUp
        ? vehicleOptions.find(
            (v) => v.vehicleNo === vKey && v.demandId.trim().toUpperCase() === prefUp
          )
        : undefined) ||
      (curUp
        ? vehicleOptions.find(
            (v) => v.vehicleNo === vKey && v.demandId.trim().toUpperCase() === curUp
          )
        : undefined) ||
      vehicleOptions.find((v) => v.vehicleNo === vKey);

    if (matchedEntry) {
      loadFromVehicleEntryKey(matchedEntry.entryKey);
      return;
    }

    // Fallback when opened from Vehicle Directory before any dispatched trip exists
    setSelectedVehicleEntryKey('');
    setSelectedVehicleNo(vKey);
    const dir = vehicleDirectory.find((v) => canonVehKey(v.vehicleNo) === vKey);
    applySplitBreakdown([], dir?.defaultCapacityMt || 0, undefined, dir, undefined);
  };

  const lastHandledRequestNonceRef = useRef<number>(0);
  useEffect(() => {
    if (!open || !initialRequest) return;
    if (lastHandledRequestNonceRef.current === initialRequest.nonce) return;
    lastHandledRequestNonceRef.current = initialRequest.nonce;
    setMinimized(false);
    setSourceSearch(initialRequest.vehicleNo || initialRequest.demandId || '');
    setSourceMode(initialRequest.mode);
    if (initialRequest.mode === 'demand' && initialRequest.demandId) {
      loadFromDemandId(initialRequest.demandId);
    } else if (initialRequest.mode === 'vehicle' && initialRequest.vehicleNo) {
      loadFromVehicleNo(initialRequest.vehicleNo, initialRequest.demandId);
    }
  }, [open, initialRequest]);

  if (!open) return null;

  const qty50 = Math.max(0, Number(bags50Input) || 0);
  const qty25 = Math.max(0, Number(bags25Input) || 0);
  const otherKg = Math.max(0.1, Number(otherPackKgInput) || 20);
  const qtyOther = showOtherPack ? Math.max(0, Number(bagsOtherInput) || 0) : 0;

  const kg50 = qty50 * 50;
  const kg25 = qty25 * 25;
  const kgOther = qtyOther * otherKg;

  const totalBags = qty50 + qty25 + qtyOther;
  const totalKg = kg50 + kg25 + kgOther;
  const totalMt = totalKg / 1000;

  const capMt = Math.max(0, Number(capacityMtInput) || 0);
  const capPct = capMt > 0 ? Math.round((totalMt / capMt) * 100) : 0;
  const isOverloaded = capMt > 0 && totalMt > capMt + 0.001;
  const diffMt = capMt > 0 ? capMt - totalMt : 0;

  const perMtRate = Math.max(0, Number(ratePerMtInput) || 0);
  const bagRate50 = Math.max(0, Number(ratePer50BagInput) || 0);
  const bagRate25 = Math.round((bagRate50 / 2) * 100) / 100;
  const bagRateOther = Math.round((bagRate50 * (otherKg / 50)) * 100) / 100;
  const fixedFreight = Math.max(0, Number(fixedFreightInput) || 0);

  const perBagFreightRaw =
    qty50 * bagRate50 + qty25 * bagRate25 + qtyOther * bagRateOther;

  const totalFreight =
    freightMode === 'per_mt'
      ? Math.round(totalMt * perMtRate)
      : freightMode === 'per_bag'
      ? Math.round(perBagFreightRaw)
      : Math.round(fixedFreight);

  const effectivePerMt = totalMt > 0 ? totalFreight / totalMt : 0;
  const freightPer50KgBag =
    freightMode === 'per_bag'
      ? bagRate50
      : totalKg > 0
      ? totalFreight * (50 / totalKg)
      : 0;
  const freightPer25KgBag =
    freightMode === 'per_bag'
      ? bagRate25
      : totalKg > 0
      ? totalFreight * (25 / totalKg)
      : 0;

  const handleCopySummary = async () => {
    const parts: string[] = [];
    if (qty50 > 0) parts.push(`50kg×${qty50} (${(kg50 / 1000).toFixed(2)} MT)`);
    if (qty25 > 0) parts.push(`25kg×${qty25} (${(kg25 / 1000).toFixed(2)} MT)`);
    if (qtyOther > 0) parts.push(`${otherKg}kg×${qtyOther} (${(kgOther / 1000).toFixed(2)} MT)`);
    const activeVehOption = vehicleOptions.find((v) => v.entryKey === selectedVehicleEntryKey);
    const sourceTag =
      sourceMode === 'demand' && selectedDemandId
        ? `[${selectedDemandId}] `
        : sourceMode === 'vehicle' && activeVehOption
        ? `[${activeVehOption.displayVehicleNo}${
            activeVehOption.tripTotal > 1
              ? ` · Trip ${activeVehOption.tripIndex}/${activeVehOption.tripTotal}`
              : ''
          } · ${activeVehOption.colorCode}] `
        : sourceMode === 'vehicle' && selectedVehicleNo
        ? `[${selectedVehicleNo}] `
        : '';
    const txt = `${sourceTag}${parts.join(' + ') || '0 Bags'} = ${totalBags} Bags | ${totalKg.toLocaleString()} kg (${totalMt.toFixed(
      2
    )} MT)${
      totalFreight > 0
        ? ` | Freight ₹${totalFreight.toLocaleString('en-IN')} (₹${freightPer50KgBag.toFixed(
            2
          )}/50kg, ₹${freightPer25KgBag.toFixed(2)}/25kg)`
        : ''
    }`;
    const ok = await copyTextToClipboard(txt, 'Calculator Result');
    if (ok) {
      setCopiedSummary(true);
      setTimeout(() => setCopiedSummary(false), 1600);
    }
  };

  return (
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
      {/* Draggable Header Bar */}
      <div
        onPointerDown={handleStartDrag}
        onMouseDown={handleStartMouseDragFallback}
        onDoubleClick={resetPosition}
        title="Drag to move anywhere on screen · Double-click to reset position"
        className="px-3 py-2 bg-slate-900 text-white flex items-center justify-between gap-2 cursor-grab active:cursor-grabbing select-none touch-none"
      >
        <div className="flex items-center gap-1.5 font-semibold min-w-0">
          <GripHorizontal className="w-3.5 h-3.5 text-slate-400 shrink-0" />
          <Calculator className="w-3.5 h-3.5 text-amber-400 shrink-0" />
          <span className="truncate">Mixed Bag &amp; Truck Calc</span>
          {minimized && (
            <span className="ml-1 font-mono-num text-[10px] px-1.5 py-0.5 rounded bg-slate-800 text-amber-300">
              {totalBags}b · {totalMt.toFixed(2)}MT
            </span>
          )}
        </div>
        <div className="flex items-center gap-1 shrink-0">
          <button
            type="button"
            onClick={resetPosition}
            title="Reset corner position"
            aria-label="Reset calculator position"
            className="p-1 text-slate-400 hover:text-white hover:bg-slate-800 rounded"
          >
            <RotateCcw className="w-3 h-3" />
          </button>
          <button
            type="button"
            onClick={() => setMinimized((v) => !v)}
            title={minimized ? 'Expand Calculator' : 'Minimize Calculator'}
            aria-label={minimized ? 'Expand Calculator' : 'Minimize Calculator'}
            className="p-1 text-slate-300 hover:text-white hover:bg-slate-800 rounded"
          >
            {minimized ? (
              <Maximize2 className="w-3 h-3" />
            ) : (
              <Minimize2 className="w-3 h-3" />
            )}
          </button>
          <button
            type="button"
            onClick={onClose}
            title="Close (Esc)"
            aria-label="Close calculator"
            className="p-1 text-slate-300 hover:text-white hover:bg-slate-800 rounded"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      {!minimized && (
        <div className="p-3 space-y-2.5 max-h-[82vh] overflow-y-auto">
          {/* Source Selector: Manual Mix vs Demand vs Vehicle */}
          <div className="space-y-1.5">
            <div className="grid grid-cols-3 gap-1 bg-slate-100 p-0.5 rounded-lg border border-slate-200">
              {(
                [
                  ['manual', 'Manual Mix'],
                  ['demand', 'By Demand'],
                  ['vehicle', 'By Vehicle'],
                ] as const
              ).map(([mode, lbl]) => (
                <button
                  key={mode}
                  type="button"
                  onClick={() => {
                    setSourceMode(mode);
                    if (mode === 'demand') {
                      const targetId =
                        selectedDemandId ||
                        (currentMatrix && !currentMatrix.isMultiDemand
                          ? currentMatrix.demandId
                          : demandSummaries[0]?.demandId || '');
                      if (targetId) loadFromDemandId(targetId);
                    } else if (mode === 'vehicle') {
                      if (
                        selectedVehicleEntryKey &&
                        vehicleOptions.some((v) => v.entryKey === selectedVehicleEntryKey)
                      ) {
                        loadFromVehicleEntryKey(selectedVehicleEntryKey);
                      } else {
                        const targetVeh =
                          selectedVehicleNo ||
                          currentMatrix?.vehicleNo ||
                          vehicleOptions[0]?.vehicleNo ||
                          '';
                        if (targetVeh) {
                          loadFromVehicleNo(
                            targetVeh,
                            currentMatrix && !currentMatrix.isMultiDemand
                              ? currentMatrix.demandId
                              : undefined
                          );
                        }
                      }
                    }
                  }}
                  className={`py-1 px-1.5 rounded-md text-[11px] font-semibold transition-colors ${
                    sourceMode === mode
                      ? 'bg-slate-900 text-white shadow-sm'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {lbl}
                </button>
              ))}
            </div>

            {/* Unified Always-Visible Vehicle & Demand Search Bar */}
            <div className="space-y-1.5">
              <div className="relative flex items-center gap-1">
                <div className="relative flex-1 min-w-0">
                  <Search className="w-3 h-3 text-slate-400 absolute left-2 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={sourceSearch}
                    onChange={(e) => setSourceSearch(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key !== 'Enter') return;
                      if (sourceMode === 'demand' && filteredDemandSummaries.length > 0) {
                        e.preventDefault();
                        loadFromDemandId(filteredDemandSummaries[0].demandId);
                      } else if (filteredVehicleOptions.length > 0) {
                        e.preventDefault();
                        setSourceMode('vehicle');
                        loadFromVehicleEntryKey(filteredVehicleOptions[0].entryKey);
                      } else if (filteredDemandSummaries.length > 0) {
                        e.preventDefault();
                        setSourceMode('demand');
                        loadFromDemandId(filteredDemandSummaries[0].demandId);
                      }
                    }}
                    placeholder="Search Gaadi No, Transporter, Demand, Route..."
                    className="w-full pl-6 pr-6 py-1.5 text-[11px] border border-slate-300 rounded bg-white text-slate-900 focus:outline-none focus:ring-1 focus:ring-blue-600"
                  />
                  {sourceSearch && (
                    <button
                      type="button"
                      onClick={() => setSourceSearch('')}
                      title="Clear search"
                      className="absolute right-1.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                    >
                      <X className="w-3 h-3" />
                    </button>
                  )}
                </div>
                <span className="text-[10px] font-mono-num text-slate-500 whitespace-nowrap shrink-0">
                  {sourceMode === 'demand'
                    ? `${filteredDemandSummaries.length}/${demandSummaries.length}`
                    : `${filteredVehicleOptions.length}/${vehicleOptions.length}T`}
                </span>
              </div>

              {sourceMode === 'manual' && sourceSearch.trim() && (
                <div className="space-y-1">
                  {filteredVehicleOptions.length > 0 ? (
                    <div className="flex flex-wrap gap-1">
                      {filteredVehicleOptions.slice(0, 6).map((v) => (
                        <button
                          key={v.entryKey}
                          type="button"
                          onClick={() => {
                            setSourceMode('vehicle');
                            loadFromVehicleEntryKey(v.entryKey);
                          }}
                          className="px-1.5 py-0.5 text-[10px] font-mono-num rounded border bg-blue-50 text-blue-950 border-blue-200 hover:bg-blue-100 transition-colors"
                        >
                          {v.displayVehicleNo}
                          {v.tripTotal > 1 ? ` · T${v.tripIndex}/${v.tripTotal}` : ''} ({v.totalBags}b
                          {v.freightAmt > 0
                            ? ` · ₹${v.freightAmt.toLocaleString('en-IN')}`
                            : v.freightHint
                            ? ` · ${v.freightHint}`
                            : ''}
                          )
                        </button>
                      ))}
                    </div>
                  ) : filteredDemandSummaries.length > 0 ? (
                    <div className="flex flex-wrap gap-1">
                      {filteredDemandSummaries.slice(0, 6).map((d) => (
                        <button
                          key={d.demandId}
                          type="button"
                          onClick={() => {
                            setSourceMode('demand');
                            loadFromDemandId(d.demandId);
                          }}
                          className="px-1.5 py-0.5 text-[10px] font-mono-num rounded border bg-slate-50 text-slate-800 border-slate-200 hover:bg-blue-50 transition-colors"
                        >
                          {d.vehicleNo} · {d.colorCode} ({d.totalQty}b)
                        </button>
                      ))}
                    </div>
                  ) : (
                    <div className="text-[10px] text-slate-500">
                      Koi matching Gaadi ya Demand nahi mili.
                    </div>
                  )}
                </div>
              )}
            </div>

            {sourceMode === 'demand' && (
              <div className="space-y-1.5">
                <div className="flex items-center gap-1.5">
                  <select
                    value={selectedDemandId}
                    onChange={(e) => loadFromDemandId(e.target.value)}
                    className="flex-1 min-w-0 px-2 py-1.5 text-[11px] font-medium border border-slate-300 rounded bg-white text-slate-900"
                  >
                    <option value="">
                      -- Choose Demand ({filteredDemandSummaries.length}) --
                    </option>
                    {filteredDemandSummaries.map((d) => {
                      const m = getDemandMetaEntry(demandMeta, d.demandId);
                      const fAmt = Number(m?.freightAmount) || 0;
                      return (
                        <option key={d.demandId} value={d.demandId}>
                          {d.colorCode} · {d.vehicleNo} ({d.totalQty}b
                          {fAmt > 0 ? ` · ₹${fAmt.toLocaleString('en-IN')}` : ''})
                        </option>
                      );
                    })}
                  </select>
                  {currentMatrix && !currentMatrix.isMultiDemand && (
                    <button
                      type="button"
                      onClick={() => loadFromDemandId(currentMatrix.demandId)}
                      title={`Load Active Demand (${currentMatrix.colorCode})`}
                      className="px-2 py-1.5 text-[10px] font-semibold bg-blue-50 text-blue-800 border border-blue-200 hover:bg-blue-100 rounded whitespace-nowrap shrink-0"
                    >
                      Active
                    </button>
                  )}
                  {selectedDemandId && (
                    <button
                      type="button"
                      onClick={() => loadFromDemandId(selectedDemandId)}
                      title="Reload from Demand"
                      className="p-1.5 text-slate-600 hover:bg-slate-100 border border-slate-200 rounded shrink-0"
                    >
                      <RefreshCw className="w-3 h-3" />
                    </button>
                  )}
                </div>
                {sourceSearch.trim() && filteredDemandSummaries.length > 0 && (
                  <div className="flex flex-wrap gap-1">
                    {filteredDemandSummaries.slice(0, 6).map((d) => (
                      <button
                        key={d.demandId}
                        type="button"
                        onClick={() => loadFromDemandId(d.demandId)}
                        className={`px-1.5 py-0.5 text-[10px] font-mono-num rounded border transition-colors ${
                          selectedDemandId === d.demandId
                            ? 'bg-slate-900 text-white border-slate-900'
                            : 'bg-slate-50 text-slate-800 border-slate-200 hover:bg-blue-50 hover:border-blue-300'
                        }`}
                      >
                        {d.vehicleNo} · {d.colorCode} ({d.totalQty}b)
                      </button>
                    ))}
                  </div>
                )}
              </div>
            )}

            {sourceMode === 'vehicle' && (
              <div className="space-y-1.5">
                <div className="flex items-center gap-1.5">
                  <Truck className="w-3.5 h-3.5 text-slate-500 shrink-0" />
                  <select
                    value={selectedVehicleEntryKey}
                    onChange={(e) => loadFromVehicleEntryKey(e.target.value)}
                    className="flex-1 min-w-0 px-2 py-1.5 text-[11px] font-mono-num font-semibold border border-slate-300 rounded bg-white text-slate-900"
                  >
                    <option value="">
                      -- Choose Vehicle / Trip ({filteredVehicleOptions.length}) --
                    </option>
                    {filteredVehicleOptions.map((v) => (
                      <option key={v.entryKey} value={v.entryKey}>
                        {v.displayVehicleNo}
                        {v.tripTotal > 1 ? ` · Trip ${v.tripIndex}/${v.tripTotal}` : ''} · {v.colorCode}
                        {v.transporterName ? ` · ${v.transporterName}` : ''} ({v.totalBags}b
                        {v.capacityMt > 0 ? `/${v.capacityMt}MT` : ''}
                        {v.freightAmt > 0
                          ? ` · ₹${v.freightAmt.toLocaleString('en-IN')}`
                          : v.freightHint
                          ? ` · ${v.freightHint}`
                          : ''}
                        )
                      </option>
                    ))}
                  </select>
                  {selectedVehicleEntryKey && (
                    <button
                      type="button"
                      onClick={() => loadFromVehicleEntryKey(selectedVehicleEntryKey)}
                      title="Reload Trip Totals"
                      className="p-1.5 text-slate-600 hover:bg-slate-100 border border-slate-200 rounded shrink-0"
                    >
                      <RefreshCw className="w-3 h-3" />
                    </button>
                  )}
                </div>
                {sourceSearch.trim() && filteredVehicleOptions.length > 0 && (
                  <div className="flex flex-wrap gap-1">
                    {filteredVehicleOptions.slice(0, 6).map((v) => (
                      <button
                        key={v.entryKey}
                        type="button"
                        onClick={() => loadFromVehicleEntryKey(v.entryKey)}
                        className={`px-1.5 py-0.5 text-[10px] font-mono-num rounded border transition-colors ${
                          selectedVehicleEntryKey === v.entryKey
                            ? 'bg-slate-900 text-white border-slate-900'
                            : 'bg-slate-50 text-slate-800 border-slate-200 hover:bg-blue-50 hover:border-blue-300'
                        }`}
                      >
                        {v.displayVehicleNo}
                        {v.tripTotal > 1 ? ` · T${v.tripIndex}/${v.tripTotal}` : ''} ({v.totalBags}b
                        {v.freightAmt > 0 ? ` · ₹${v.freightAmt.toLocaleString('en-IN')}` : ''})
                      </button>
                    ))}
                  </div>
                )}
              </div>
            )}
          </div>

          {/* Mixed 50 kg & 25 kg Bags Grid */}
          <div className="grid grid-cols-2 gap-2">
            <div className="p-2 rounded-lg border border-blue-200 bg-blue-50/50 space-y-1">
              <div className="flex items-center justify-between text-[11px]">
                <span className="font-bold text-blue-950 flex items-center gap-1">
                  <Package className="w-3 h-3 text-blue-700" />
                  50 kg Bags
                </span>
                <span className="font-mono-num text-[10px] text-blue-700 font-semibold">
                  {(kg50 / 1000).toFixed(2)} MT
                </span>
              </div>
              <input
                type="number"
                min={0}
                value={bags50Input}
                onChange={(e) => setBags50Input(e.target.value)}
                className="w-full px-2 py-1 font-mono-num font-bold text-sm border border-blue-300 rounded bg-white text-slate-900"
              />
              <div className="flex items-center justify-between gap-1 text-[10px] font-mono-num text-slate-500">
                <span>{kg50.toLocaleString()} kg</span>
                <div className="flex items-center gap-1">
                  <button
                    type="button"
                    onClick={() => setBags50Input(String(Math.max(0, qty50 - 10)))}
                    className="px-1 rounded bg-white border border-blue-200 hover:bg-blue-100 text-blue-900"
                  >
                    -10
                  </button>
                  <button
                    type="button"
                    onClick={() => setBags50Input(String(qty50 + 10))}
                    className="px-1 rounded bg-white border border-blue-200 hover:bg-blue-100 text-blue-900"
                  >
                    +10
                  </button>
                </div>
              </div>
            </div>

            <div className="p-2 rounded-lg border border-emerald-200 bg-emerald-50/50 space-y-1">
              <div className="flex items-center justify-between text-[11px]">
                <span className="font-bold text-emerald-950 flex items-center gap-1">
                  <Package className="w-3 h-3 text-emerald-700" />
                  25 kg Bags
                </span>
                <span className="font-mono-num text-[10px] text-emerald-700 font-semibold">
                  {(kg25 / 1000).toFixed(2)} MT
                </span>
              </div>
              <input
                type="number"
                min={0}
                value={bags25Input}
                onChange={(e) => setBags25Input(e.target.value)}
                className="w-full px-2 py-1 font-mono-num font-bold text-sm border border-emerald-300 rounded bg-white text-slate-900"
              />
              <div className="flex items-center justify-between gap-1 text-[10px] font-mono-num text-slate-500">
                <span>{kg25.toLocaleString()} kg</span>
                <div className="flex items-center gap-1">
                  <button
                    type="button"
                    onClick={() => setBags25Input(String(Math.max(0, qty25 - 10)))}
                    className="px-1 rounded bg-white border border-emerald-200 hover:bg-emerald-100 text-emerald-900"
                  >
                    -10
                  </button>
                  <button
                    type="button"
                    onClick={() => setBags25Input(String(qty25 + 10))}
                    className="px-1 rounded bg-white border border-emerald-200 hover:bg-emerald-100 text-emerald-900"
                  >
                    +10
                  </button>
                </div>
              </div>
            </div>
          </div>

          {/* Optional Other Pack Size Row + Quick Clear */}
          <div className="flex items-center justify-between gap-2 text-[11px]">
            <button
              type="button"
              onClick={() => setShowOtherPack((v) => !v)}
              className="text-indigo-700 font-semibold hover:underline"
            >
              {showOtherPack ? '− Hide Other Pack (kg)' : '+ Add Other Pack Size (10/20/40 kg)'}
            </button>
            <button
              type="button"
              onClick={() => {
                setBags50Input('0');
                setBags25Input('0');
                setBagsOtherInput('0');
              }}
              className="text-slate-500 hover:text-red-700 font-medium"
            >
              Zero All
            </button>
          </div>

          {showOtherPack && (
            <div className="grid grid-cols-2 gap-2 p-2 rounded-lg border border-slate-200 bg-slate-50">
              <label className="space-y-0.5">
                <span className="text-[10px] font-semibold text-slate-600 block">Pack Weight (kg)</span>
                <input
                  type="number"
                  min={0.5}
                  step={0.5}
                  value={otherPackKgInput}
                  onChange={(e) => setOtherPackKgInput(e.target.value)}
                  className="w-full px-2 py-1 font-mono-num font-bold border border-slate-300 rounded bg-white text-slate-900"
                />
              </label>
              <label className="space-y-0.5">
                <span className="text-[10px] font-semibold text-slate-600 block">
                  Other Bags ({(kgOther / 1000).toFixed(2)} MT)
                </span>
                <input
                  type="number"
                  min={0}
                  value={bagsOtherInput}
                  onChange={(e) => setBagsOtherInput(e.target.value)}
                  className="w-full px-2 py-1 font-mono-num font-bold border border-slate-300 rounded bg-white text-slate-900"
                />
              </label>
            </div>
          )}

          {/* Truck Capacity + Freight Rate Row */}
          <div className="space-y-2">
            <div className="grid grid-cols-12 gap-2 items-end">
              <label className="col-span-5 space-y-1">
                <span className="text-[11px] font-semibold text-slate-700 block">
                  Truck Cap (MT)
                </span>
                <input
                  type="number"
                  min={0}
                  step={0.5}
                  placeholder="e.g. 16 or 25"
                  value={capacityMtInput}
                  onChange={(e) => setCapacityMtInput(e.target.value)}
                  className="w-full px-2 py-1.5 font-mono-num font-bold border border-slate-300 rounded bg-white text-slate-900"
                />
              </label>

              <div className="col-span-7 space-y-1">
                <span className="text-[11px] font-semibold text-slate-700 block">
                  Freight Calculation Mode
                </span>
                <div className="grid grid-cols-3 gap-0.5 bg-slate-100 p-0.5 rounded border border-slate-200">
                  {(
                    [
                      ['per_bag', '₹/Bag'],
                      ['per_mt', '₹/MT'],
                      ['fixed', 'Fixed ₹'],
                    ] as const
                  ).map(([fm, label]) => (
                    <button
                      key={fm}
                      type="button"
                      onClick={() => setFreightMode(fm)}
                      className={`py-1 px-1 rounded text-[10px] font-bold transition-colors ${
                        freightMode === fm
                          ? 'bg-blue-700 text-white shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      {label}
                    </button>
                  ))}
                </div>
              </div>
            </div>

            {freightMode === 'per_bag' ? (
              <div className="p-2 rounded-lg border border-indigo-200 bg-indigo-50/50 space-y-1.5">
                <div className="grid grid-cols-2 gap-2">
                  <label className="space-y-0.5">
                    <span className="text-[10px] font-bold text-indigo-950 block">
                      50 kg Bag Rate (₹)
                    </span>
                    <input
                      type="number"
                      min={0}
                      step={0.5}
                      value={ratePer50BagInput}
                      onChange={(e) => setRatePer50BagInput(e.target.value)}
                      className="w-full px-2 py-1 font-mono-num font-bold border border-indigo-300 rounded bg-white text-slate-900"
                    />
                  </label>
                  <label className="space-y-0.5">
                    <span className="text-[10px] font-bold text-emerald-900 block">
                      25 kg Bag (Half = ₹)
                    </span>
                    <input
                      type="number"
                      min={0}
                      step={0.5}
                      value={bagRate25 || ''}
                      onChange={(e) => {
                        const raw = e.target.value;
                        if (raw === '') {
                          setRatePer50BagInput('0');
                          return;
                        }
                        const r25 = Math.max(0, Number(raw) || 0);
                        setRatePer50BagInput(String(Math.round(r25 * 2 * 100) / 100));
                      }}
                      className="w-full px-2 py-1 font-mono-num font-bold border border-emerald-300 rounded bg-white text-emerald-900"
                    />
                  </label>
                </div>
                <div className="flex flex-wrap items-center justify-between gap-1 text-[10px] font-mono-num text-indigo-900">
                  <span>
                    50kg×{qty50} = ₹{Math.round(qty50 * bagRate50).toLocaleString('en-IN')} · 25kg×
                    {qty25} = ₹{Math.round(qty25 * bagRate25).toLocaleString('en-IN')}
                    {qtyOther > 0
                      ? ` · ${otherKg}kg×${qtyOther} = ₹${Math.round(
                          qtyOther * bagRateOther
                        ).toLocaleString('en-IN')}`
                      : ''}
                  </span>
                  <span className="font-bold">₹{Math.round(bagRate50 * 20)}/MT</span>
                </div>
              </div>
            ) : freightMode === 'per_mt' ? (
              <label className="block space-y-0.5">
                <span className="text-[10px] font-semibold text-slate-600 block">
                  Freight Rate (₹ per MT)
                </span>
                <input
                  type="number"
                  min={0}
                  step={10}
                  value={ratePerMtInput}
                  onChange={(e) => setRatePerMtInput(e.target.value)}
                  className="w-full px-2 py-1.5 font-mono-num font-bold border border-slate-300 rounded bg-white text-slate-900"
                />
              </label>
            ) : (
              <label className="block space-y-0.5">
                <span className="text-[10px] font-semibold text-slate-600 block">
                  Fixed Trip Freight (₹)
                </span>
                <input
                  type="number"
                  min={0}
                  step={100}
                  value={fixedFreightInput}
                  onChange={(e) => setFixedFreightInput(e.target.value)}
                  className="w-full px-2 py-1.5 font-mono-num font-bold border border-slate-300 rounded bg-white text-slate-900"
                />
              </label>
            )}
          </div>

          {/* Truck Capacity Gauge Bar (when Capacity MT entered or loaded from Demand/Vehicle) */}
          {capMt > 0 && (
            <div
              className={`p-2 rounded-lg border text-[11px] space-y-1 ${
                isOverloaded
                  ? 'bg-red-50 border-red-300 text-red-900'
                  : 'bg-emerald-50/70 border-emerald-200 text-emerald-950'
              }`}
            >
              <div className="flex items-center justify-between font-semibold">
                <span className="flex items-center gap-1">
                  {isOverloaded && <AlertTriangle className="w-3.5 h-3.5 text-red-600" />}
                  {isOverloaded
                    ? `Overload +${Math.abs(diffMt).toFixed(2)} MT`
                    : `Remaining ${diffMt.toFixed(2)} MT (${Math.floor((diffMt * 1000) / 50)}×50kg / ${Math.floor((diffMt * 1000) / 25)}×25kg)`}
                </span>
                <span className="font-mono-num">{capPct}%</span>
              </div>
              <div className="h-1.5 w-full rounded-full bg-white/80 overflow-hidden border border-black/10">
                <div
                  style={{ width: `${Math.min(100, Math.max(0, capPct))}%` }}
                  className={`h-full transition-all ${
                    isOverloaded
                      ? 'bg-red-600'
                      : capPct >= 90
                      ? 'bg-amber-500'
                      : 'bg-emerald-600'
                  }`}
                />
              </div>
            </div>
          )}

          {/* Combined Totals Card */}
          <div className="p-2.5 rounded-lg bg-slate-50 border border-slate-200 space-y-1 font-mono-num">
            <div className="flex items-center justify-between">
              <span className="text-slate-600">Total Bags:</span>
              <strong className="text-slate-900">
                {totalBags.toLocaleString()} bags
                <span className="text-[10px] font-normal text-slate-500 ml-1">
                  ({qty50}×50 + {qty25}×25{qtyOther > 0 ? ` + ${qtyOther}×${otherKg}` : ''})
                </span>
              </strong>
            </div>
            <div className="flex items-center justify-between">
              <span className="text-slate-600">Total Weight:</span>
              <strong className="text-slate-900">
                {totalKg.toLocaleString()} kg ({totalMt.toFixed(2)} MT)
              </strong>
            </div>
            <div className="flex items-center justify-between">
              <span className="text-slate-600">Total Freight:</span>
              <strong className="text-blue-800">
                ₹{totalFreight.toLocaleString('en-IN')}
                {effectivePerMt > 0 && freightMode !== 'per_mt' && (
                  <span className="text-[10px] font-normal text-slate-500 ml-1">
                    (₹{Math.round(effectivePerMt)}/MT)
                  </span>
                )}
              </strong>
            </div>
            <div className="flex items-center justify-between text-[11px] pt-0.5 border-t border-slate-200">
              <span className="text-slate-600">50kg / 25kg Cost:</span>
              <strong className="text-emerald-800">
                ₹{freightPer50KgBag.toFixed(2)}/50kg · ₹{freightPer25KgBag.toFixed(2)}/25kg
              </strong>
            </div>
          </div>

          <button
            type="button"
            onClick={() => void handleCopySummary()}
            className="w-full py-1.5 px-3 rounded-md bg-blue-700 hover:bg-blue-800 text-white font-semibold flex items-center justify-center gap-1.5 transition-colors"
          >
            {copiedSummary ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
            {copiedSummary ? 'Copied Mixed Result!' : 'Copy Weight & Freight Result'}
          </button>
        </div>
      )}
    </div>
  );
};
