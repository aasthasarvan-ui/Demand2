import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  Copy,
  Database,
  Download,
  FileSpreadsheet,
  FileText,
  FlipVertical,
  FolderOpen,
  History,
  Image as ImageIcon,
  Layers,
  Plus,
  Printer,
  RefreshCw,
  RotateCcw,
  Save,
  Share2,
  Sparkles,
  Trash2,
  Truck,
  Upload,
  X,
} from 'lucide-react';
import {
  ArchiveRecord,
  DemandLogisticsMeta,
  DemandMatrixData,
  VehicleDirectoryEntry,
} from '../types/demand';
import {
  buildAllIndividualMatrices,
  getDemandMetaEntry,
  getDistinctDemandSummaries,
} from '../utils/demandEngine';
import {
  autoAssignLifoZones,
  BayAssignmentMode,
  buildBorderGutterRoute,
  buildEqualBayCapacities,
  collectOrderedMaterials,
  convertDemandMatrixToSequenceInput,
  DEFAULT_SEQUENCE_MATERIALS,
  exportLoadingPlanCsv,
  exportLoadingPlanLandscapePdf,
  GeneratedSequencePlan,
  generateSlipNumber,
  generateTruckLoadingSequencePlan,
  getPartyTotalBags,
  LoadingZone,
  parseExcelOrCsvForSequence,
  rebalanceBayCapacitiesOnEdit,
  renderLoadingPlanToCanvas,
  SequencePartyRow,
} from '../utils/loadingSequenceEngine';
import { copyTextToClipboard } from '../utils/clipboard';

import { WorkspaceBrandingConfig } from '../types/demand';
import { getDisplayBrandName } from '../utils/documentBranding';
import { getSpreadsheetFileAccept } from '../utils/watchFolderSync';

interface TruckLoadingSequenceViewProps {
  currentMatrix: DemandMatrixData | null;
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  vehicleDirectory: VehicleDirectoryEntry[];
  branding?: WorkspaceBrandingConfig;
  onToast?: (type: 'success' | 'info' | 'warning' | 'error', title: string, msg?: string) => void;
}

const SEQ_ARCHIVE_KEY = 'gaadidispatch_loading_seq_archive_v1';
const SEQ_PRINT_MODE_KEY = 'gaadidispatch_seq_print_mode_v1';

interface FlowPoint {
  x: number;
  y: number;
  cellLeft: number;
  cellRight: number;
  cellBottom: number;
}

interface FlowCurveGeometry {
  width: number;
  height: number;
  pathD: string;
  points: FlowPoint[];
}

function getPositionBadgeClass(position: string): string {
  if (position === 'Cabin Side' || position === 'Cabin Area') {
    return 'bg-indigo-50 text-indigo-800 border-indigo-200';
  }
  if (position === 'Gate / Dala Side' || position === 'Gate Area') {
    return 'bg-emerald-50 text-emerald-800 border-emerald-200';
  }
  return 'bg-slate-100 text-slate-700 border-slate-300';
}

export const TruckLoadingSequenceView: React.FC<TruckLoadingSequenceViewProps> = React.memo(({
  currentMatrix,
  archive,
  demandMeta,
  vehicleDirectory,
  branding,
  onToast,
}) => {
  const todayIso = useMemo(() => new Date().toISOString().split('T')[0], []);
  const notify = useCallback(
    (type: 'success' | 'info' | 'warning' | 'error', title: string, msg?: string) => {
      if (onToast) onToast(type, title, msg);
    },
    [onToast]
  );

  // 1. Header & Gaadi specs
  const [slipNo, setSlipNo] = useState<string>(() => generateSlipNumber('SLIP'));
  const [dispatchDate, setDispatchDate] = useState<string>(todayIso);
  const [vehicleNo, setVehicleNo] = useState<string>('');
  const [driverLabel, setDriverLabel] = useState<string>('');
  const [capacityBagsInput, setCapacityBagsInput] = useState<string>('400');
  const [numLinesInput, setNumLinesInput] = useState<string>('10');
  const [operatorName, setOperatorName] = useState<string>('Dispatch Supervisor');
  const [linkedDemandId, setLinkedDemandId] = useState<string>('');

  // Per-Bay Capacity & Auto-Sync Engine
  const [autoSyncBays, setAutoSyncBays] = useState<boolean>(true);
  const [customBayCapacities, setCustomBayCapacities] = useState<number[]>(() =>
    buildEqualBayCapacities(400, 10)
  );

  // Demand Table Data & Dynamic SKU columns
  const [baseMaterials, setBaseMaterials] = useState<string[]>(DEFAULT_SEQUENCE_MATERIALS);
  const [materialCodeMap, setMaterialCodeMap] = useState<Record<string, string>>({});
  const [rows, setRows] = useState<SequencePartyRow[]>([
    {
      id: 'init_row_1',
      party: '',
      pos: '',
      quantities: {},
      preferredZone: 'gate',
      bayMode: 'auto',
      customBays: [],
    },
  ]);
  const [newSkuDraft, setNewSkuDraft] = useState<string>('');
  const [selectedImportDemandId, setSelectedImportDemandId] = useState<string>('');
  const [priorityViewMode, setPriorityViewMode] = useState<'table' | 'cards'>('table');

  // Generated Result & Visual Flow Path & Print Color Mode
  const [generatedPlan, setGeneratedPlan] = useState<GeneratedSequencePlan | null>(null);
  const [showFlowPath, setShowFlowPath] = useState<boolean>(true);
  const [printColorMode, setPrintColorMode] = useState<'color' | 'bw'>(() => {
    try {
      const saved = localStorage.getItem(SEQ_PRINT_MODE_KEY);
      if (saved === 'bw' || saved === 'color') return saved;
    } catch {
      // ignore storage errors
    }
    return 'color';
  });
  const handleChangePrintMode = useCallback((mode: 'color' | 'bw') => {
    setPrintColorMode(mode);
    try {
      localStorage.setItem(SEQ_PRINT_MODE_KEY, mode);
    } catch {
      // ignore storage errors
    }
  }, []);
  const [flowGeometry, setFlowGeometry] = useState<FlowCurveGeometry>({
    width: 0,
    height: 0,
    pathD: '',
    points: [],
  });

  // Saved History & Modals
  const [savedSlips, setSavedSlips] = useState<GeneratedSequencePlan[]>(() => {
    try {
      const raw = localStorage.getItem(SEQ_ARCHIVE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed)) return parsed;
      }
    } catch {
      // ignore storage errors
    }
    return [];
  });
  const [showHistoryModal, setShowHistoryModal] = useState(false);
  const [sharePreview, setSharePreview] = useState<{
    dataUrl: string;
    blob: Blob;
    summaryText: string;
    phone: string;
  } | null>(null);

  const excelInputRef = useRef<HTMLInputElement | null>(null);
  const restoreInputRef = useRef<HTMLInputElement | null>(null);
  const printableSlipRef = useRef<HTMLDivElement | null>(null);
  const tableWrapperRef = useRef<HTMLDivElement | null>(null);
  const planTableRef = useRef<HTMLTableElement | null>(null);
  const planTbodyRef = useRef<HTMLTableSectionElement | null>(null);
  const autoLoadedDemandRef = useRef<string>('');

  const demandSummaries = useMemo(
    () => [...getDistinctDemandSummaries(archive)].reverse(),
    [archive]
  );

  const orderedMaterials = useMemo(
    () => collectOrderedMaterials(rows, baseMaterials),
    [rows, baseMaterials]
  );

  const resolvedMaterialCodes = useMemo(() => {
    const map: Record<string, string> = {};
    const registerItem = (materialCode?: string, productDescription?: string) => {
      const code = (materialCode || '').trim();
      const desc = (productDescription || '').trim();
      if (!code) return;
      if (desc && !map[desc]) map[desc] = code;
      if (desc && !map[`${desc} (${code})`]) map[`${desc} (${code})`] = code;
      if (!map[code]) map[code] = code;
    };
    archive.forEach((rec) => registerItem(rec.materialCode, rec.productDescription));
    if (currentMatrix?.products) {
      currentMatrix.products.forEach((p) => registerItem(p.materialCode, p.productDescription));
    }
    Object.entries(materialCodeMap).forEach(([k, v]) => {
      if (v && v.trim()) map[k] = v.trim();
    });
    return map;
  }, [archive, currentMatrix, materialCodeMap]);

  const capacityBags = Math.max(0, Math.floor(Number(capacityBagsInput) || 0));
  const numLines = Math.max(1, Math.min(30, Math.floor(Number(numLinesInput) || 10)));

  // Keep customBayCapacities & customBays synced when capacity or line count changes
  const prevCapLinesRef = useRef<{ cap: number; lines: number }>({ cap: capacityBags, lines: numLines });
  useEffect(() => {
    const prev = prevCapLinesRef.current;
    if (prev.cap !== capacityBags || prev.lines !== numLines) {
      prevCapLinesRef.current = { cap: capacityBags, lines: numLines };
      setCustomBayCapacities(buildEqualBayCapacities(capacityBags, numLines));
      if (numLines < prev.lines) {
        setRows((currRows) =>
          currRows.map((r) => {
            if (r.bayMode !== 'custom') return r;
            const validBays = r.customBays.filter((b) => b >= 1 && b <= numLines);
            return {
              ...r,
              customBays: validBays.length > 0 ? validBays : [numLines],
            };
          })
        );
      }
    }
  }, [capacityBags, numLines]);

  const sheetTotalBags = useMemo(
    () => rows.reduce((sum, r) => sum + getPartyTotalBags(r, orderedMaterials), 0),
    [rows, orderedMaterials]
  );

  const bayCapSum = useMemo(
    () => customBayCapacities.reduce((sum, c) => sum + (Number(c) || 0), 0),
    [customBayCapacities]
  );

  const persistSlips = useCallback((nextSlips: GeneratedSequencePlan[]) => {
    setSavedSlips(nextSlips);
    try {
      localStorage.setItem(SEQ_ARCHIVE_KEY, JSON.stringify(nextSlips));
    } catch {
      // ignore quota error
    }
  }, []);

  const loadMatrixIntoPlanner = useCallback(
    (matrix: DemandMatrixData, silent = false) => {
      const meta = getDemandMetaEntry(demandMeta, matrix.demandId);
      const vehUp = (matrix.vehicleNo || '').trim().toUpperCase();
      const dir = vehicleDirectory.find((v) => v.vehicleNo.trim().toUpperCase() === vehUp);
      const drvName = meta?.driverName || dir?.driverName || '';
      const drvMob = meta?.driverMobile || dir?.driverMobile || '';
      const driverStr = [drvName, drvMob].filter(Boolean).join(' · ');

      const converted = convertDemandMatrixToSequenceInput(matrix, driverStr);
      const cap = Math.max(1, converted.totalBags || meta?.maxBags || dir?.maxBags || 400);

      setRows(
        converted.rows.length > 0
          ? converted.rows
          : [
              {
                id: `empty_${Date.now()}`,
                party: '',
                pos: '',
                quantities: {},
                preferredZone: 'gate',
                bayMode: 'auto',
                customBays: [],
              },
            ]
      );
      setBaseMaterials(converted.materials.length > 0 ? converted.materials : DEFAULT_SEQUENCE_MATERIALS);
      setMaterialCodeMap(converted.materialCodes || {});
      setVehicleNo(converted.vehicleNo);
      setDriverLabel(converted.driver);
      setDispatchDate(converted.date);
      setCapacityBagsInput(String(cap));
      const suggestedLines = Math.min(16, Math.max(4, Math.min(10, Math.ceil(cap / 45))));
      setNumLinesInput(String(suggestedLines));
      setCustomBayCapacities(buildEqualBayCapacities(cap, suggestedLines));
      prevCapLinesRef.current = { cap, lines: suggestedLines };
      setLinkedDemandId(matrix.isMultiDemand ? '' : matrix.demandId);
      setSlipNo(
        matrix.colorCode
          ? `SEQ-${matrix.colorCode.replace(/[^A-Z0-9-]/gi, '')}`
          : generateSlipNumber('SEQ')
      );
      setGeneratedPlan(null);
      if (!silent) {
        notify(
          'success',
          'Demand Loaded into Sequence Planner',
          `${matrix.vehicleNo} · ${converted.rows.length} parties · ${converted.totalBags} bags`
        );
      }
    },
    [demandMeta, vehicleDirectory, notify]
  );

  // Auto-load Active Demand if present on first open & sheet currently blank
  useEffect(() => {
    if (
      currentMatrix &&
      !currentMatrix.isMultiDemand &&
      sheetTotalBags === 0 &&
      autoLoadedDemandRef.current !== currentMatrix.demandId
    ) {
      autoLoadedDemandRef.current = currentMatrix.demandId;
      loadMatrixIntoPlanner(currentMatrix, true);
    }
  }, [currentMatrix, sheetTotalBags, loadMatrixIntoPlanner]);

  const handleLoadFromSavedArchive = (demandId: string) => {
    setSelectedImportDemandId(demandId);
    if (!demandId) return;
    const allMatrices = buildAllIndividualMatrices(archive);
    const match = allMatrices.find(
      (m) => m.demandId.trim().toUpperCase() === demandId.trim().toUpperCase()
    );
    if (match) {
      loadMatrixIntoPlanner(match, false);
    }
  };

  const handleUploadExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const parsed = await parseExcelOrCsvForSequence(file);
      if (parsed.rows.length === 0) {
        notify('error', 'No Rows Found', 'Uploaded Excel/CSV had no valid party/quantity rows.');
        return;
      }
      const mats = parsed.materials.length > 0 ? parsed.materials : DEFAULT_SEQUENCE_MATERIALS;
      const totBags = parsed.rows.reduce((s, r) => s + getPartyTotalBags(r, mats), 0);
      setBaseMaterials(mats);
      setMaterialCodeMap(parsed.materialCodes || {});
      setRows(parsed.rows);
      if (totBags > 0) {
        setCapacityBagsInput(String(totBags));
        setCustomBayCapacities(buildEqualBayCapacities(totBags, numLines));
        prevCapLinesRef.current = { cap: totBags, lines: numLines };
      }
      setGeneratedPlan(null);
      notify('success', 'Excel Imported', `${parsed.rows.length} parties (${totBags} bags) loaded.`);
    } catch (err) {
      notify('error', 'Import Failed', err instanceof Error ? err.message : 'Invalid file');
    } finally {
      e.target.value = '';
    }
  };

  const buildPlanNow = useCallback(
    (
      overrideRows?: SequencePartyRow[],
      overrideBayCaps?: number[],
      saveToArchive = true
    ) => {
      const activeRows = overrideRows || rows;
      const total = activeRows.reduce((s, r) => s + getPartyTotalBags(r, orderedMaterials), 0);
      if (total <= 0) {
        notify('warning', 'Empty Quantities', 'Pehle kam se kam ek party me bag quantity enter karein.');
        return;
      }
      const effCap = capacityBags > 0 ? capacityBags : total;
      if (capacityBags <= 0) setCapacityBagsInput(String(total));

      const plan = generateTruckLoadingSequencePlan({
        slipNo,
        date: dispatchDate,
        operator: operatorName,
        vehicleNo,
        driver: driverLabel,
        capacity: effCap,
        numLines,
        rows: activeRows,
        materials: orderedMaterials,
        materialCodes: resolvedMaterialCodes,
        customBayCapacities: overrideBayCaps || customBayCapacities,
        linkedDemandId: linkedDemandId || undefined,
      });

      setGeneratedPlan(plan);
      if (saveToArchive) {
        const deduped = [
          plan,
          ...savedSlips.filter((s) => !(s.slipNo === plan.slipNo && s.vehicleNo === plan.vehicleNo)),
        ].slice(0, 50);
        persistSlips(deduped);
        notify('success', 'Loading Sequence Ready', `${plan.slipNo} · ${plan.numLines} bays generated.`);
      }
    },
    [
      rows,
      orderedMaterials,
      resolvedMaterialCodes,
      capacityBags,
      slipNo,
      dispatchDate,
      operatorName,
      vehicleNo,
      driverLabel,
      numLines,
      customBayCapacities,
      linkedDemandId,
      savedSlips,
      persistSlips,
      notify,
    ]
  );

  // Recalculate SVG Flow Path Coordinates along cell bottom tracks & border gutters (never overlapping digits)
  const recomputeFlowPath = useCallback(() => {
    if (!showFlowPath || !generatedPlan) {
      setFlowGeometry({ width: 0, height: 0, pathD: '', points: [] });
      return;
    }
    const wrapper = tableWrapperRef.current;
    const table = planTableRef.current;
    const tbody = planTbodyRef.current;
    if (!wrapper || !table || !tbody) return;

    const wrapperRect = wrapper.getBoundingClientRect();
    const w = Math.max(table.scrollWidth, table.offsetWidth);
    const h = Math.max(table.scrollHeight, table.offsetHeight);
    if (w <= 0 || h <= 0) return;

    const scrollL = wrapper.scrollLeft || 0;
    const scrollT = wrapper.scrollTop || 0;
    const points: FlowPoint[] = [];
    const trNodes = tbody.querySelectorAll('tr');
    trNodes.forEach((tr) => {
      const cells = tr.querySelectorAll('td[data-seq-qty]');
      cells.forEach((cell) => {
        const qty = Number(cell.getAttribute('data-seq-qty')) || 0;
        if (qty > 0) {
          const rect = cell.getBoundingClientRect();
          const cellLeft = rect.left - wrapperRect.left + scrollL;
          const cellRight = cellLeft + rect.width;
          const cellBottom = rect.top - wrapperRect.top + scrollT + rect.height;
          const x = cellLeft + rect.width / 2;
          const y = cellBottom - 4.5;
          if (x > 0 && y > 0) {
            points.push({ x, y, cellLeft, cellRight, cellBottom });
          }
        }
      });
    });

    if (points.length < 2) {
      setFlowGeometry({ width: w, height: h, pathD: '', points });
      return;
    }

    let d = `M ${points[0].x} ${points[0].y}`;
    for (let i = 0; i < points.length - 1; i++) {
      const segs = buildBorderGutterRoute(points[i], points[i + 1], 5, 4);
      segs.forEach((pt) => {
        d += ` L ${pt.x} ${pt.y}`;
      });
    }
    setFlowGeometry({ width: w, height: h, pathD: d, points });
  }, [showFlowPath, generatedPlan]);

  useEffect(() => {
    const id = window.setTimeout(recomputeFlowPath, 80);
    window.addEventListener('resize', recomputeFlowPath);
    let ro: ResizeObserver | null = null;
    if (typeof ResizeObserver !== 'undefined') {
      ro = new ResizeObserver(() => recomputeFlowPath());
      if (tableWrapperRef.current) ro.observe(tableWrapperRef.current);
      if (planTableRef.current) ro.observe(planTableRef.current);
    }
    return () => {
      window.clearTimeout(id);
      window.removeEventListener('resize', recomputeFlowPath);
      if (ro) ro.disconnect();
    };
  }, [recomputeFlowPath]);

  // Autofit A4 Landscape Print Handler
  const handleAutofitPrint = useCallback(() => {
    if (!generatedPlan || !printableSlipRef.current) return;
    const slipEl = printableSlipRef.current;
    if (tableWrapperRef.current) {
      tableWrapperRef.current.scrollLeft = 0;
    }

    // Measure full natural content width (including wide horizontal table) & height
    const tableW = planTableRef.current ? planTableRef.current.scrollWidth : slipEl.scrollWidth;
    const naturalW = Math.max(slipEl.scrollWidth, tableW + 28);
    const naturalH = Math.max(slipEl.scrollHeight, 1);

    // A4 Landscape printable area @ 96dpi with 5mm margin ≈ 1084 x 755 px (leave breathing room)
    const maxPrintW = 1055;
    const maxPrintH = 715;
    const fitScale = Math.max(
      0.38,
      Math.min(1, maxPrintW / naturalW, maxPrintH / naturalH)
    );

    const rootStyle = document.documentElement.style;
    rootStyle.setProperty('--seq-print-zoom', fitScale.toFixed(3));
    rootStyle.setProperty('--seq-print-w', `${naturalW}px`);
    document.body.classList.add('gd-printing-seq');
    if (printColorMode === 'bw') {
      document.body.classList.add('gd-printing-seq-bw');
    } else {
      document.body.classList.remove('gd-printing-seq-bw');
    }

    const cleanup = () => {
      document.body.classList.remove('gd-printing-seq');
      document.body.classList.remove('gd-printing-seq-bw');
      rootStyle.removeProperty('--seq-print-zoom');
      rootStyle.removeProperty('--seq-print-w');
      window.removeEventListener('afterprint', cleanup);
      window.setTimeout(recomputeFlowPath, 80);
    };

    window.addEventListener('afterprint', cleanup);

    requestAnimationFrame(() => {
      recomputeFlowPath();
      requestAnimationFrame(() => {
        window.print();
        window.setTimeout(cleanup, 12000);
      });
    });
  }, [generatedPlan, recomputeFlowPath, printColorMode]);

  const getPlanWithCodes = useCallback(
    (plan: GeneratedSequencePlan): GeneratedSequencePlan => ({
      ...plan,
      materialCodes: { ...resolvedMaterialCodes, ...(plan.materialCodes || {}) },
    }),
    [resolvedMaterialCodes]
  );

  const handleDownloadPng = () => {
    if (!generatedPlan) return;
    const isBw = printColorMode === 'bw';
    const enriched = getPlanWithCodes(generatedPlan);
    const canvas = renderLoadingPlanToCanvas(enriched, showFlowPath, isBw);
    const link = document.createElement('a');
    link.download = `Loading_Slip_${enriched.slipNo}_${enriched.vehicleNo}${isBw ? '_BW' : ''}.png`;
    link.href = canvas.toDataURL('image/png', 1.0);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    notify(
      'success',
      isBw ? 'B&W PNG Downloaded' : 'PNG Downloaded',
      'Complete high-resolution loading slip PNG saved.'
    );
  };

  const handleDownloadVectorPdf = async () => {
    if (!generatedPlan) return;
    const isBw = printColorMode === 'bw';
    const enriched = getPlanWithCodes(generatedPlan);
    const bytes = await exportLoadingPlanLandscapePdf(enriched, showFlowPath, isBw);
    const kb = Math.max(1, Math.round(bytes / 1024));
    notify(
      'success',
      isBw ? 'B&W Clear Vector PDF Downloaded' : 'Vector PDF Downloaded',
      `${kb} KB · Single-page A4 Landscape${isBw ? ' (No Color / Clear Print)' : ''} with Material Codes.`
    );
  };

  const handleOpenWhatsAppShare = async () => {
    if (!generatedPlan) return;
    const isBw = printColorMode === 'bw';
    const enriched = getPlanWithCodes(generatedPlan);
    const canvas = renderLoadingPlanToCanvas(enriched, showFlowPath, isBw);
    const dataUrl = canvas.toDataURL('image/png', 0.95);
    const blob = await new Promise<Blob | null>((resolve) =>
      canvas.toBlob((b) => resolve(b), 'image/png', 0.95)
    );
    if (!blob) return;

    const phoneMatch = generatedPlan.driver.match(/\b\d{10}\b/);
    const summaryText = [
      `*TRUCK LOADING SLIP: ${generatedPlan.slipNo}*`,
      `Date: ${generatedPlan.date} | Vehicle: ${generatedPlan.vehicleNo} (${generatedPlan.capacity} Bags, ${generatedPlan.numLines} Bays)`,
      `Driver: ${generatedPlan.driver} | Operator: ${generatedPlan.operator}`,
      `Verified LIFO Bay Sequence attached.`,
    ].join('\n');

    setSharePreview({
      dataUrl,
      blob,
      summaryText,
      phone: phoneMatch ? phoneMatch[0] : '',
    });
  };

  // Row / Priority Mutators
  const updateRowField = (idx: number, field: 'party' | 'pos', value: string) => {
    setRows((prev) => prev.map((r, i) => (i === idx ? { ...r, [field]: value } : r)));
  };

  const updateRowQty = (idx: number, mat: string, valStr: string) => {
    const qty = Math.max(0, Math.floor(Number(valStr) || 0));
    setRows((prev) =>
      prev.map((r, i) =>
        i === idx
          ? { ...r, quantities: { ...r.quantities, [mat]: qty } }
          : r
      )
    );
  };

  const addPartyRow = () => {
    setRows((prev) =>
      autoAssignLifoZones([
        ...prev,
        {
          id: `row_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
          party: `Party ${prev.length + 1}`,
          pos: '',
          quantities: {},
          preferredZone: 'middle',
          bayMode: 'auto',
          customBays: [],
        },
      ])
    );
  };

  const removePartyRow = (idx: number) => {
    if (rows.length <= 1) {
      notify('warning', 'Cannot Remove', 'At least one party row is required.');
      return;
    }
    setRows((prev) => autoAssignLifoZones(prev.filter((_, i) => i !== idx)));
  };

  const addMaterialColumn = () => {
    const clean = newSkuDraft.trim().toUpperCase();
    if (!clean) return;
    if (!baseMaterials.includes(clean)) {
      setBaseMaterials((prev) => [...prev, clean]);
    }
    setNewSkuDraft('');
  };

  const reorderPartyToPosition = (fromIdx: number, targetDropNo: number) => {
    const toIdx = targetDropNo - 1;
    if (toIdx === fromIdx || toIdx < 0 || toIdx >= rows.length) return;
    const next = [...rows];
    const [moved] = next.splice(fromIdx, 1);
    next.splice(toIdx, 0, moved);
    const updated = autoAssignLifoZones(next);
    setRows(updated);
    if (generatedPlan) buildPlanNow(updated, undefined, false);
  };

  const movePartyStep = (fromIdx: number, dir: -1 | 1) => {
    const toIdx = fromIdx + dir;
    if (toIdx < 0 || toIdx >= rows.length) return;
    reorderPartyToPosition(fromIdx, toIdx + 1);
  };

  const reverseAllSequence = () => {
    if (rows.length <= 1) return;
    const updated = autoAssignLifoZones([...rows].reverse());
    setRows(updated);
    if (generatedPlan) buildPlanNow(updated, undefined, false);
    notify('info', 'Sequence Flipped 180°', 'All party drop positions reversed.');
  };

  const applyPresetZones = (mode: 'lifo' | 'gate' | 'cabin') => {
    const updated =
      mode === 'lifo'
        ? autoAssignLifoZones(rows)
        : rows.map((r) => ({ ...r, preferredZone: mode as LoadingZone }));
    setRows(updated);
    if (generatedPlan) buildPlanNow(updated, undefined, false);
  };

  const duplicatePartyRow = (idx: number) => {
    const src = rows[idx];
    if (!src) return;
    const clone: SequencePartyRow = {
      id: `dup_${Date.now()}`,
      party: `${src.party || 'Party'} (Split)`,
      pos: src.pos ? `${src.pos}-B` : '',
      quantities: { ...src.quantities },
      preferredZone: 'middle',
      bayMode: src.bayMode,
      customBays: [...src.customBays],
    };
    const next = [...rows];
    next.splice(idx + 1, 0, clone);
    const updated = autoAssignLifoZones(next);
    setRows(updated);
    if (generatedPlan) buildPlanNow(updated, undefined, false);
  };

  const toggleBayMode = (idx: number, mode: BayAssignmentMode) => {
    const updated = rows.map((r, i) => {
      if (i !== idx) return r;
      const defaultBay = i === 0 ? 1 : Math.min(numLines, i + 1);
      return {
        ...r,
        bayMode: mode,
        customBays: mode === 'custom' && r.customBays.length === 0 ? [defaultBay] : r.customBays,
      };
    });
    setRows(updated);
    if (generatedPlan) buildPlanNow(updated, undefined, false);
  };

  const toggleCustomBayChip = (idx: number, bayNo: number) => {
    const updated = rows.map((r, i) => {
      if (i !== idx) return r;
      const exists = r.customBays.includes(bayNo);
      if (exists && r.customBays.length <= 1) {
        notify('info', 'Minimum 1 Bay', 'Kam se kam 1 bay select rehna zaroori hai.');
        return r;
      }
      const nextBays = exists
        ? r.customBays.filter((b) => b !== bayNo)
        : [...r.customBays, bayNo].sort((a, b) => a - b);
      return { ...r, bayMode: 'custom' as const, customBays: nextBays };
    });
    setRows(updated);
    if (generatedPlan) buildPlanNow(updated, undefined, false);
  };

  const handlePrepareNextGaadi = () => {
    setSlipNo(generateSlipNumber('SLIP'));
    setVehicleNo('');
    setDriverLabel('');
    setLinkedDemandId('');
    setSelectedImportDemandId('');
    setMaterialCodeMap({});
    setRows([
      {
        id: `next_${Date.now()}`,
        party: '',
        pos: '',
        quantities: {},
        preferredZone: 'gate',
        bayMode: 'auto',
        customBays: [],
      },
    ]);
    setGeneratedPlan(null);
    notify('info', 'Form Reset', 'Agli gaadi load karne ke liye planner ready hai.');
  };

  const handleBackupSlipsJson = () => {
    const json = JSON.stringify(
      { app: 'GaadiDispatchLoadingSequence', version: '2026.2', savedSlips },
      null,
      2
    );
    const blob = new Blob([json], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Loading_Sequence_Slips_${todayIso}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleRestoreSlipsJson = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const parsed = JSON.parse(String(reader.result || '{}'));
        if (Array.isArray(parsed.savedSlips)) {
          persistSlips(parsed.savedSlips);
          notify('success', 'Slips Restored', `${parsed.savedSlips.length} slips imported.`);
        }
      } catch {
        notify('error', 'Invalid Backup File');
      }
    };
    reader.readAsText(file);
    e.target.value = '';
  };

  const targetBayDensity = capacityBags > 0 && numLines > 0 ? Math.ceil(capacityBags / numLines) : 0;
  const capacityBalance = capacityBags - sheetTotalBags;

  return (
    <div className="space-y-4">
      {/* Top Planner Command Bar */}
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3 min-w-0">
          <div className="w-9 h-9 rounded-lg bg-sky-700 text-white flex items-center justify-center shrink-0">
            <Layers className="w-5 h-5" />
          </div>
          <div className="min-w-0">
            <h1 className="text-base font-bold text-slate-900">
              Truck Loading Sequence &amp; Bay Planner
            </h1>
            <p className="text-xs text-slate-500 truncate">
              LIFO Delivery Priority (Gate Unloads 1st ➔ Cabin Unloads Last) · Per-Bay Auto-Sync · Autofit A4 Landscape Print
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => setShowHistoryModal(true)}
            className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-slate-100 hover:bg-slate-200 text-slate-800 border border-slate-300 rounded-md"
          >
            <History className="w-3.5 h-3.5 text-sky-700" />
            <span>Slip History</span>
            <span className="px-1.5 py-0.2 rounded-full bg-amber-400 text-slate-950 font-mono-num text-[10px] font-bold">
              {savedSlips.length}
            </span>
          </button>

          <button
            type="button"
            onClick={handleBackupSlipsJson}
            className="gd-ui-btn inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold bg-slate-100 hover:bg-slate-200 text-slate-700 border border-slate-300 rounded-md"
          >
            <Save className="w-3.5 h-3.5" />
            Backup
          </button>
          <button
            type="button"
            onClick={() => restoreInputRef.current?.click()}
            className="gd-ui-btn inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold bg-slate-100 hover:bg-slate-200 text-slate-700 border border-slate-300 rounded-md"
          >
            <FolderOpen className="w-3.5 h-3.5" />
            Restore
          </button>
          <input
            ref={restoreInputRef}
            type="file"
            accept=".json"
            onChange={handleRestoreSlipsJson}
            className="hidden"
          />

          <button
            type="button"
            onClick={handlePrepareNextGaadi}
            className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-rose-50 hover:bg-rose-100 text-rose-800 border border-rose-200 rounded-md"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            Clean Form
          </button>
        </div>
      </div>

      {/* Section 1: Dispatch Slip & Gaadi Specs + Per-Bay Capacity Engine */}
      <section className="no-print bg-white border border-slate-200 rounded-lg p-4 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-2 pb-2.5 border-b border-slate-100">
          <h2 className="text-sm font-bold text-slate-900 flex items-center gap-2">
            <Truck className="w-4 h-4 text-sky-700" />
            1. Dispatch Slip &amp; Gaadi Specifications
          </h2>
          <div className="flex flex-wrap items-center gap-2">
            <label className="text-[11px] font-medium text-slate-500">Operator:</label>
            <input
              type="text"
              value={operatorName}
              onChange={(e) => setOperatorName(e.target.value)}
              className="gd-form-input px-2.5 py-1 text-xs font-semibold border border-slate-300 rounded bg-slate-50 text-slate-900 w-44"
            />
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-3 text-xs">
          <div>
            <label className="block font-semibold text-slate-600 mb-1">Dispatch Slip No.</label>
            <div className="flex">
              <input
                type="text"
                value={slipNo}
                onChange={(e) => setSlipNo(e.target.value.toUpperCase())}
                className="gd-form-input w-full px-2.5 py-1.5 border border-slate-300 rounded-l font-mono-num font-bold text-sky-800 uppercase bg-white"
              />
              <button
                type="button"
                onClick={() => setSlipNo(generateSlipNumber('SLIP'))}
                title="Generate New Slip No"
                className="gd-ui-btn px-2 bg-slate-100 border border-l-0 border-slate-300 rounded-r hover:bg-slate-200 text-slate-600"
              >
                <RefreshCw className="w-3.5 h-3.5" />
              </button>
            </div>
          </div>

          <div>
            <label className="block font-semibold text-slate-600 mb-1">Dispatch Date</label>
            <input
              type="date"
              value={dispatchDate}
              onChange={(e) => setDispatchDate(e.target.value)}
              className="gd-form-input w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num bg-white"
            />
          </div>

          <div>
            <label className="block font-semibold text-slate-600 mb-1">Total Capacity (Bags)</label>
            <input
              type="number"
              min={1}
              value={capacityBagsInput}
              onChange={(e) => setCapacityBagsInput(e.target.value)}
              placeholder="e.g. 400"
              className="gd-form-input w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num font-bold bg-white"
            />
          </div>

          <div>
            <label className="block font-semibold text-slate-600 mb-1">Total Lines / Bays</label>
            <input
              type="number"
              min={1}
              max={30}
              value={numLinesInput}
              onChange={(e) => setNumLinesInput(e.target.value)}
              placeholder="10"
              className="gd-form-input w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num font-bold bg-white"
            />
          </div>

          <div>
            <label className="block font-semibold text-slate-600 mb-1">Vehicle Reg No.</label>
            <input
              type="text"
              value={vehicleNo}
              onChange={(e) => setVehicleNo(e.target.value.toUpperCase())}
              placeholder="HR38X1446"
              className="gd-form-input w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num font-bold uppercase bg-white"
            />
          </div>

          <div>
            <label className="block font-semibold text-slate-600 mb-1">Driver Name &amp; Mobile</label>
            <input
              type="text"
              value={driverLabel}
              onChange={(e) => setDriverLabel(e.target.value)}
              placeholder="Manish (98XXXXXXXX)"
              className="gd-form-input w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white"
            />
          </div>
        </div>

        {/* Live Capacity Metrics Strip */}
        <div className="gd-kpi-strip grid grid-cols-2 sm:grid-cols-4 gap-3 text-xs bg-slate-50 border border-slate-200 p-2.5 rounded-lg font-mono-num">
          <div className="gd-kpi-card rounded bg-white/70 border border-slate-200/70">
            <span className="gd-kpi-label text-slate-500">Target Bay Density:</span>
            <strong className="gd-kpi-val ml-1 text-slate-900">{targetBayDensity} bags/bay</strong>
          </div>
          <div className="gd-kpi-card rounded bg-white/70 border border-slate-200/70">
            <span className="gd-kpi-label text-slate-500">Sheet Demand Total:</span>
            <strong className="gd-kpi-val ml-1 text-sky-700">{sheetTotalBags} bags</strong>
          </div>
          <div className="gd-kpi-card rounded bg-white/70 border border-slate-200/70">
            <span className="gd-kpi-label text-slate-500">Capacity Balance:</span>
            <strong
              className={`gd-kpi-val ml-1 ${
                capacityBags === 0
                  ? 'text-slate-500'
                  : capacityBalance === 0
                  ? 'text-emerald-700'
                  : capacityBalance > 0
                  ? 'text-amber-700'
                  : 'text-red-700'
              }`}
            >
              {capacityBags === 0
                ? 'Enter Capacity'
                : capacityBalance === 0
                ? '0 Bags (Balanced)'
                : capacityBalance > 0
                ? `+${capacityBalance} Bags Free`
                : `${Math.abs(capacityBalance)} Bags Over!`}
            </strong>
          </div>
          <div className="gd-kpi-card rounded bg-white/70 border border-slate-200/70">
            <span className="gd-kpi-label text-slate-500">Unloading Logic:</span>
            <strong className="gd-kpi-val ml-1 text-slate-900">LIFO (Gate 1st ➔ Cabin Last)</strong>
          </div>
        </div>

        {/* Per-Bay Custom Capacity & Auto-Sync Engine */}
        <div className="p-3 rounded-lg bg-sky-50/50 border border-sky-200 space-y-2.5">
          <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="flex items-center gap-2 font-bold text-sky-950">
              <span>Per-Bay Line Capacity &amp; Auto-Sync Balancing:</span>
              <span
                className={`px-2 py-0.5 rounded font-mono-num text-[11px] border ${
                  capacityBags > 0 && bayCapSum === capacityBags
                    ? 'bg-emerald-100 text-emerald-900 border-emerald-300'
                    : bayCapSum < capacityBags
                    ? 'bg-amber-100 text-amber-900 border-amber-300'
                    : 'bg-red-100 text-red-900 border-red-300'
                }`}
              >
                {bayCapSum} / {capacityBags} Bags
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <label className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={autoSyncBays}
                  onChange={(e) => setAutoSyncBays(e.target.checked)}
                  className="rounded border-slate-300 text-sky-700"
                />
                Auto-Sync Remaining Bays
              </label>
              <button
                type="button"
                onClick={() => {
                  const reset = buildEqualBayCapacities(capacityBags, numLines);
                  setCustomBayCapacities(reset);
                  if (generatedPlan) buildPlanNow(undefined, reset, false);
                }}
                className="gd-ui-btn px-2.5 py-1 text-[11px] font-semibold bg-white hover:bg-slate-100 text-slate-800 border border-slate-300 rounded"
              >
                Reset Equal
              </button>
            </div>
          </div>

          <div className="grid grid-cols-3 sm:grid-cols-5 md:grid-cols-10 gap-2">
            {customBayCapacities.map((cap, idx) => (
              <div
                key={`bay_cap_${idx}`}
                className="bg-white border border-sky-300 rounded-md p-1.5 text-center"
              >
                <div className="text-[10px] font-bold text-slate-500 uppercase">
                  L{idx + 1} {idx === 0 ? '(Cab)' : idx === numLines - 1 ? '(Gate)' : ''}
                </div>
                <input
                  type="number"
                  min={0}
                  max={capacityBags || 9999}
                  value={cap}
                  onChange={(e) => {
                    const next = rebalanceBayCapacitiesOnEdit(
                      customBayCapacities,
                      idx,
                      Number(e.target.value) || 0,
                      capacityBags,
                      autoSyncBays
                    );
                    setCustomBayCapacities(next);
                    if (generatedPlan) buildPlanNow(undefined, next, false);
                  }}
                  className="w-full text-center font-mono-num font-bold text-sm text-sky-950 focus:outline-none"
                />
              </div>
            ))}
          </div>
        </div>
      </section>

      {/* Section 2: Load Demand Source (Active Demand, Archive, Excel/CSV, Manual) */}
      <section className="no-print bg-white border border-slate-200 rounded-lg p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h2 className="text-sm font-bold text-slate-900 flex items-center gap-2">
            <Database className="w-4 h-4 text-emerald-700" />
            2. Load Demand Source (Active Truck, Saved Demand, Excel/CSV, or Direct Edit)
          </h2>

          <div className="flex flex-wrap items-center gap-2">
            {currentMatrix && !currentMatrix.isMultiDemand && (
              <button
                type="button"
                onClick={() => loadMatrixIntoPlanner(currentMatrix)}
                className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
              >
                <Sparkles className="w-3.5 h-3.5" />
                Load Active Demand ({currentMatrix.vehicleNo} · {currentMatrix.colorCode})
              </button>
            )}

            <select
              aria-label="Import saved demand into sequence planner"
              value={selectedImportDemandId}
              onChange={(e) => handleLoadFromSavedArchive(e.target.value)}
              className="gd-form-input px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white font-medium max-w-xs"
            >
              <option value="">-- Choose Saved Archive Demand ({demandSummaries.length}) --</option>
              {demandSummaries.map((d) => (
                <option key={d.demandId} value={d.demandId}>
                  {d.colorCode} · {d.vehicleNo} ({d.totalQty} bags)
                </option>
              ))}
            </select>

            <button
              type="button"
              onClick={() => excelInputRef.current?.click()}
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-emerald-900 bg-emerald-50 hover:bg-emerald-100 border border-emerald-300 rounded-md"
            >
              <Upload className="w-3.5 h-3.5" />
              Upload Excel / CSV
            </button>
            <input
              ref={excelInputRef}
              type="file"
              accept={getSpreadsheetFileAccept()}
              onChange={handleUploadExcel}
              className="hidden"
            />
          </div>
        </div>
      </section>

      {/* Section 3: Editable Demand Sheet Matrix */}
      <section className="no-print bg-white border border-slate-200 rounded-lg p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h2 className="text-sm font-bold text-slate-900">
            3. Confirmed Demand Sheet (Editable Matrix · {rows.length} Parties)
          </h2>

          <div className="flex flex-wrap items-center gap-2">
            <div className="flex items-center gap-1">
              <input
                type="text"
                value={newSkuDraft}
                onChange={(e) => setNewSkuDraft(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    addMaterialColumn();
                  }
                }}
                placeholder="Add SKU column..."
                className="gd-form-input px-2 py-1 text-xs border border-slate-300 rounded w-32 font-mono-num"
              />
              <button
                type="button"
                onClick={addMaterialColumn}
                className="gd-ui-btn px-2 py-1 text-xs font-semibold bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded"
              >
                + SKU
              </button>
            </div>
            <button
              type="button"
              onClick={addPartyRow}
              className="gd-ui-btn inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold bg-sky-700 hover:bg-sky-800 text-white rounded-md"
            >
              <Plus className="w-3.5 h-3.5" />
              Add Party Row
            </button>
          </div>
        </div>

        <div className="overflow-x-auto border border-slate-200 rounded-lg">
          <table className="w-full text-xs border-collapse whitespace-nowrap">
            <thead className="bg-slate-100 text-slate-700 font-bold uppercase text-[11px] border-b border-slate-200">
              <tr>
                <th className="p-2 border-r border-slate-200 text-center w-9">#</th>
                <th className="p-2 border-r border-slate-200 min-w-[185px] text-left">
                  Party / Customer Details
                </th>
                <th className="p-2 border-r border-slate-200 text-center w-28">POS / DR Code</th>
                {orderedMaterials.map((mat) => {
                  const code = resolvedMaterialCodes[mat];
                  return (
                    <th key={`hdr_${mat}`} className="p-2 border-r border-slate-200 text-center min-w-[74px]">
                      {code && (
                        <span className="block text-[9px] font-mono-num font-bold text-sky-700 leading-tight mb-0.5">
                          {code}
                        </span>
                      )}
                      <span>{mat}</span>
                    </th>
                  );
                })}
                <th className="p-2 border-r border-slate-200 text-center bg-slate-200/60 w-20">
                  Total
                </th>
                <th className="p-2 text-center w-12">Del</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {rows.map((row, rIdx) => {
                const rowSum = getPartyTotalBags(row, orderedMaterials);
                return (
                  <tr key={row.id} className="hover:bg-slate-50">
                    <td className="p-1.5 border-r border-slate-200 text-center font-mono-num font-bold text-slate-500">
                      {rIdx + 1}
                    </td>
                    <td className="p-1.5 border-r border-slate-200">
                      <input
                        type="text"
                        value={row.party}
                        onChange={(e) => updateRowField(rIdx, 'party', e.target.value)}
                        placeholder={`Party ${rIdx + 1}`}
                        className="w-full px-2 py-1 border border-slate-200 rounded font-medium text-slate-900"
                      />
                    </td>
                    <td className="p-1.5 border-r border-slate-200">
                      <input
                        type="text"
                        value={row.pos}
                        onChange={(e) => updateRowField(rIdx, 'pos', e.target.value.toUpperCase())}
                        placeholder="DR14472"
                        className="w-full px-2 py-1 border border-slate-200 rounded text-center font-mono-num font-bold text-sky-800 uppercase"
                      />
                    </td>
                    {orderedMaterials.map((mat) => {
                      const val = row.quantities[mat] || 0;
                      return (
                        <td key={`${row.id}_${mat}`} className="p-1 border-r border-slate-200 text-center">
                          <input
                            type="number"
                            min={0}
                            value={val > 0 ? val : ''}
                            placeholder="0"
                            onChange={(e) => updateRowQty(rIdx, mat, e.target.value)}
                            className={`w-14 px-1 py-1 text-center font-mono-num border rounded ${
                              val > 0
                                ? 'bg-amber-50 border-amber-300 font-bold text-amber-950'
                                : 'border-slate-200 text-slate-700'
                            }`}
                          />
                        </td>
                      );
                    })}
                    <td className="p-2 border-r border-slate-200 text-center font-mono-num font-bold text-slate-900 bg-slate-50">
                      {rowSum}
                    </td>
                    <td className="p-1.5 text-center">
                      <button
                        type="button"
                        onClick={() => removePartyRow(rIdx)}
                        title="Delete Party Row"
                        className="p-1 text-red-600 hover:bg-red-50 rounded"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  </tr>
                );
              })}
            </tbody>
            <tfoot className="bg-sky-50 font-bold text-slate-900 border-t-2 border-sky-300">
              <tr>
                <td colSpan={3} className="p-2 border-r border-slate-300 text-right pr-3 uppercase text-[11px]">
                  TOTAL DEMAND:
                </td>
                {orderedMaterials.map((mat) => {
                  const colSum = rows.reduce((s, r) => s + (r.quantities[mat] || 0), 0);
                  return (
                    <td
                      key={`ft_${mat}`}
                      className={`p-2 border-r border-slate-300 text-center font-mono-num ${
                        colSum > 0 ? 'bg-sky-100/70' : 'text-slate-400'
                      }`}
                    >
                      {colSum}
                    </td>
                  );
                })}
                <td className="p-2 border-r border-slate-300 text-center font-mono-num font-black text-sky-950 bg-sky-200">
                  {sheetTotalBags}
                </td>
                <td />
              </tr>
            </tfoot>
          </table>
        </div>
      </section>

      {/* Section 4: Delivery & Unloading Sequence Configuration */}
      <section className="no-print bg-white border border-slate-200 rounded-lg p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2 pb-2.5 border-b border-slate-100">
          <div>
            <h2 className="text-sm font-bold text-slate-900">
              4. Party Delivery Sequence &amp; Bay Location (LIFO Auto-Reindex)
            </h2>
            <p className="text-xs text-slate-500">
              Drop #1 = sabse pehle utregi (Gate / Dala side) · Last Drop = sabse aakhir me (Cabin side).
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-1.5">
            <div className="inline-flex rounded-md border border-slate-300 p-0.5 bg-slate-100">
              <button
                type="button"
                onClick={() => setPriorityViewMode('table')}
                className={`gd-subtab-btn px-2.5 py-1 text-[11px] font-semibold rounded ${
                  priorityViewMode === 'table' ? 'bg-white text-sky-800 shadow-xs' : 'text-slate-600'
                }`}
              >
                Table View
              </button>
              <button
                type="button"
                onClick={() => setPriorityViewMode('cards')}
                className={`gd-subtab-btn px-2.5 py-1 text-[11px] font-semibold rounded ${
                  priorityViewMode === 'cards' ? 'bg-white text-sky-800 shadow-xs' : 'text-slate-600'
                }`}
              >
                Cards View
              </button>
            </div>

            <button
              type="button"
              onClick={() => applyPresetZones('lifo')}
              className="gd-ui-btn px-2.5 py-1 text-[11px] font-semibold bg-sky-50 hover:bg-sky-100 text-sky-800 border border-sky-200 rounded"
            >
              Auto LIFO
            </button>
            <button
              type="button"
              onClick={() => applyPresetZones('gate')}
              className="gd-ui-btn px-2.5 py-1 text-[11px] font-semibold bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-200 rounded"
            >
              All Gate
            </button>
            <button
              type="button"
              onClick={() => applyPresetZones('cabin')}
              className="gd-ui-btn px-2.5 py-1 text-[11px] font-semibold bg-indigo-50 hover:bg-indigo-100 text-indigo-800 border border-indigo-200 rounded"
            >
              All Cabin
            </button>
            <button
              type="button"
              onClick={reverseAllSequence}
              className="gd-ui-btn inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-slate-100 hover:bg-slate-200 text-slate-800 border border-slate-300 rounded"
            >
              <FlipVertical className="w-3 h-3" />
              Flip 180°
            </button>
          </div>
        </div>

        {priorityViewMode === 'table' ? (
          <div className="overflow-x-auto border border-slate-200 rounded-lg">
            <table className="w-full text-xs border-collapse whitespace-nowrap">
              <thead className="bg-slate-100 text-slate-700 font-bold uppercase text-[11px] border-b border-slate-200">
                <tr>
                  <th className="p-2 border-r border-slate-200 text-center w-44">Drop Sequence</th>
                  <th className="p-2 border-r border-slate-200 text-center w-28">POS / DR</th>
                  <th className="p-2 border-r border-slate-200 text-left min-w-[180px]">Party Name</th>
                  <th className="p-2 border-r border-slate-200 text-center w-20">Bags</th>
                  <th className="p-2 border-r border-slate-200 text-left w-52">Target Bay Zone</th>
                  <th className="p-2 border-r border-slate-200 text-left min-w-[230px]">
                    Bay Assignment (Auto vs Custom L1..L{numLines})
                  </th>
                  <th className="p-2 text-center w-32">Actions</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {rows.map((row, idx) => {
                  const totalBags = getPartyTotalBags(row, orderedMaterials);
                  return (
                    <tr key={row.id} className="hover:bg-sky-50/40">
                      <td className="p-2 border-r border-slate-200 text-center">
                        <div className="inline-flex items-center gap-1.5">
                          <span className="w-5 h-5 rounded-full bg-sky-700 text-white font-mono-num font-bold text-[10px] inline-flex items-center justify-center">
                            {idx + 1}
                          </span>
                          <select
                            value={idx + 1}
                            onChange={(e) => reorderPartyToPosition(idx, Number(e.target.value))}
                            className="px-2 py-1 text-xs font-semibold border border-sky-300 rounded bg-white text-sky-950"
                          >
                            {rows.map((_, posIdx) => (
                              <option key={posIdx + 1} value={posIdx + 1}>
                                Drop #{posIdx + 1}{' '}
                                {posIdx === 0
                                  ? '(Gate)'
                                  : posIdx === rows.length - 1
                                  ? '(Cabin)'
                                  : '(Mid)'}
                              </option>
                            ))}
                          </select>
                        </div>
                      </td>
                      <td className="p-2 border-r border-slate-200 text-center font-mono-num font-bold text-sky-800">
                        {row.pos || `DR-${idx + 1}`}
                      </td>
                      <td className="p-2 border-r border-slate-200 font-semibold text-slate-900">
                        {row.party || `Party ${idx + 1}`}
                      </td>
                      <td className="p-2 border-r border-slate-200 text-center font-mono-num font-bold bg-slate-50">
                        {totalBags}
                      </td>
                      <td className="p-2 border-r border-slate-200">
                        <select
                          value={row.preferredZone}
                          onChange={(e) => {
                            const updated = rows.map((r, i) =>
                              i === idx ? { ...r, preferredZone: e.target.value as LoadingZone } : r
                            );
                            setRows(updated);
                            if (generatedPlan) buildPlanNow(updated, undefined, false);
                          }}
                          className="w-full px-2 py-1 text-xs font-semibold border border-slate-300 rounded bg-white"
                        >
                          <option value="gate">Gate Side (Unloads 1st)</option>
                          <option value="middle">Middle Bays (Mid Route)</option>
                          <option value="cabin">Cabin Side (Peeche - Last)</option>
                        </select>
                      </td>
                      <td className="p-2 border-r border-slate-200">
                        <div className="flex flex-wrap items-center gap-1.5">
                          <select
                            value={row.bayMode}
                            onChange={(e) =>
                              toggleBayMode(idx, e.target.value as BayAssignmentMode)
                            }
                            className="px-1.5 py-1 text-[11px] font-bold border border-slate-300 rounded bg-white"
                          >
                            <option value="auto">Auto (LIFO)</option>
                            <option value="custom">Custom Bay</option>
                          </select>
                          {row.bayMode === 'custom' && (
                            <div className="flex flex-wrap gap-1">
                              {Array.from({ length: numLines }, (_, b) => b + 1).map((bNo) => {
                                const selected = row.customBays.includes(bNo);
                                return (
                                  <button
                                    key={bNo}
                                    type="button"
                                    onClick={() => toggleCustomBayChip(idx, bNo)}
                                    className={`px-1.5 py-0.5 rounded text-[10px] font-mono-num font-bold border ${
                                      selected
                                        ? 'bg-sky-700 text-white border-sky-800'
                                        : 'bg-slate-100 text-slate-700 border-slate-300 hover:bg-slate-200'
                                    }`}
                                  >
                                    L{bNo}
                                  </button>
                                );
                              })}
                            </div>
                          )}
                        </div>
                      </td>
                      <td className="p-2 text-center">
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            disabled={idx === 0}
                            onClick={() => movePartyStep(idx, -1)}
                            title="Move Up"
                            className="p-1 rounded bg-slate-100 hover:bg-slate-200 border border-slate-200 disabled:opacity-40"
                          >
                            <ArrowUp className="w-3 h-3" />
                          </button>
                          <button
                            type="button"
                            disabled={idx === rows.length - 1}
                            onClick={() => movePartyStep(idx, 1)}
                            title="Move Down"
                            className="p-1 rounded bg-slate-100 hover:bg-slate-200 border border-slate-200 disabled:opacity-40"
                          >
                            <ArrowDown className="w-3 h-3" />
                          </button>
                          <button
                            type="button"
                            onClick={() => duplicatePartyRow(idx)}
                            title="Multiply / Split Party Order"
                            className="px-2 py-0.5 text-[10px] font-bold bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-200 rounded"
                          >
                            Split
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        ) : (
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-3">
            {rows.map((row, idx) => {
              const totalBags = getPartyTotalBags(row, orderedMaterials);
              return (
                <div
                  key={row.id}
                  className="p-3 bg-slate-50 rounded-lg border border-slate-200 space-y-2 text-xs"
                >
                  <div className="flex items-center justify-between gap-2 pb-1.5 border-b border-slate-200">
                    <div className="flex items-center gap-1.5 min-w-0">
                      <span className="w-5 h-5 rounded-full bg-sky-700 text-white font-mono-num font-bold text-[10px] flex items-center justify-center shrink-0">
                        {idx + 1}
                      </span>
                      <span className="font-mono-num font-bold text-sky-900 truncate">
                        {row.pos || `DR-${idx + 1}`}
                      </span>
                    </div>
                    <div className="flex items-center gap-1 shrink-0">
                      <select
                        value={idx + 1}
                        onChange={(e) => reorderPartyToPosition(idx, Number(e.target.value))}
                        className="px-1.5 py-0.5 text-[11px] font-semibold border border-sky-300 rounded bg-white"
                      >
                        {rows.map((_, posIdx) => (
                          <option key={posIdx + 1} value={posIdx + 1}>
                            Drop #{posIdx + 1}
                          </option>
                        ))}
                      </select>
                      <button
                        type="button"
                        onClick={() => duplicatePartyRow(idx)}
                        className="px-1.5 py-0.5 text-[10px] font-bold bg-emerald-50 text-emerald-800 border border-emerald-200 rounded"
                      >
                        Split
                      </button>
                    </div>
                  </div>
                  <div className="flex items-center justify-between">
                    <span className="font-semibold text-slate-900 truncate">
                      {row.party || `Party ${idx + 1}`}
                    </span>
                    <span className="font-mono-num font-bold text-sky-800">{totalBags} Bags</span>
                  </div>
                  <select
                    value={row.preferredZone}
                    onChange={(e) => {
                      const updated = rows.map((r, i) =>
                        i === idx ? { ...r, preferredZone: e.target.value as LoadingZone } : r
                      );
                      setRows(updated);
                      if (generatedPlan) buildPlanNow(updated, undefined, false);
                    }}
                    className="w-full px-2 py-1 text-xs font-semibold border border-slate-300 rounded bg-white"
                  >
                    <option value="gate">Gate Side (Unloads 1st)</option>
                    <option value="middle">Middle Bays</option>
                    <option value="cabin">Cabin Side (Last)</option>
                  </select>
                </div>
              );
            })}
          </div>
        )}

        <div className="flex flex-wrap items-center justify-between gap-3 pt-2">
          <span className="text-xs text-slate-500">
            Serial dropdown se sequence badalne par baki parties automatically re-index ho jati hain.
          </span>
          <button
            type="button"
            onClick={() => buildPlanNow()}
            className="gd-ui-btn inline-flex items-center gap-2 px-5 py-2 text-xs font-bold text-white bg-sky-700 hover:bg-sky-800 rounded-md shadow-xs"
          >
            <Sparkles className="w-4 h-4" />
            Generate Final Loading Plan &amp; Autofit Slip
          </button>
        </div>
      </section>

      {/* Section 5: Generated Loading Plan & Autofit Printable Slip */}
      {generatedPlan && (
        <section className="space-y-4">
          {/* Action Bar */}
          <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
            <div>
              <h3 className="text-sm font-bold text-slate-900">
                Dispatch Loading Plan Ready ({generatedPlan.slipNo})
              </h3>
              <p className="text-xs text-slate-500">
                Auto-saved to Slip History · Single-Page Autofit A4 Landscape Print ready
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div
                className="inline-flex rounded-md border border-slate-300 p-0.5 bg-slate-100"
                title="Switch Slip Print & PDF Format between Color and Pure B&W Clear (No Color)"
              >
                <button
                  type="button"
                  onClick={() => handleChangePrintMode('color')}
                  className={`gd-subtab-btn px-2.5 py-1 text-[11px] font-bold rounded transition-colors ${
                    printColorMode === 'color'
                      ? 'bg-sky-700 text-white shadow-xs'
                      : 'text-slate-700 hover:text-slate-950'
                  }`}
                >
                  Color
                </button>
                <button
                  type="button"
                  onClick={() => handleChangePrintMode('bw')}
                  className={`gd-subtab-btn px-2.5 py-1 text-[11px] font-bold rounded transition-colors ${
                    printColorMode === 'bw'
                      ? 'bg-slate-950 text-white shadow-xs'
                      : 'text-slate-700 hover:text-slate-950'
                  }`}
                >
                  B&amp;W Clear (No Color)
                </button>
              </div>

              <button
                type="button"
                onClick={handlePrepareNextGaadi}
                className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold bg-amber-400 hover:bg-amber-500 text-slate-950 rounded-md"
              >
                <Plus className="w-3.5 h-3.5" />
                Next Gaadi
              </button>
              <button
                type="button"
                onClick={() => void handleDownloadVectorPdf()}
                className="gd-ui-btn inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-bold bg-rose-600 hover:bg-rose-700 text-white rounded-md"
              >
                <FileText className="w-3.5 h-3.5" />
                {printColorMode === 'bw' ? 'B&W Landscape PDF' : 'Landscape PDF'}
              </button>
              <button
                type="button"
                onClick={() => void handleOpenWhatsAppShare()}
                className="gd-ui-btn inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-bold bg-emerald-600 hover:bg-emerald-700 text-white rounded-md"
              >
                <Share2 className="w-3.5 h-3.5" />
                WhatsApp Share
              </button>
              <button
                type="button"
                onClick={handleDownloadPng}
                className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-slate-100 hover:bg-slate-200 text-slate-800 border border-slate-300 rounded-md"
              >
                <ImageIcon className="w-3.5 h-3.5" />
                Save PNG
              </button>
              <button
                type="button"
                onClick={() => exportLoadingPlanCsv(getPlanWithCodes(generatedPlan))}
                className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-slate-700 hover:bg-slate-800 text-white rounded-md"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                CSV
              </button>
              <button
                type="button"
                onClick={handleAutofitPrint}
                className="gd-ui-btn inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-bold bg-slate-900 hover:bg-slate-800 text-white rounded-md"
              >
                <Printer className="w-3.5 h-3.5" />
                {printColorMode === 'bw' ? 'Print B&W Clear (A4)' : 'Print Slip (Autofit A4)'}
              </button>
            </div>
          </div>

          {/* Printable Loading Slip Container */}
          <div
            id="gd-seq-printable-slip"
            ref={printableSlipRef}
            className={`gd-seq-printable-slip bg-white border border-slate-300 rounded-lg p-5 space-y-4 font-mono-num ${
              printColorMode === 'bw' ? 'gd-seq-bw-slip' : ''
            }`}
          >
            {/* Header */}
            <div className="border-b-2 border-slate-900 pb-2.5">
              <div className="flex justify-between items-start gap-4">
                <div>
                  <div className="text-[10px] font-bold uppercase tracking-widest text-slate-500">
                    {(branding?.companyLegalName || '').trim() || getDisplayBrandName(branding)}
                  </div>
                  <h2 className="text-lg font-black text-slate-900 tracking-tight">
                    TRUCK LOADING MANIFEST &amp; BAY SEQUENCE
                  </h2>
                  <p className="text-[11px] font-bold uppercase tracking-wider text-slate-600">
                    LIFO BAY STAGING &amp; DISPATCH LOADING SLIP
                  </p>
                </div>
                <div className="text-right shrink-0">
                  <span className="text-[10px] font-bold text-slate-500 uppercase block">
                    Slip No.
                  </span>
                  <p className="text-sm font-black text-sky-800">{generatedPlan.slipNo}</p>
                  <span className="text-[11px] text-slate-600">
                    Date: <strong className="text-slate-900">{generatedPlan.date}</strong>
                  </span>
                </div>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5 mt-2.5 bg-slate-50 p-2 rounded border border-slate-200 text-xs">
                <div>
                  <span className="text-[10px] text-slate-500 block">Vehicle Reg No:</span>
                  <strong className="text-slate-900 text-sm">{generatedPlan.vehicleNo}</strong>
                </div>
                <div>
                  <span className="text-[10px] text-slate-500 block">Driver Details:</span>
                  <strong className="text-slate-900 text-sm">{generatedPlan.driver}</strong>
                </div>
                <div>
                  <span className="text-[10px] text-slate-500 block">Total Capacity:</span>
                  <strong className="text-slate-900 text-sm">
                    {generatedPlan.capacity} Bags
                  </strong>
                </div>
                <div>
                  <span className="text-[10px] text-slate-500 block">Loading Structure:</span>
                  <strong className="text-sky-800 text-sm">
                    {generatedPlan.numLines} Bays / Lines
                  </strong>
                </div>
              </div>
            </div>

            {/* Party Allocation Summary */}
            <div>
              <h4 className="text-[11px] font-bold uppercase tracking-wider text-slate-600 mb-1.5">
                Party Zone &amp; Bay Mapping Summary
              </h4>
              <div className="overflow-x-auto border-2 border-slate-900 rounded">
                <table className="w-full text-xs text-left border-collapse gd-seq-solid-table">
                  <thead className="bg-slate-100 text-slate-900 font-bold">
                    <tr>
                      <th className="p-2 border-r border-slate-400">Party / Customer Details</th>
                      <th className="p-2 border-r border-slate-400 text-center w-28">
                        POS / DR Code
                      </th>
                      <th className="p-2 border-r border-slate-400 text-center w-44">
                        Target Zone
                      </th>
                      <th className="p-2 border-r border-slate-400 text-center">
                        Assigned Lines / Bays
                      </th>
                      <th className="p-2 text-right w-24">Total Bags</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-300 bg-white">
                    {generatedPlan.sortedRows.map((row) => {
                      const partyKey = `${row.pos || row.party || 'Party'}#${row.originalIndex}`;
                      const linesArr = generatedPlan.partyLineAllocation[partyKey] || [];
                      const partyTotal = getPartyTotalBags(row, generatedPlan.materials);
                      return (
                        <tr key={`sum_${row.id}`}>
                          <td className="p-1.5 border-r border-slate-300 font-semibold text-slate-900">
                            <span className="text-[10px] font-bold text-slate-500 mr-1.5">
                              Drop #{row.dropNumber}
                            </span>
                            {row.party || 'Customer'}
                          </td>
                          <td className="p-1.5 border-r border-slate-300 text-center font-bold text-sky-800">
                            {row.pos || '—'}
                          </td>
                          <td className="p-1.5 border-r border-slate-300 text-center">
                            <span
                              className={`inline-block px-2 py-0.5 rounded border text-[10px] font-bold ${
                                row.zone === 'cabin'
                                  ? 'bg-indigo-50 text-indigo-800 border-indigo-200'
                                  : row.zone === 'gate'
                                  ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                                  : 'bg-blue-50 text-blue-800 border-blue-200'
                              }`}
                            >
                              {row.zone === 'cabin'
                                ? 'Cabin Side (Unloads Last)'
                                : row.zone === 'gate'
                                ? 'Gate Side (Unloads 1st)'
                                : 'Middle Bay'}
                            </span>
                          </td>
                          <td className="p-1.5 border-r border-slate-300 text-center">
                            <div className="flex flex-wrap justify-center gap-1">
                              {linesArr.map((l) => (
                                <span
                                  key={l}
                                  className="px-1.5 py-0.5 rounded bg-sky-50 text-sky-800 border border-sky-200 font-bold text-[10px]"
                                >
                                  Line {l}
                                </span>
                              ))}
                            </div>
                          </td>
                          <td className="p-1.5 text-right font-black text-slate-900">
                            {partyTotal} Bags
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Line-Wise Final Chart */}
            <div>
              <div className="flex flex-wrap items-center justify-between gap-2 mb-1.5">
                <h4 className="text-[11px] font-bold uppercase tracking-wider text-slate-600">
                  Final Line-Wise Loading Chart (Line 1 Cabin to Line {generatedPlan.numLines} Gate)
                </h4>
                <button
                  type="button"
                  onClick={() => setShowFlowPath((v) => !v)}
                  className="no-print px-2.5 py-1 text-[11px] font-bold rounded bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-300"
                >
                  {showFlowPath ? 'Hide Flow Path Line' : 'Show Flow Path Line'}
                </button>
              </div>

              <div className="no-print mb-2 p-2 rounded bg-amber-50 border border-amber-300 text-amber-950 text-[11px]">
                <strong>Warehouse Loader Rule (Shared Bays):</strong> Jis bay me do parties ka maal
                hai, usme pehle <strong>Step 1 (Cabin side / Peeche)</strong> lagayein, phir{' '}
                <strong>Step 2 (Gate side / Aage)</strong> lagayein taaki Dala khulte hi Step 2 pehle
                utre.
              </div>

              <div
                ref={tableWrapperRef}
                onScroll={recomputeFlowPath}
                className="relative overflow-x-auto border-2 border-slate-900 rounded"
              >
                {showFlowPath && flowGeometry.width > 0 && flowGeometry.pathD && (
                  <svg
                    width={flowGeometry.width}
                    height={flowGeometry.height}
                    style={{ width: flowGeometry.width, height: flowGeometry.height }}
                    className="gd-seq-flow-svg absolute top-0 left-0 pointer-events-none z-10"
                  >
                    <defs>
                      <marker
                        id="gd-seq-arrow"
                        viewBox="0 0 10 10"
                        refX="7"
                        refY="5"
                        markerWidth="4"
                        markerHeight="4"
                        orient="auto-start-reverse"
                      >
                        <path
                          d="M 0 2 L 8 5 L 0 8 z"
                          fill={printColorMode === 'bw' ? '#000000' : '#dc2626'}
                        />
                      </marker>
                    </defs>
                    <path
                      d={flowGeometry.pathD}
                      fill="none"
                      stroke={printColorMode === 'bw' ? '#000000' : '#dc2626'}
                      strokeWidth="1.25"
                      strokeOpacity="0.9"
                      strokeDasharray={printColorMode === 'bw' ? '5 3' : undefined}
                      strokeLinecap="round"
                      strokeLinejoin="round"
                      markerEnd="url(#gd-seq-arrow)"
                    />
                    {flowGeometry.points.map((pt, idx) => (
                      <g key={`${pt.x}_${pt.y}_${idx}`}>
                        <circle
                          cx={pt.x}
                          cy={pt.y}
                          r={idx === 0 ? 2.8 : idx === flowGeometry.points.length - 1 ? 2.4 : 1.5}
                          fill={
                            printColorMode === 'bw'
                              ? '#000000'
                              : idx === 0
                              ? '#16a34a'
                              : '#dc2626'
                          }
                          stroke="#ffffff"
                          strokeWidth="0.6"
                        />
                        {(idx === 0 || idx === flowGeometry.points.length - 1) && (
                          <text
                            x={pt.x + (idx === 0 ? 5 : -5)}
                            y={pt.y + 1.8}
                            fontSize="7"
                            fontWeight="800"
                            textAnchor={idx === 0 ? 'start' : 'end'}
                            fill={
                              printColorMode === 'bw'
                                ? '#000000'
                                : idx === 0
                                ? '#15803d'
                                : '#b91c1c'
                            }
                          >
                            {idx === 0 ? 'START' : 'END'}
                          </text>
                        )}
                      </g>
                    ))}
                  </svg>
                )}

                <table
                  ref={planTableRef}
                  className="w-full text-xs text-center border-collapse whitespace-nowrap gd-seq-solid-table bg-white relative"
                >
                  <thead className="bg-slate-900 text-white font-bold">
                    <tr>
                      <th className="p-2 text-left w-20">Line No.</th>
                      <th className="p-2 text-center w-28">Bay Position</th>
                      <th className="p-2 text-left min-w-[270px]">
                        Physical Loader Action / Stacking Step
                      </th>
                      {generatedPlan.materials.map((m) => {
                        const matCode = generatedPlan.materialCodes?.[m] || resolvedMaterialCodes[m];
                        return (
                          <th key={`p_hdr_${m}`} className="p-2 text-center min-w-[64px] whitespace-normal leading-tight align-middle">
                            {matCode && (
                              <span className="block text-[9px] font-mono-num font-bold text-amber-300 mb-0.5">
                                {matCode}
                              </span>
                            )}
                            <span>{m}</span>
                          </th>
                        );
                      })}
                      <th className="p-2 text-center font-black bg-slate-950 text-white w-24">
                        Bay Total
                      </th>
                    </tr>
                  </thead>
                  <tbody ref={planTbodyRef} className="divide-y divide-slate-400 bg-white">
                    {generatedPlan.planLines.map((line) => {
                      const partyCount = line.partyBreakdown.length;
                      if (partyCount <= 1) {
                        const single = line.partyBreakdown[0];
                        return (
                          <tr key={line.lineIndex} className="hover:bg-slate-50">
                            <td className="p-2 text-left font-black text-slate-900 bg-slate-50">
                              <div>{line.lineNo}</div>
                              <span className="text-[9px] text-slate-500 font-normal block">
                                Target: {line.bayMaxCapacity}
                              </span>
                            </td>
                            <td className="p-2 text-center">
                              <span
                                className={`inline-block px-2 py-0.5 rounded border text-[10px] font-bold ${getPositionBadgeClass(
                                  line.position
                                )}`}
                              >
                                {line.position}
                              </span>
                            </td>
                            <td className="p-2 text-left whitespace-normal">
                              {single ? (
                                <div className="flex items-center gap-1.5">
                                  <span className="w-2 h-2 rounded-full bg-emerald-600 shrink-0" />
                                  <strong className="text-slate-900">
                                    {single.pos || 'PARTY'}
                                  </strong>
                                  <span className="text-slate-700 font-semibold">
                                    {single.partyName}
                                  </span>
                                </div>
                              ) : (
                                <span className="text-slate-400">Empty Bay</span>
                              )}
                            </td>
                            {generatedPlan.materials.map((m) => {
                              const qty = line.materials[m] || 0;
                              return (
                                <td
                                  key={`${line.lineIndex}_${m}`}
                                  data-seq-qty={qty}
                                  className={`pt-1.5 pb-4 px-2 align-top text-center font-bold ${
                                    qty > 0 ? 'text-slate-950 bg-amber-50/80' : 'text-slate-300'
                                  }`}
                                >
                                  <span className="relative z-20 inline-block leading-none">
                                    {qty > 0 ? qty : '-'}
                                  </span>
                                </td>
                              );
                            })}
                            <td className="p-2 text-center font-black text-slate-950 bg-slate-100 text-sm">
                              {line.totalBags}
                            </td>
                          </tr>
                        );
                      }

                      const breakdownLabel = line.partyBreakdown
                        .map((p, idx) => `P${idx + 1}: ${p.totalBags}`)
                        .join(' + ');

                      return line.partyBreakdown.map((sub, pIdx) => {
                        const isStep1 = pIdx === 0;
                        return (
                          <tr
                            key={`${line.lineIndex}_sub_${pIdx}`}
                            className={isStep1 ? 'bg-indigo-50/30' : 'bg-emerald-50/30'}
                          >
                            {pIdx === 0 && (
                              <>
                                <td
                                  rowSpan={partyCount}
                                  className="p-2 text-left font-black text-slate-900 bg-slate-100 align-middle"
                                >
                                  <div>{line.lineNo}</div>
                                  <span className="text-[9px] text-slate-500 font-normal block">
                                    Target: {line.bayMaxCapacity}
                                  </span>
                                  <span className="inline-block mt-1 px-1.5 py-0.5 rounded bg-amber-200 text-amber-950 border border-amber-300 text-[9px] font-extrabold">
                                    SHARED ({partyCount})
                                  </span>
                                </td>
                                <td
                                  rowSpan={partyCount}
                                  className="p-2 text-center align-middle bg-slate-50"
                                >
                                  <span
                                    className={`inline-block px-2 py-0.5 rounded border text-[10px] font-bold ${getPositionBadgeClass(
                                      line.position
                                    )}`}
                                  >
                                    {line.position}
                                  </span>
                                </td>
                              </>
                            )}
                            <td className="p-2 text-left whitespace-normal">
                              <div className="flex flex-wrap items-center gap-1.5">
                                <span
                                  className={`px-1.5 py-0.5 rounded text-[10px] font-extrabold text-white ${
                                    isStep1 ? 'bg-indigo-700' : 'bg-emerald-700'
                                  }`}
                                >
                                  {isStep1 ? '↓ STEP 1: CABIN' : '↑ STEP 2: GATE'}
                                </span>
                                <strong className="text-slate-900">{sub.pos || 'PARTY'}</strong>
                                <span className="text-slate-800 font-medium">
                                  ({sub.partyName})
                                </span>
                                <span
                                  className={`ml-auto px-1.5 py-0.5 rounded text-[10px] font-bold ${
                                    isStep1
                                      ? 'bg-indigo-100 text-indigo-900'
                                      : 'bg-emerald-100 text-emerald-900'
                                  }`}
                                >
                                  {sub.totalBags} Bags
                                </span>
                              </div>
                            </td>
                            {generatedPlan.materials.map((m) => {
                              const qty = sub.materials[m] || 0;
                              return (
                                <td
                                  key={`${line.lineIndex}_${pIdx}_${m}`}
                                  data-seq-qty={qty}
                                  className={`pt-1.5 pb-4 px-2 align-top text-center font-extrabold ${
                                    qty > 0
                                      ? isStep1
                                        ? 'text-indigo-950 bg-indigo-100/60'
                                        : 'text-emerald-950 bg-emerald-100/60'
                                      : 'text-slate-300'
                                  }`}
                                >
                                  <span className="relative z-20 inline-block leading-none">
                                    {qty > 0 ? qty : '-'}
                                  </span>
                                </td>
                              );
                            })}
                            {pIdx === 0 && (
                              <td
                                rowSpan={partyCount}
                                className="p-2 text-center align-middle bg-amber-100/80"
                              >
                                <div className="text-sm font-black text-slate-950">
                                  {line.totalBags}
                                </div>
                                <div className="text-[10px] font-bold text-slate-800 bg-white/80 rounded px-1 py-0.5 border border-amber-300 inline-block mt-0.5">
                                  [{breakdownLabel}]
                                </div>
                              </td>
                            )}
                          </tr>
                        );
                      });
                    })}
                  </tbody>
                  <tfoot className="bg-sky-100 text-slate-950 font-black">
                    <tr>
                      <td className="p-2 text-left">TOTAL</td>
                      <td className="p-2 text-center text-xs">All Bays</td>
                      <td className="p-2 text-left text-xs uppercase">
                        Grand Manifest Summary (Verified)
                      </td>
                      {generatedPlan.materials.map((m) => {
                        const sum = generatedPlan.planLines.reduce(
                          (acc, l) => acc + (l.materials[m] || 0),
                          0
                        );
                        return (
                          <td key={`g_ft_${m}`} className="p-2 text-center">
                            {sum}
                          </td>
                        );
                      })}
                      <td className="p-2 text-center bg-sky-200 text-sky-950 text-sm">
                        {generatedPlan.planLines.reduce((acc, l) => acc + l.totalBags, 0)}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>

            {/* Verification Signatures */}
            <div className="pt-5 border-t-2 border-slate-900 grid grid-cols-3 gap-6 text-center text-xs text-slate-700 items-end">
              <div>
                {branding?.showStampOnDemand &&
                  (branding.stampDataUrl || branding.signatureDataUrl) && (
                    <div className="flex items-center justify-center gap-1.5 mb-1.5">
                      {branding.stampDataUrl && (
                        <img
                          src={branding.stampDataUrl}
                          alt="Digital Stamp"
                          className="h-12 w-auto object-contain"
                        />
                      )}
                      {branding.signatureDataUrl && (
                        <img
                          src={branding.signatureDataUrl}
                          alt="Digital Signature"
                          className="h-9 max-w-[90px] object-contain"
                        />
                      )}
                    </div>
                  )}
                <div className="border-t border-slate-400 pt-1.5">
                  <p className="font-bold text-slate-900">Warehouse Supervisor</p>
                  <p className="text-[10px] text-slate-500">
                    Verified by {branding?.signatoryName?.trim() || generatedPlan.operator}
                  </p>
                </div>
              </div>
              <div className="border-t border-slate-400 pt-1.5">
                <p className="font-bold text-slate-900">Driver Acknowledgement</p>
                <p className="text-[10px] text-slate-500">Received bags intact</p>
              </div>
              <div className="border-t border-slate-400 pt-1.5">
                <p className="font-bold text-slate-900">Gate Out Security</p>
                <p className="text-[10px] text-slate-500">Vehicle Seal Verified</p>
              </div>
            </div>
          </div>
        </section>
      )}

      {/* Slip History Archive Modal */}
      {showHistoryModal && (
        <div
          className="no-print fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4"
          onClick={() => setShowHistoryModal(false)}
        >
          <div
            className="bg-white rounded-xl border border-slate-200 shadow-2xl max-w-2xl w-full max-h-[82vh] flex flex-col overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between">
              <div className="flex items-center gap-2 font-bold text-slate-900 text-sm">
                <History className="w-4 h-4 text-sky-700" />
                Saved Loading Sequence Slips ({savedSlips.length})
              </div>
              <button
                type="button"
                onClick={() => setShowHistoryModal(false)}
                className="p-1 text-slate-400 hover:text-slate-700 rounded"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 overflow-y-auto flex-1 space-y-2">
              {savedSlips.length === 0 ? (
                <div className="py-10 text-center text-xs text-slate-500">
                  Abhi tak koi Loading Sequence Slip save nahi hui hai.
                </div>
              ) : (
                savedSlips.map((item, idx) => (
                  <div
                    key={`${item.slipNo}_${idx}`}
                    className="p-3 rounded-lg border border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2 text-xs"
                  >
                    <div>
                      <div className="flex items-center gap-2">
                        <strong className="font-mono-num text-sky-800">{item.slipNo}</strong>
                        <span className="px-1.5 py-0.5 rounded bg-slate-200 font-mono-num text-[10px] font-semibold">
                          {item.date}
                        </span>
                        <span className="text-[10px] text-slate-500">{item.operator}</span>
                      </div>
                      <div className="text-slate-700 mt-0.5 font-mono-num">
                        Vehicle: <strong>{item.vehicleNo}</strong> · {item.capacity} Bags ({item.numLines}{' '}
                        Bays)
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => {
                          const restoredCaps =
                            item.planLines.length === item.numLines
                              ? item.planLines.map((l) => l.bayMaxCapacity)
                              : buildEqualBayCapacities(item.capacity, item.numLines);
                          prevCapLinesRef.current = { cap: item.capacity, lines: item.numLines };
                          setSlipNo(item.slipNo);
                          setDispatchDate(item.date);
                          setVehicleNo(item.vehicleNo === 'N/A' ? '' : item.vehicleNo);
                          setDriverLabel(item.driver === 'N/A' ? '' : item.driver);
                          setCapacityBagsInput(String(item.capacity));
                          setNumLinesInput(String(item.numLines));
                          setCustomBayCapacities(restoredCaps);
                          setBaseMaterials(item.materials);
                          setMaterialCodeMap(item.materialCodes || {});
                          setRows(item.sortedRows);
                          setGeneratedPlan(item);
                          setShowHistoryModal(false);
                          notify('success', 'Slip Loaded', `${item.slipNo} restored.`);
                        }}
                        className="px-2.5 py-1 bg-sky-700 hover:bg-sky-800 text-white rounded font-semibold text-[11px]"
                      >
                        Load Slip
                      </button>
                      <button
                        type="button"
                        onClick={() => persistSlips(savedSlips.filter((_, i) => i !== idx))}
                        className="p-1 text-red-600 hover:bg-red-50 rounded"
                        title="Delete Slip"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  </div>
                ))
              )}
            </div>
            {savedSlips.length > 0 && (
              <div className="px-4 py-2.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between text-xs">
                <span className="text-slate-500">Stored locally in browser archive.</span>
                <button
                  type="button"
                  onClick={() => persistSlips([])}
                  className="text-red-700 font-semibold hover:underline"
                >
                  Clear All Slips
                </button>
              </div>
            )}
          </div>
        </div>
      )}

      {/* WhatsApp / PNG Visual Share Modal */}
      {sharePreview && (
        <div
          className="no-print fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4"
          onClick={() => setSharePreview(null)}
        >
          <div
            className="bg-white rounded-xl border border-slate-200 shadow-2xl max-w-xl w-full p-5 space-y-3"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center justify-between pb-2 border-b border-slate-100">
              <div className="flex items-center gap-2 font-bold text-sm text-slate-900">
                <Share2 className="w-4 h-4 text-emerald-700" />
                Share Visual Loading Slip
              </div>
              <button
                type="button"
                onClick={() => setSharePreview(null)}
                className="p-1 text-slate-400 hover:text-slate-700 rounded"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="max-h-60 overflow-auto border border-slate-200 rounded bg-slate-50 p-1">
              <img src={sharePreview.dataUrl} alt="Slip Preview" className="w-full object-contain" />
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-2 text-xs">
              <button
                type="button"
                onClick={async () => {
                  const file = new File(
                    [sharePreview.blob],
                    `Loading_Slip_${generatedPlan?.slipNo || 'Dispatch'}.png`,
                    { type: 'image/png' }
                  );
                  if (navigator.share && navigator.canShare?.({ files: [file] })) {
                    try {
                      await navigator.share({
                        files: [file],
                        title: `Loading Slip - ${generatedPlan?.slipNo}`,
                        text: sharePreview.summaryText,
                      });
                      setSharePreview(null);
                      return;
                    } catch {
                      // fallback below
                    }
                  }
                  await copyTextToClipboard(sharePreview.summaryText, 'Loading Slip Summary');
                }}
                className="py-2 px-3 bg-emerald-600 hover:bg-emerald-700 text-white font-bold rounded-md flex items-center justify-center gap-1.5"
              >
                <Share2 className="w-3.5 h-3.5" />
                Share Slip
              </button>
              <button
                type="button"
                onClick={() => void copyTextToClipboard(sharePreview.summaryText, 'WhatsApp Summary')}
                className="py-2 px-3 bg-slate-100 hover:bg-slate-200 text-slate-800 font-semibold rounded-md flex items-center justify-center gap-1.5 border border-slate-300"
              >
                <Copy className="w-3.5 h-3.5" />
                Copy Text Summary
              </button>
              <button
                type="button"
                onClick={handleDownloadPng}
                className="py-2 px-3 bg-slate-100 hover:bg-slate-200 text-slate-800 font-semibold rounded-md flex items-center justify-center gap-1.5 border border-slate-300"
              >
                <Download className="w-3.5 h-3.5" />
                Download PNG
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
});
