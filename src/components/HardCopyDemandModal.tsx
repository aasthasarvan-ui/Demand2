import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowLeft,
  Camera,
  CheckCircle2,
  ClipboardPaste,
  Eye,
  FileSpreadsheet,
  FileText,
  Loader2,
  RotateCcw,
  Sparkles,
  Truck,
  Upload,
  X,
  Zap,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  MultiTruckBatchLine,
  PartyRouteMasterEntry,
  PreDemandLineOverride,
  ShortNameAliases,
  VehicleDirectoryEntry,
} from '../types/demand';
import {
  matchMultiTruckScanAgainstPending,
  matchScannedSlipAgainstPending,
  ScannedHardCopySlipResult,
} from '../utils/hardCopyDemandMatcher';

interface HardCopyDemandModalProps {
  open: boolean;
  onClose: () => void;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  vehicleDirectory: VehicleDirectoryEntry[];
  shortNameAliases?: ShortNameAliases;
  partyRouteMaster?: PartyRouteMasterEntry[];
  defaultBagWeightKg?: number;
  onApplyDraft: (draft: {
    tokensText: string;
    vehicleNo?: string;
    routeFilter?: string;
    preDemandOverrides?: Record<string, PreDemandLineOverride>;
    autoCreate?: boolean;
  }) => void;
  onBatchMultiTruckGenerate?: (
    lines: MultiTruckBatchLine[]
  ) => { createdCount: number; failedTokens: string[] };
  onSendToBulkBatchPad?: (batchText: string) => void;
}

interface UploadedScanPayload {
  name: string;
  mimeType: string;
  base64: string;
  previewUrl: string;
  isPdf: boolean;
}

interface PerTruckLocalEdits {
  vehOverride?: string;
  routeOverride?: string;
  qtyEdits?: Record<number, number>;
  includeEdits?: Record<number, boolean>;
  partiesOverride?: string;
}

export const HardCopyDemandModal: React.FC<HardCopyDemandModalProps> = ({
  open,
  onClose,
  cleanedData,
  archive,
  vehicleDirectory,
  shortNameAliases,
  partyRouteMaster,
  defaultBagWeightKg = 50,
  onApplyDraft,
  onBatchMultiTruckGenerate,
  onSendToBulkBatchPad,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const cameraFileInputRef = useRef<HTMLInputElement | null>(null);
  const videoRef = useRef<HTMLVideoElement | null>(null);
  const streamRef = useRef<MediaStream | null>(null);

  const [uploadedFiles, setUploadedFiles] = useState<UploadedScanPayload[]>([]);
  const [cameraActive, setCameraActive] = useState<boolean>(false);
  const [scanning, setScanning] = useState<boolean>(false);
  const [scanProgressText, setScanProgressText] = useState<string>('');
  const [scanError, setScanError] = useState<string>('');
  const [scannedTrucks, setScannedTrucks] = useState<ScannedHardCopySlipResult[]>([]);
  const [docWarnings, setDocWarnings] = useState<string[]>([]);
  const [activeTruckIdx, setActiveTruckIdx] = useState<number | null>(null);
  const [excludeUnlistedSkus, setExcludeUnlistedSkus] = useState<boolean>(true);
  const [extraHint, setExtraHint] = useState<string>('');

  // Per-truck edits & inclusion for multi-truck and single-truck reviews
  const [truckIncludedMap, setTruckIncludedMap] = useState<Record<number, boolean>>({});
  const [truckEditsMap, setTruckEditsMap] = useState<Record<number, PerTruckLocalEdits>>({});
  const [batchFeedback, setBatchFeedback] = useState<string>('');

  const isStandaloneOffline =
    typeof window !== 'undefined' &&
    Boolean((window as unknown as { __GD_STANDALONE_OFFLINE__?: boolean }).__GD_STANDALONE_OFFLINE__);

  const stopCamera = () => {
    if (streamRef.current) {
      streamRef.current.getTracks().forEach((t) => t.stop());
      streamRef.current = null;
    }
    setCameraActive(false);
  };

  useEffect(() => {
    if (!open) {
      stopCamera();
    }
  }, [open]);

  const readFileAsDataUrl = (file: Blob): Promise<string> =>
    new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result || ''));
      reader.onerror = () => reject(new Error('Failed to read file.'));
      reader.readAsDataURL(file);
    });

  const scanPayloads = async (payloads: UploadedScanPayload[]) => {
    if (isStandaloneOffline) {
      setScanError(
        'Offline single-file HTML mein Photo/PDF AI Scanner available nahi hai — kripya live server URL (http://localhost:3000 ya hosted web app) use karein.'
      );
      return;
    }
    if (payloads.length === 0) return;

    setScanning(true);
    setScanError('');
    setBatchFeedback('');

    const allTrucks: ScannedHardCopySlipResult[] = [];
    const allWarnings: string[] = [];

    try {
      for (let i = 0; i < payloads.length; i += 1) {
        const p = payloads[i];
        setScanProgressText(
          payloads.length > 1
            ? `File ${i + 1} of ${payloads.length} read ho rahi hai (${p.name})...`
            : p.isPdf
            ? `PDF sheet scan ho rahi hai (${p.name}) — sabhi trucks nikale ja rahe hain...`
            : 'Slip / Register Sheet read ho rahi hai (Gaadi, DR, SKU & Qty)...'
        );

        const resp = await fetch('/api/scan-hardcopy-demand', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            fileBase64: p.base64,
            mimeType: p.mimeType,
            extraContext: extraHint.trim() || undefined,
          }),
        });

        const json = (await resp.json().catch(() => ({}))) as {
          ok?: boolean;
          data?: {
            mode?: 'SINGLE_TRUCK' | 'MULTI_TRUCK_SHEET';
            trucks?: ScannedHardCopySlipResult[];
            warnings?: string[];
            vehicleNo?: string;
            route?: string;
            slipDate?: string;
            remarks?: string;
            items?: ScannedHardCopySlipResult['items'];
          };
          error?: string;
        };

        if (!resp.ok || !json.ok || !json.data) {
          throw new Error(json.error || `Scan failed for ${p.name} (${resp.status})`);
        }

        const extractedTrucks = Array.isArray(json.data.trucks)
          ? json.data.trucks
          : json.data.items
          ? [
              {
                vehicleNo: json.data.vehicleNo || '',
                route: json.data.route || '',
                slipDate: json.data.slipDate || '',
                remarks: json.data.remarks || '',
                items: json.data.items || [],
                warnings: json.data.warnings || [],
              },
            ]
          : [];

        allTrucks.push(...extractedTrucks);
        if (Array.isArray(json.data.warnings)) {
          allWarnings.push(...json.data.warnings);
        }
      }

      if (allTrucks.length === 0) {
        setScanError('Uploaded file(s) me koi readable dispatch truck/slip row nahi mili.');
      }

      setScannedTrucks(allTrucks);
      setDocWarnings(Array.from(new Set(allWarnings.filter(Boolean))));
      setActiveTruckIdx(allTrucks.length === 1 ? 0 : null);
      setTruckIncludedMap({});
      setTruckEditsMap({});
    } catch (err) {
      setScanError(err instanceof Error ? err.message : 'Unable to scan slip/sheet.');
    } finally {
      setScanning(false);
      setScanProgressText('');
    }
  };

  const loadFilesAndScan = async (files: File[] | Blob[]) => {
    stopCamera();
    setScanError('');
    setBatchFeedback('');
    try {
      const payloads: UploadedScanPayload[] = [];
      for (let i = 0; i < files.length; i += 1) {
        const f = files[i];
        const dataUrl = await readFileAsDataUrl(f);
        const fileName = (f as File).name || `slip_${i + 1}`;
        const rawType = (f.type || '').toLowerCase();
        const isPdf = rawType === 'application/pdf' || fileName.toLowerCase().endsWith('.pdf');
        const mimeType = isPdf ? 'application/pdf' : rawType || 'image/jpeg';
        const commaIdx = dataUrl.indexOf(',');
        const b64 = commaIdx >= 0 ? dataUrl.slice(commaIdx + 1) : dataUrl;
        payloads.push({
          name: fileName,
          mimeType,
          base64: b64,
          previewUrl: isPdf ? '' : dataUrl,
          isPdf,
        });
      }
      setUploadedFiles(payloads);
      setScannedTrucks([]);
      setDocWarnings([]);
      await scanPayloads(payloads);
    } catch (err) {
      setScanError(err instanceof Error ? err.message : 'Unable to load uploaded file(s).');
    }
  };

  useEffect(() => {
    if (!open) return;
    const handlePaste = (ev: ClipboardEvent) => {
      const items = ev.clipboardData?.items;
      if (!items) return;
      const blobs: Blob[] = [];
      for (let i = 0; i < items.length; i += 1) {
        const it = items[i];
        if (it.type.startsWith('image/') || it.type === 'application/pdf') {
          const blob = it.getAsFile();
          if (blob) blobs.push(blob);
        }
      }
      if (blobs.length > 0) {
        ev.preventDefault();
        void loadFilesAndScan(blobs);
      }
    };
    window.addEventListener('paste', handlePaste);
    return () => window.removeEventListener('paste', handlePaste);
  }, [open, extraHint]);

  const startLiveCamera = async () => {
    setScanError('');
    if (!navigator.mediaDevices?.getUserMedia) {
      cameraFileInputRef.current?.click();
      return;
    }
    try {
      const stream = await navigator.mediaDevices.getUserMedia({
        video: { facingMode: { ideal: 'environment' } },
        audio: false,
      });
      streamRef.current = stream;
      setCameraActive(true);
      requestAnimationFrame(() => {
        if (videoRef.current) {
          videoRef.current.srcObject = stream;
          void videoRef.current.play();
        }
      });
    } catch {
      cameraFileInputRef.current?.click();
    }
  };

  const captureCameraFrame = async () => {
    const video = videoRef.current;
    if (!video) return;
    const canvas = document.createElement('canvas');
    canvas.width = video.videoWidth || 1280;
    canvas.height = video.videoHeight || 960;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    ctx.drawImage(video, 0, 0, canvas.width, canvas.height);
    const dataUrl = canvas.toDataURL('image/jpeg', 0.9);
    const b64 = dataUrl.split(',')[1] || '';
    stopCamera();
    const payload: UploadedScanPayload = {
      name: `camera_${Date.now()}.jpg`,
      mimeType: 'image/jpeg',
      base64: b64,
      previewUrl: dataUrl,
      isPdf: false,
    };
    setUploadedFiles([payload]);
    setScannedTrucks([]);
    await scanPayloads([payload]);
  };

  // Apply local per-truck edits cleanly before running cumulative matcher
  const effectiveTrucks = useMemo<ScannedHardCopySlipResult[]>(() => {
    return scannedTrucks.map((t, idx) => {
      const ed = truckEditsMap[idx];
      if (!ed) return t;
      return {
        ...t,
        vehicleNo: ed.vehOverride !== undefined ? ed.vehOverride : t.vehicleNo,
        route: ed.routeOverride !== undefined ? ed.routeOverride : t.route,
        items: t.items.map((it, iIdx) => ({
          ...it,
          qty: ed.qtyEdits?.[iIdx] !== undefined ? ed.qtyEdits[iIdx] : it.qty,
          crossedOut:
            ed.includeEdits?.[iIdx] !== undefined ? !ed.includeEdits[iIdx] : it.crossedOut,
        })),
      };
    });
  }, [scannedTrucks, truckEditsMap]);

  const multiMatch = useMemo(() => {
    if (effectiveTrucks.length === 0) return null;
    return matchMultiTruckScanAgainstPending({
      scans: effectiveTrucks,
      cleanedData,
      archive,
      vehicleDirectory,
      shortNameAliases,
      partyRouteMaster,
      defaultBagWeightKg,
      excludeUnlistedSkusOfMatchedParties: excludeUnlistedSkus,
    });
  }, [
    effectiveTrucks,
    cleanedData,
    archive,
    vehicleDirectory,
    shortNameAliases,
    partyRouteMaster,
    defaultBagWeightKg,
    excludeUnlistedSkus,
  ]);

  const singleIdx = activeTruckIdx !== null ? activeTruckIdx : 0;
  const singleRow = multiMatch?.rows[singleIdx] || null;
  const singleDraft = singleRow?.draft || null;
  const singleEdits = truckEditsMap[singleIdx] || {};

  // Build single-truck draft independently if user clicked into an individual row inside a multi-sheet
  const inspectDraft = useMemo(() => {
    if (scannedTrucks.length === 0) return null;
    if (singleDraft) return singleDraft;
    const t = effectiveTrucks[singleIdx];
    if (!t) return null;
    return matchScannedSlipAgainstPending({
      scan: t,
      cleanedData,
      archive,
      vehicleDirectory,
      shortNameAliases,
      partyRouteMaster,
      defaultBagWeightKg,
      excludeUnlistedSkusOfMatchedParties: excludeUnlistedSkus,
    });
  }, [
    scannedTrucks.length,
    singleDraft,
    effectiveTrucks,
    singleIdx,
    cleanedData,
    archive,
    vehicleDirectory,
    shortNameAliases,
    partyRouteMaster,
    defaultBagWeightKg,
    excludeUnlistedSkus,
  ]);

  if (!open) return null;

  const isMultiTruckMode = scannedTrucks.length > 1 && activeTruckIdx === null;

  const canApplySingle = Boolean(inspectDraft && inspectDraft.tokensText);
  const finalSingleVeh = (
    singleEdits.vehOverride !== undefined
      ? singleEdits.vehOverride
      : inspectDraft?.resolvedVehicleNo || ''
  )
    .trim()
    .toUpperCase();
  const canAutoCreateSingle = Boolean(
    canApplySingle && finalSingleVeh && inspectDraft && inspectDraft.totalActiveBags > 0
  );

  // Selected rows in multi-truck mode (respecting partiesOverride & vehOverride)
  const selectedMultiBatchLines: MultiTruckBatchLine[] = [];
  const selectedBulkLinesText: string[] = [];
  let selectedMultiBags = 0;
  let selectedMultiMt = 0;

  if (multiMatch) {
    multiMatch.rows.forEach((r) => {
      const checked = truckIncludedMap[r.truckIndex] ?? r.ready;
      if (!checked) return;
      const ed = truckEditsMap[r.truckIndex];
      const finalVeh = (ed?.vehOverride ?? r.draft.resolvedVehicleNo ?? r.scan.vehicleNo ?? '')
        .trim()
        .toUpperCase();
      const isHold = !finalVeh || finalVeh === 'HOLD' || finalVeh.startsWith('HOLD');
      const displayVeh = isHold ? 'HOLD' : finalVeh;
      const manualParties = ed?.partiesOverride?.trim();
      const finalPartiesText = manualParties || r.draft.tokensText;
      const finalInlineText = manualParties || r.draft.inlineBatchPartiesText || r.draft.tokensText;
      const routeVal = (ed?.routeOverride ?? r.draft.resolvedRouteFilter ?? '').trim().toUpperCase();

      if (!finalPartiesText) return;

      selectedMultiBags += r.draft.totalActiveBags;
      selectedMultiMt += r.draft.totalActiveMt;
      selectedBulkLinesText.push(
        `${displayVeh} : ${finalInlineText}${routeVal ? ` | ${routeVal}` : ''}`
      );
      selectedMultiBatchLines.push({
        lineNo: r.truckIndex + 1,
        rawLine: `${displayVeh} : ${finalInlineText}`,
        vehicleNo: displayVeh,
        isHoldPlaceholder: isHold,
        partiesText: finalPartiesText,
        routeFilter: routeVal,
        freightMode: '',
        freightRate: 0,
        // If user hand-edited the party shorthand string, let engine parse fresh inline overrides instead of stale scan overrides
        preDemandOverrides: manualParties ? undefined : r.draft.overridesByLineId,
      });
    });
  }

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/55 flex items-center justify-center p-3 sm:p-4 no-print">
      <div className="bg-white border border-slate-200 rounded-lg shadow-2xl max-w-6xl w-full max-h-[92vh] flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-3 bg-gradient-to-r from-indigo-50 via-white to-emerald-50 shrink-0">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-lg bg-indigo-700 text-white flex items-center justify-center shrink-0">
              <Camera className="w-4 h-4" />
            </div>
            <div>
              <h2 className="text-sm font-bold text-slate-900 flex items-center gap-2">
                <span>Hard-Copy Slip, Multi-Truck Sheet &amp; PDF Scanner</span>
                {scannedTrucks.length > 1 && (
                  <span className="px-2 py-0.5 rounded bg-emerald-100 text-emerald-900 text-[11px] font-bold">
                    {scannedTrucks.length} Trucks Detected
                  </span>
                )}
              </h2>
              <p className="text-[11px] text-slate-600">
                1–10 register photos ya poori dispatch PDF (15–50 gaadiyon ki sheet) ek sath upload/paste karein — sabhi trucks &amp; SKUs ek bar me banenge!
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={() => {
              stopCamera();
              onClose();
            }}
            className="p-1 text-slate-400 hover:text-slate-700 rounded"
            aria-label="Close slip scanner"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="p-4 sm:p-5 overflow-y-auto flex-1 grid grid-cols-1 lg:grid-cols-12 gap-4 text-xs">
          {/* Left: Multi-Image / PDF Capture / Upload / Preview */}
          <div className="lg:col-span-4 space-y-3">
            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept="image/*,application/pdf,.pdf"
              className="hidden"
              onChange={(e) => {
                const list = e.target.files ? Array.from(e.target.files) : [];
                e.target.value = '';
                if (list.length > 0) void loadFilesAndScan(list);
              }}
            />
            <input
              ref={cameraFileInputRef}
              type="file"
              accept="image/*"
              capture="environment"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                e.target.value = '';
                if (f) void loadFilesAndScan([f]);
              }}
            />

            <div className="flex flex-wrap gap-2">
              <button
                type="button"
                disabled={scanning}
                onClick={() => fileInputRef.current?.click()}
                className="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 disabled:opacity-50 rounded-md"
              >
                <Upload className="w-3.5 h-3.5" />
                Upload Photos / PDF
              </button>
              <button
                type="button"
                disabled={scanning}
                onClick={() => void startLiveCamera()}
                className="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 disabled:opacity-50 rounded-md"
              >
                <Camera className="w-3.5 h-3.5" />
                Camera Snap
              </button>
              {uploadedFiles.length > 0 && (
                <button
                  type="button"
                  disabled={scanning}
                  onClick={() => void scanPayloads(uploadedFiles)}
                  className="inline-flex items-center gap-1 px-2.5 py-2 text-xs font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-md"
                  title="Re-scan uploaded files"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  Re-Scan
                </button>
              )}
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                Optional Note / Route Hint (agar handwriting unclear ho)
              </label>
              <input
                type="text"
                value={extraHint}
                onChange={(e) => setExtraHint(e.target.value)}
                placeholder="e.g. Route Ludhiana, DP = Dairy Power 50kg"
                className="w-full px-2.5 py-1.5 border border-slate-300 rounded-md text-xs focus:outline-none focus:ring-2 focus:ring-indigo-600"
              />
            </div>

            {cameraActive ? (
              <div className="border-2 border-indigo-400 rounded-lg overflow-hidden bg-black relative">
                <video ref={videoRef} playsInline muted className="w-full max-h-72 object-contain" />
                <div className="p-2 bg-slate-900 flex items-center justify-center gap-2">
                  <button
                    type="button"
                    onClick={() => void captureCameraFrame()}
                    className="px-4 py-1.5 text-xs font-bold text-white bg-emerald-600 hover:bg-emerald-700 rounded-md"
                  >
                    📸 Capture &amp; Scan
                  </button>
                  <button
                    type="button"
                    onClick={stopCamera}
                    className="px-3 py-1.5 text-xs font-medium text-slate-200 bg-slate-700 hover:bg-slate-600 rounded-md"
                  >
                    Cancel
                  </button>
                </div>
              </div>
            ) : uploadedFiles.length > 0 ? (
              <div className="border border-slate-200 rounded-lg overflow-hidden bg-slate-50 relative p-2 space-y-2">
                {uploadedFiles.length > 1 && (
                  <div className="text-[11px] font-semibold text-indigo-900 bg-indigo-50 border border-indigo-200 rounded px-2 py-1">
                    {uploadedFiles.length} Files Uploaded ({scannedTrucks.length} Trucks Extracted)
                  </div>
                )}
                <div className="grid grid-cols-1 gap-2 max-h-72 overflow-y-auto">
                  {uploadedFiles.map((f, idx) =>
                    f.isPdf ? (
                      <div
                        key={idx}
                        className="flex items-center gap-2.5 p-2.5 rounded border border-slate-200 bg-white"
                      >
                        <FileText className="w-6 h-6 text-rose-600 shrink-0" />
                        <div className="min-w-0">
                          <div className="font-semibold text-slate-800 truncate">{f.name}</div>
                          <div className="text-[10px] text-slate-500">PDF Document</div>
                        </div>
                      </div>
                    ) : (
                      <div key={idx} className="bg-white border border-slate-200 rounded overflow-hidden">
                        <img
                          src={f.previewUrl}
                          alt={f.name}
                          className="w-full max-h-56 object-contain mx-auto"
                        />
                        <div className="px-2 py-1 text-[10px] text-slate-500 truncate border-t border-slate-100">
                          {f.name}
                        </div>
                      </div>
                    )
                  )}
                </div>
                {scanning && (
                  <div className="absolute inset-0 bg-slate-900/65 flex flex-col items-center justify-center text-white gap-2 px-4 text-center">
                    <Loader2 className="w-7 h-7 animate-spin text-emerald-300" />
                    <span className="text-xs font-semibold">
                      {scanProgressText || 'Scan ho raha hai...'}
                    </span>
                  </div>
                )}
              </div>
            ) : (
              <div
                onClick={() => fileInputRef.current?.click()}
                className="cursor-pointer border-2 border-dashed border-slate-300 hover:border-indigo-400 rounded-lg p-7 text-center bg-slate-50/70 transition-colors"
              >
                <ClipboardPaste className="w-8 h-8 text-indigo-600 mx-auto mb-2" />
                <div className="font-semibold text-slate-800">
                  Register Sheet Photos (Multiple) ya PDF Upload karein
                </div>
                <p className="text-[11px] text-slate-500 mt-1">
                  Ek register page par 10–25 gaadiyan likhi hon ya multi-page PDF ho — ek hi scan me sabhi gaadiyan alag-alag row me extract ho jayengi!
                </p>
              </div>
            )}

            {scanError && (
              <div className="p-3 rounded-md bg-red-50 border border-red-200 text-red-900 text-[11px] flex items-start gap-2">
                <AlertTriangle className="w-4 h-4 text-red-700 shrink-0 mt-0.5" />
                <span>{scanError}</span>
              </div>
            )}

            {batchFeedback && (
              <div className="p-3 rounded-md bg-emerald-50 border border-emerald-200 text-emerald-950 text-[11px] font-medium">
                {batchFeedback}
              </div>
            )}

            {docWarnings.length > 0 && (
              <div className="p-2.5 rounded-md bg-amber-50 border border-amber-200 text-amber-950 text-[11px] space-y-0.5">
                <div className="font-bold">Reading Notes:</div>
                {docWarnings.map((w, i) => (
                  <div key={i}>• {w}</div>
                ))}
              </div>
            )}
          </div>

          {/* Right: Multi-Truck Sheet Table OR Single-Truck SKU Breakdown */}
          <div className="lg:col-span-8 space-y-3">
            {scannedTrucks.length === 0 ? (
              <div className="h-full min-h-[280px] border border-slate-200 rounded-lg bg-slate-50/60 flex flex-col items-center justify-center p-6 text-center text-slate-500">
                <Sparkles className="w-7 h-7 text-indigo-500 mb-2" />
                <div className="font-semibold text-slate-800">
                  Left side se 1 Slip, Register Page Photos, ya Dispatch PDF scan karein
                </div>
                <p className="text-[11px] max-w-md mt-1">
                  • 1 truck ki slip hogi to line-by-line SKU check &amp; 1-Click Create khulega.
                  <br />• 2–50 trucks ki register sheet / PDF hogi to sabhi trucks ki cumulative preview table khulegi (bina double-count hue) aur aap ek click me sab bana sakte hain!
                </p>
              </div>
            ) : isMultiTruckMode && multiMatch ? (
              /* MULTI-TRUCK REGISTER SHEET VIEW */
              <>
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 bg-slate-50 border border-slate-200 rounded-lg p-3">
                  <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
                    <div className="text-[10px] text-slate-500 uppercase">Extracted Trucks</div>
                    <div className="font-mono-num font-bold text-slate-900 text-sm">
                      {multiMatch.rows.length} Gaadiyan
                    </div>
                  </div>
                  <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
                    <div className="text-[10px] text-slate-500 uppercase">Selected / Ready</div>
                    <div className="font-mono-num font-bold text-emerald-800 text-sm">
                      {selectedMultiBatchLines.length} Ready
                    </div>
                  </div>
                  <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
                    <div className="text-[10px] text-slate-500 uppercase">Total Bags</div>
                    <div className="font-mono-num font-bold text-indigo-900 text-sm">
                      {selectedMultiBags.toLocaleString()} Bags
                    </div>
                  </div>
                  <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
                    <div className="text-[10px] text-slate-500 uppercase">Total MT</div>
                    <div className="font-mono-num font-bold text-slate-900 text-sm">
                      {selectedMultiMt.toFixed(2)} MT
                    </div>
                  </div>
                </div>

                <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
                  <label className="inline-flex items-center gap-1.5 font-semibold text-slate-800 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={excludeUnlistedSkus}
                      onChange={(e) => setExcludeUnlistedSkus(e.target.checked)}
                      className="rounded border-slate-300 text-indigo-700"
                    />
                    <span>
                      Jo SKU sheet par nahi likhe hain (matched party ke baaki SKUs), unhe auto-uncheck rakhein
                    </span>
                  </label>
                  <span className="text-slate-500">
                    Tip: Kisi bhi truck par <strong>SKUs</strong> click karke andar ke SKUs check/edit karein
                  </span>
                </div>

                <div className="border border-slate-200 rounded-md overflow-x-auto max-h-[380px] overflow-y-auto">
                  <table className="w-full border-collapse text-xs">
                    <thead className="sticky top-0 z-10">
                      <tr className="bg-slate-900 text-white">
                        <th className="py-2 px-2 text-center w-9">Use</th>
                        <th className="py-2 px-2 text-center w-8">#</th>
                        <th className="py-2 px-2 text-left">Gaadi No (Editable)</th>
                        <th className="py-2 px-2 text-left">Matched DR / SKU Shorthand (Editable)</th>
                        <th className="py-2 px-2 text-right">Load</th>
                        <th className="py-2 px-2 text-left">Status</th>
                        <th className="py-2 px-2 text-center">Inspect</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {multiMatch.rows.map((r) => {
                        const ed = truckEditsMap[r.truckIndex];
                        const isChecked = truckIncludedMap[r.truckIndex] ?? r.ready;
                        const vehVal =
                          ed?.vehOverride !== undefined
                            ? ed.vehOverride
                            : r.draft.resolvedVehicleNo || r.scan.vehicleNo || '';
                        const partyVal =
                          ed?.partiesOverride !== undefined
                            ? ed.partiesOverride
                            : r.draft.inlineBatchPartiesText ||
                              r.scan.items.map((x) => x.partyToken || x.partyName).join(' ');

                        return (
                          <tr
                            key={r.truckIndex}
                            className={
                              !r.ready && !ed?.partiesOverride
                                ? 'bg-amber-50/45'
                                : !isChecked
                                ? 'bg-slate-100/75 text-slate-500'
                                : 'hover:bg-slate-50'
                            }
                          >
                            <td className="py-1.5 px-2 text-center">
                              <input
                                type="checkbox"
                                checked={isChecked}
                                onChange={(e) =>
                                  setTruckIncludedMap((prev) => ({
                                    ...prev,
                                    [r.truckIndex]: e.target.checked,
                                  }))
                                }
                                className="rounded border-slate-300 text-emerald-700"
                              />
                            </td>
                            <td className="py-1.5 px-2 text-center font-mono-num text-slate-500">
                              {r.truckIndex + 1}
                            </td>
                            <td className="py-1.5 px-2">
                              <input
                                type="text"
                                value={vehVal}
                                placeholder="HOLD"
                                onChange={(e) =>
                                  setTruckEditsMap((prev) => ({
                                    ...prev,
                                    [r.truckIndex]: {
                                      ...(prev[r.truckIndex] || {}),
                                      vehOverride: e.target.value.toUpperCase(),
                                    },
                                  }))
                                }
                                className="w-28 px-1.5 py-1 border border-slate-300 rounded font-mono-num font-bold text-slate-900 bg-white text-[11px]"
                              />
                            </td>
                            <td className="py-1.5 px-2">
                              <input
                                type="text"
                                value={partyVal}
                                onChange={(e) =>
                                  setTruckEditsMap((prev) => ({
                                    ...prev,
                                    [r.truckIndex]: {
                                      ...(prev[r.truckIndex] || {}),
                                      partiesOverride: e.target.value.toUpperCase(),
                                    },
                                  }))
                                }
                                className="w-full min-w-[200px] px-1.5 py-1 border border-slate-300 rounded font-mono-num text-slate-900 bg-white text-[11px]"
                              />
                            </td>
                            <td className="py-1.5 px-2 text-right font-mono-num whitespace-nowrap">
                              <span className="font-bold text-emerald-800">
                                {r.draft.totalActiveBags} B
                              </span>
                              <span className="block text-[10px] text-slate-500">
                                {r.draft.totalActiveMt.toFixed(2)} MT
                              </span>
                            </td>
                            <td className="py-1.5 px-2 text-[11px]">
                              {r.ready ? (
                                r.unmatchedCount > 0 ? (
                                  <span className="text-amber-800 font-medium">
                                    Partial ({r.unmatchedCount} unmatched)
                                  </span>
                                ) : (
                                  <span className="inline-flex items-center gap-1 text-emerald-800 font-medium">
                                    <CheckCircle2 className="w-3 h-3 shrink-0" />
                                    Ready
                                  </span>
                                )
                              ) : (
                                <span className="text-red-700 font-medium">No pending match</span>
                              )}
                            </td>
                            <td className="py-1.5 px-2 text-center">
                              <button
                                type="button"
                                onClick={() => setActiveTruckIdx(r.truckIndex)}
                                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-indigo-800 bg-indigo-50 hover:bg-indigo-100 border border-indigo-200 rounded"
                              >
                                <Eye className="w-3 h-3" />
                                SKUs
                              </button>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </>
            ) : (
              /* SINGLE-TRUCK DETAILED REVIEW */
              inspectDraft && (
                <>
                  {scannedTrucks.length > 1 && (
                    <div className="flex items-center justify-between bg-indigo-50 border border-indigo-200 rounded-md px-3 py-1.5">
                      <button
                        type="button"
                        onClick={() => setActiveTruckIdx(null)}
                        className="inline-flex items-center gap-1.5 text-xs font-bold text-indigo-900 hover:underline"
                      >
                        <ArrowLeft className="w-3.5 h-3.5" />
                        Back to All {scannedTrucks.length} Trucks Sheet
                      </button>
                      <span className="text-[11px] font-semibold text-indigo-800">
                        Truck #{singleIdx + 1} of {scannedTrucks.length}
                      </span>
                    </div>
                  )}

                  <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5 bg-slate-50 border border-slate-200 rounded-lg p-3">
                    <div>
                      <label className="block text-[10px] font-bold uppercase text-slate-500 mb-0.5">
                        Gaadi / Vehicle No
                      </label>
                      <input
                        type="text"
                        value={
                          singleEdits.vehOverride !== undefined
                            ? singleEdits.vehOverride
                            : inspectDraft.resolvedVehicleNo
                        }
                        onChange={(e) =>
                          setTruckEditsMap((prev) => ({
                            ...prev,
                            [singleIdx]: {
                              ...(prev[singleIdx] || {}),
                              vehOverride: e.target.value.toUpperCase(),
                            },
                          }))
                        }
                        placeholder="e.g. PB04AA1234"
                        className="w-full px-2 py-1 border border-slate-300 rounded font-mono-num font-bold text-slate-900 bg-white"
                      />
                    </div>
                    <div>
                      <label className="block text-[10px] font-bold uppercase text-slate-500 mb-0.5">
                        Route Filter
                      </label>
                      <input
                        type="text"
                        value={
                          singleEdits.routeOverride !== undefined
                            ? singleEdits.routeOverride
                            : inspectDraft.resolvedRouteFilter
                        }
                        onChange={(e) =>
                          setTruckEditsMap((prev) => ({
                            ...prev,
                            [singleIdx]: {
                              ...(prev[singleIdx] || {}),
                              routeOverride: e.target.value.toUpperCase(),
                            },
                          }))
                        }
                        placeholder="ALL / Auto"
                        className="w-full px-2 py-1 border border-slate-300 rounded font-mono-num font-semibold text-slate-900 bg-white"
                      />
                    </div>
                    <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5 flex flex-col justify-center">
                      <div className="text-[10px] text-slate-500 uppercase">Matched Total Load</div>
                      <div className="font-mono-num font-bold text-emerald-800 text-sm">
                        {inspectDraft.totalActiveBags.toLocaleString()} Bags ·{' '}
                        {inspectDraft.totalActiveMt.toFixed(2)} MT
                      </div>
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
                    <label className="inline-flex items-center gap-1.5 font-semibold text-slate-800 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={excludeUnlistedSkus}
                        onChange={(e) => setExcludeUnlistedSkus(e.target.checked)}
                        className="rounded border-slate-300 text-indigo-700"
                      />
                      <span>
                        Jo SKU slip par nahi likhe hain (matched party ke baaki pending SKUs), unhe automatically uncheck karein
                        {inspectDraft.excludedUnlistedCount > 0
                          ? ` (${inspectDraft.excludedUnlistedCount} auto-unchecked)`
                          : ''}
                      </span>
                    </label>
                  </div>

                  <div className="border border-slate-200 rounded-md overflow-x-auto max-h-[340px] overflow-y-auto">
                    <table className="w-full border-collapse text-xs">
                      <thead className="sticky top-0 z-10">
                        <tr className="bg-slate-900 text-white">
                          <th className="py-2 px-2 text-center">Use</th>
                          <th className="py-2 px-2 text-left">Slip Party / DR</th>
                          <th className="py-2 px-2 text-left">Matched Pending SKU</th>
                          <th className="py-2 px-2 text-right">SAP Pend.</th>
                          <th className="py-2 px-2 text-right">Slip Qty</th>
                          <th className="py-2 px-2 text-left">Match Status</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {inspectDraft.matchedLines.length === 0 ? (
                          <tr>
                            <td colSpan={6} className="py-6 text-center text-slate-500">
                              Slip par koi dealer/SKU line extract nahi hui.
                            </td>
                          </tr>
                        ) : (
                          inspectDraft.matchedLines.map((ml) => {
                            const idx = ml.slipIndex;
                            const isChecked =
                              singleEdits.includeEdits?.[idx] !== undefined
                                ? singleEdits.includeEdits[idx]
                                : ml.included;
                            const qtyVal =
                              singleEdits.qtyEdits?.[idx] !== undefined
                                ? singleEdits.qtyEdits[idx]
                                : ml.applyQty;
                            return (
                              <tr
                                key={ml.id}
                                className={
                                  !ml.matched
                                    ? 'bg-red-50/45'
                                    : !isChecked
                                    ? 'bg-slate-100/80 text-slate-500'
                                    : qtyVal !== ml.sapOpenPendingQty
                                    ? 'bg-amber-50/45'
                                    : 'hover:bg-slate-50'
                                }
                              >
                                <td className="py-1.5 px-2 text-center">
                                  <input
                                    type="checkbox"
                                    disabled={!ml.matched}
                                    checked={ml.matched && isChecked}
                                    onChange={(e) =>
                                      setTruckEditsMap((prev) => ({
                                        ...prev,
                                        [singleIdx]: {
                                          ...(prev[singleIdx] || {}),
                                          includeEdits: {
                                            ...(prev[singleIdx]?.includeEdits || {}),
                                            [idx]: e.target.checked,
                                          },
                                        },
                                      }))
                                    }
                                    className="rounded border-slate-300 text-emerald-700"
                                  />
                                </td>
                                <td className="py-1.5 px-2">
                                  <div className="font-mono-num font-bold text-slate-900">
                                    {ml.slipPartyToken || '—'}
                                    {ml.drCode && ml.drCode !== ml.slipPartyToken ? (
                                      <span className="ml-1 text-emerald-800">→ {ml.drCode}</span>
                                    ) : null}
                                  </div>
                                  <div className="text-[11px] text-slate-600 truncate max-w-[160px]">
                                    {ml.partyName || ml.slipPartyName || '—'}
                                  </div>
                                </td>
                                <td className="py-1.5 px-2">
                                  {ml.matched ? (
                                    <>
                                      <div className="font-medium text-slate-900">
                                        {ml.productDescription}
                                      </div>
                                      <div className="text-[10px] font-mono-num text-slate-500">
                                        {ml.materialCode}
                                        {ml.slipSkuHint ? ` (slip: ${ml.slipSkuHint})` : ''}
                                      </div>
                                    </>
                                  ) : (
                                    <div className="text-[11px] text-red-800 font-medium">
                                      Slip SKU: {ml.slipSkuHint || '—'}
                                    </div>
                                  )}
                                </td>
                                <td className="py-1.5 px-2 text-right font-mono-num text-slate-600">
                                  {ml.matched ? ml.sapOpenPendingQty : '—'}
                                </td>
                                <td className="py-1.5 px-2 text-right">
                                  <input
                                    type="number"
                                    min={0}
                                    disabled={!ml.matched}
                                    value={qtyVal}
                                    onChange={(e) => {
                                      const nextQ = Math.max(0, Math.round(Number(e.target.value) || 0));
                                      setTruckEditsMap((prev) => ({
                                        ...prev,
                                        [singleIdx]: {
                                          ...(prev[singleIdx] || {}),
                                          qtyEdits: {
                                            ...(prev[singleIdx]?.qtyEdits || {}),
                                            [idx]: nextQ,
                                          },
                                          ...(nextQ > 0
                                            ? {
                                                includeEdits: {
                                                  ...(prev[singleIdx]?.includeEdits || {}),
                                                  [idx]: true,
                                                },
                                              }
                                            : {}),
                                        },
                                      }));
                                    }}
                                    className="w-16 px-1.5 py-0.5 text-right border border-slate-300 rounded font-mono-num font-bold text-slate-900 bg-white"
                                  />
                                </td>
                                <td className="py-1.5 px-2 text-[11px]">
                                  {ml.matched ? (
                                    <span
                                      className={`inline-flex items-center gap-1 font-medium ${
                                        !isChecked
                                          ? 'text-slate-600'
                                          : qtyVal !== ml.sapOpenPendingQty
                                          ? 'text-amber-900'
                                          : 'text-emerald-800'
                                      }`}
                                    >
                                      <CheckCircle2 className="w-3 h-3 shrink-0" />
                                      {ml.matchReason}
                                    </span>
                                  ) : (
                                    <span className="text-red-700 font-medium">{ml.matchReason}</span>
                                  )}
                                </td>
                              </tr>
                            );
                          })
                        )}
                      </tbody>
                    </table>
                  </div>
                </>
              )
            )}
          </div>
        </div>

        {/* Footer */}
        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2">
          <div className="text-[11px] text-slate-500">
            {isMultiTruckMode
              ? 'Tip: Seedhe 1-Click se sabhi trucks banayein, ya Bulk 40-50 Truck Pad me bhejkar bhaada/grid check karein.'
              : 'Tip: "Fill in Quick Input" karke aap side ke SKU table me final check bhi kar sakte hain, ya seedhe 1-Click Create dabayein.'}
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => {
                stopCamera();
                onClose();
              }}
              className="px-3.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
            >
              Cancel
            </button>

            {isMultiTruckMode ? (
              <>
                {onSendToBulkBatchPad && (
                  <button
                    type="button"
                    disabled={selectedBulkLinesText.length === 0}
                    onClick={() => {
                      onSendToBulkBatchPad(selectedBulkLinesText.join('\n'));
                      stopCamera();
                      onClose();
                    }}
                    className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 disabled:opacity-45 rounded-md"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5" />
                    Send All to Bulk 40–50 Truck Pad ({selectedBulkLinesText.length})
                  </button>
                )}
                {onBatchMultiTruckGenerate && (
                  <button
                    type="button"
                    disabled={selectedMultiBatchLines.length === 0}
                    onClick={() => {
                      const res = onBatchMultiTruckGenerate(selectedMultiBatchLines);
                      if (res.createdCount > 0 && res.failedTokens.length === 0) {
                        stopCamera();
                        onClose();
                      } else {
                        setBatchFeedback(
                          `Created ${res.createdCount} truck demands. ${
                            res.failedTokens.length > 0
                              ? `Unmatched/Failed: ${res.failedTokens.slice(0, 6).join(', ')}`
                              : ''
                          }`
                        );
                      }
                    }}
                    className="inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 disabled:opacity-45 rounded-md"
                  >
                    <Zap className="w-3.5 h-3.5" />
                    Create All Matched Demands ({selectedMultiBatchLines.length} Trucks)
                  </button>
                )}
              </>
            ) : (
              <>
                <button
                  type="button"
                  disabled={!canApplySingle}
                  onClick={() => {
                    if (!inspectDraft) return;
                    onApplyDraft({
                      tokensText: inspectDraft.tokensText,
                      vehicleNo: finalSingleVeh || undefined,
                      routeFilter:
                        (singleEdits.routeOverride !== undefined
                          ? singleEdits.routeOverride.trim()
                          : inspectDraft.resolvedRouteFilter) || undefined,
                      preDemandOverrides: inspectDraft.overridesByLineId,
                      autoCreate: false,
                    });
                    stopCamera();
                    onClose();
                  }}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 disabled:opacity-45 rounded-md"
                >
                  <Truck className="w-3.5 h-3.5" />
                  Fill in Quick Input (Review SKUs)
                </button>
                <button
                  type="button"
                  disabled={!canAutoCreateSingle}
                  onClick={() => {
                    if (!inspectDraft) return;
                    onApplyDraft({
                      tokensText: inspectDraft.tokensText,
                      vehicleNo: finalSingleVeh,
                      routeFilter:
                        (singleEdits.routeOverride !== undefined
                          ? singleEdits.routeOverride.trim()
                          : inspectDraft.resolvedRouteFilter) || undefined,
                      preDemandOverrides: inspectDraft.overridesByLineId,
                      autoCreate: true,
                    });
                    stopCamera();
                    onClose();
                  }}
                  className="inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 disabled:opacity-45 rounded-md"
                >
                  <Zap className="w-3.5 h-3.5" />
                  1-Click Create Demand ({inspectDraft?.totalActiveBags || 0} Bags)
                </button>
              </>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
