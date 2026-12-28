import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Layers,
  Plus,
  RefreshCw,
  Sparkles,
  Truck,
  Upload,
  X,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  DemandMatrixData,
  DispatchChannel,
  ManualExcelParsedRow,
  ManualExcelProductCol,
  ManualExcelSheetParseResult,
  ManualExcelWorkbookParseResult,
} from '../types/demand';
import { lookupPartyMeta } from '../utils/demandEngine';
import {
  downloadManualExcelSampleTemplate,
  parseManualDemandExcelFile,
} from '../utils/excelIO';
import { getSpreadsheetFileAccept } from '../utils/watchFolderSync';

export type ManualExcelPlanTarget = 'create_demand' | 'append_demand' | 'add_pending';

export interface ManualExcelPlanSubmitPayload {
  target: ManualExcelPlanTarget;
  fileName: string;
  sheetName: string;
  vehicleNo: string;
  route: string;
  channel: DispatchChannel;
  posCode: string;
  productColumns: ManualExcelProductCol[];
  rows: ManualExcelParsedRow[];
}

interface ManualExcelUploadModalProps {
  activeMatrix: DemandMatrixData | null;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  defaultVehicleNo?: string;
  defaultRoute?: string;
  defaultChannel?: DispatchChannel;
  defaultPosCode?: string;
  onClose: () => void;
  onSubmitPlan: (payload: ManualExcelPlanSubmitPayload) => boolean;
}

interface UniqueDisplayProdCol {
  prodKey: string;
  materialCode: string;
  productDescription: string;
  mappedToCustomFeedFg500014: boolean;
  colLetters: string[];
}

export const ManualExcelUploadModal: React.FC<ManualExcelUploadModalProps> = ({
  activeMatrix,
  cleanedData,
  archive,
  defaultVehicleNo = '',
  defaultRoute = '',
  defaultChannel = 'STANDARD',
  defaultPosCode = '',
  onClose,
  onSubmitPlan,
}) => {
  const canAppend = Boolean(activeMatrix && !activeMatrix.isMultiDemand);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [workbookData, setWorkbookData] = useState<ManualExcelWorkbookParseResult | null>(null);
  const [selectedSheetName, setSelectedSheetName] = useState<string>('');
  const [parseError, setParseError] = useState<string>('');
  const [busyParse, setBusyParse] = useState(false);

  const [target, setTarget] = useState<ManualExcelPlanTarget>('create_demand');
  const [vehicleNo, setVehicleNo] = useState(() =>
    (defaultVehicleNo || activeMatrix?.vehicleNo || '').toUpperCase()
  );
  const [route, setRoute] = useState(defaultRoute || '');
  const [channel, setChannel] = useState<DispatchChannel>(defaultChannel || 'STANDARD');
  const [posCode, setPosCode] = useState((defaultPosCode || '').toUpperCase());
  const [formError, setFormError] = useState('');

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  const currentSheet: ManualExcelSheetParseResult | null = useMemo(() => {
    if (!workbookData || !selectedSheetName) return null;
    return workbookData.sheets[selectedSheetName] || null;
  }, [workbookData, selectedSheetName]);

  // Unique consolidated product columns for clean table display (sums 2 pre-Total FG500014 columns seamlessly)
  const displayProductCols = useMemo<UniqueDisplayProdCol[]>(() => {
    if (!currentSheet) return [];
    const map = new Map<string, UniqueDisplayProdCol>();
    for (const col of currentSheet.productColumns) {
      const code = (col.materialCode || 'FG500014').trim().toUpperCase();
      const desc = (col.productDescription || code).trim();
      const prodKey = `${code}||${desc.toUpperCase()}`;
      const existing = map.get(prodKey);
      if (!existing) {
        map.set(prodKey, {
          prodKey,
          materialCode: code,
          productDescription: desc,
          mappedToCustomFeedFg500014: col.mappedToCustomFeedFg500014 || code === 'FG500014',
          colLetters: [col.colLetter],
        });
      } else {
        if (!existing.colLetters.includes(col.colLetter)) {
          existing.colLetters.push(col.colLetter);
        }
        if (col.mappedToCustomFeedFg500014) {
          existing.mappedToCustomFeedFg500014 = true;
        }
      }
    }
    return Array.from(map.values());
  }, [currentSheet]);

  const summaryStats = useMemo(() => {
    if (!currentSheet) {
      return { includedCount: 0, totalQty: 0, fg500014Qty: 0, mismatchCount: 0 };
    }
    let includedCount = 0;
    let totalQty = 0;
    let fg500014Qty = 0;
    let mismatchCount = 0;

    for (const r of currentSheet.rows) {
      if (!r.included) continue;
      includedCount += 1;
      totalQty += r.rowTotal;
      Object.entries(r.quantities).forEach(([k, q]) => {
        if (k.startsWith('FG500014||')) fg500014Qty += Number(q) || 0;
      });
      if (r.fileTotalColVal !== null && Math.abs(r.rowTotal - r.fileTotalColVal) > 0.01) {
        mismatchCount += 1;
      }
    }
    return { includedCount, totalQty, fg500014Qty, mismatchCount };
  }, [currentSheet]);

  const handleLoadFile = async (file: File) => {
    setBusyParse(true);
    setParseError('');
    setFormError('');
    try {
      const parsed = await parseManualDemandExcelFile(file, cleanedData, archive);
      setWorkbookData(parsed);
      setSelectedSheetName(parsed.defaultSheetName);
      const firstSheet = parsed.sheets[parsed.defaultSheetName];
      if (firstSheet) {
        if (!vehicleNo.trim() && firstSheet.detectedVehicleNo) {
          setVehicleNo(firstSheet.detectedVehicleNo);
        }
        if (firstSheet.detectedRoute) {
          setRoute(firstSheet.detectedRoute);
        }
      }
    } catch (err) {
      setParseError(
        err instanceof Error ? err.message : 'Unable to parse uploaded Excel file.'
      );
    } finally {
      setBusyParse(false);
    }
  };

  const handleSheetSelect = (sheetName: string) => {
    setSelectedSheetName(sheetName);
    setFormError('');
    const next = workbookData?.sheets[sheetName];
    if (next) {
      if (next.detectedRoute) setRoute(next.detectedRoute);
      if (next.detectedVehicleNo && !vehicleNo.trim()) {
        setVehicleNo(next.detectedVehicleNo);
      }
    }
  };

  const updateCurrentSheet = (
    updater: (prev: ManualExcelSheetParseResult) => ManualExcelSheetParseResult
  ) => {
    if (!workbookData || !selectedSheetName) return;
    setWorkbookData((prev) => {
      if (!prev || !prev.sheets[selectedSheetName]) return prev;
      return {
        ...prev,
        sheets: {
          ...prev.sheets,
          [selectedSheetName]: updater(prev.sheets[selectedSheetName]),
        },
      };
    });
  };

  const handleUpdateProductColMeta = (
    colIdx: number,
    patch: { materialCode?: string; productDescription?: string }
  ) => {
    updateCurrentSheet((sheet) => {
      const targetCol = sheet.productColumns[colIdx];
      if (!targetCol) return sheet;
      const oldKey = `${targetCol.materialCode.toUpperCase()}||${targetCol.productDescription.toUpperCase()}`;
      const nextCode = (patch.materialCode ?? targetCol.materialCode).trim().toUpperCase();
      const nextDesc =
        patch.productDescription !== undefined
          ? patch.productDescription
          : targetCol.productDescription;
      const effectiveCode = nextCode || 'FG500014';
      const effectiveDesc = nextDesc.trim() || effectiveCode;
      const newKey = `${effectiveCode}||${effectiveDesc.toUpperCase()}`;

      const nextProductCols = sheet.productColumns.map((col, i) =>
        i === colIdx
          ? {
              ...col,
              materialCode: effectiveCode,
              productDescription: effectiveDesc,
              mappedToCustomFeedFg500014: effectiveCode === 'FG500014',
            }
          : col
      );

      // Re-key row quantities when key changed and oldKey is no longer held by any other column
      const otherColUsesOldKey = nextProductCols.some(
        (c, i) =>
          i !== colIdx &&
          `${c.materialCode.toUpperCase()}||${c.productDescription.toUpperCase()}` === oldKey
      );

      const nextRows =
        oldKey === newKey || otherColUsesOldKey
          ? sheet.rows
          : sheet.rows.map((r) => {
              if (!(oldKey in r.quantities)) return r;
              const qVal = r.quantities[oldKey] || 0;
              const copy = { ...r.quantities };
              delete copy[oldKey];
              if (qVal > 0) {
                copy[newKey] = (copy[newKey] || 0) + qVal;
              }
              return { ...r, quantities: copy };
            });

      return {
        ...sheet,
        productColumns: nextProductCols,
        rows: nextRows,
      };
    });
  };

  const handleRowFieldChange = (
    rowId: string,
    patch: Partial<Pick<ManualExcelParsedRow, 'included' | 'agNo' | 'drCode' | 'partyName' | 'route'>>
  ) => {
    updateCurrentSheet((sheet) => ({
      ...sheet,
      rows: sheet.rows.map((r) => (r.id === rowId ? { ...r, ...patch } : r)),
    }));
  };

  const handleRowQtyChange = (rowId: string, prodKey: string, nextVal: number) => {
    const cleanQty = Math.max(0, Math.round(Number(nextVal) || 0));
    updateCurrentSheet((sheet) => ({
      ...sheet,
      rows: sheet.rows.map((r) => {
        if (r.id !== rowId) return r;
        const nextQ = { ...r.quantities };
        if (cleanQty > 0) nextQ[prodKey] = cleanQty;
        else delete nextQ[prodKey];
        const nextTotal = Object.values(nextQ).reduce((s, v) => s + (Number(v) || 0), 0);
        return { ...r, quantities: nextQ, rowTotal: nextTotal };
      }),
    }));
  };

  const handleToggleAllRows = (checked: boolean) => {
    updateCurrentSheet((sheet) => ({
      ...sheet,
      rows: sheet.rows.map((r) => ({ ...r, included: checked })),
    }));
  };

  const handleEnrichFromPending = () => {
    updateCurrentSheet((sheet) => ({
      ...sheet,
      rows: sheet.rows.map((r) => {
        const match = lookupPartyMeta(r.drCode, r.agNo, cleanedData, archive);
        if (!match) return r;
        return {
          ...r,
          drCode: r.drCode || match.drCode,
          partyName: r.partyName || match.partyName,
          route: r.route || match.route,
          agNo: r.agNo || match.agNo,
          autoMatchedFromPending: true,
        };
      }),
    }));
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    setFormError('');
    if (!workbookData || !currentSheet) {
      setFormError('Pehle ek Manual Demand Excel file upload karein.');
      return;
    }

    const effectiveVeh =
      target === 'append_demand' && activeMatrix
        ? activeMatrix.vehicleNo
        : vehicleNo.trim().toUpperCase();

    if (target !== 'add_pending' && !effectiveVeh) {
      setFormError('Gaadi / Vehicle Number daalna zaroori hai (e.g. HR38X1446).');
      return;
    }

    if (summaryStats.includedCount === 0 || summaryStats.totalQty <= 0) {
      setFormError('Kam se kam ek row select karein jisme quantity > 0 ho.');
      return;
    }

    const ok = onSubmitPlan({
      target,
      fileName: workbookData.fileName,
      sheetName: currentSheet.sheetName,
      vehicleNo: effectiveVeh,
      route: route.trim(),
      channel,
      posCode: posCode.trim().toUpperCase(),
      productColumns: currentSheet.productColumns,
      rows: currentSheet.rows,
    });
    if (ok) onClose();
  };

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-[1px] flex items-center justify-center p-4"
      role="dialog"
      aria-modal="true"
    >
      <div className="w-full max-w-6xl bg-white border border-slate-200 rounded-lg shadow-xl overflow-hidden flex flex-col max-h-[94vh]">
        {/* Header */}
        <div className="px-5 py-4 border-b border-slate-200 flex items-start justify-between gap-4 bg-slate-50 shrink-0">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <FileSpreadsheet className="w-4 h-4 text-teal-700" />
              Manual Demand Excel Upload &amp; Planning (No DR/Party Safe + FG500014 Auto-Map)
            </h2>
            <p className="text-xs text-slate-600 mt-0.5">
              Email se aayi Route Demand Excel upload karein — chahe{' '}
              <strong>DR Code / Ship-to Party Name na ho</strong>, aur{' '}
              <strong>TOTAL column se pehle 2 code-less columns</strong> ki quantity automatically{' '}
              <strong className="font-mono-num text-teal-800">FG500014 (Custom Feed)</strong> mein
              map ho jayegi.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close modal"
            className="p-1 text-slate-400 hover:text-slate-700 rounded transition-colors"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="flex-1 overflow-y-auto p-5 space-y-4">
          <input
            ref={fileInputRef}
            type="file"
            accept={getSpreadsheetFileAccept()}
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              e.target.value = '';
              if (f) void handleLoadFile(f);
            }}
          />

          {/* File Upload Dropzone / Toolbar */}
          <div
            onDragOver={(e) => e.preventDefault()}
            onDrop={(e) => {
              e.preventDefault();
              const f = e.dataTransfer.files?.[0];
              if (f) void handleLoadFile(f);
            }}
            className="p-4 border-2 border-dashed border-slate-300 rounded-lg bg-slate-50/70 flex flex-wrap items-center justify-between gap-3"
          >
            <div className="space-y-0.5">
              <div className="text-xs font-semibold text-slate-900">
                {workbookData
                  ? `Loaded: ${workbookData.fileName} (${workbookData.sheetNames.length} sheet${
                      workbookData.sheetNames.length > 1 ? 's' : ''
                    })`
                  : 'Upload Route / Manual Demand Excel (.xlsx, .xls, .xlsm, .csv)'}
              </div>
              <div className="text-[11px] text-slate-500">
                Drag &amp; drop karein ya button se select karein — Matrix aur Row-Wise dono format
                supported hain.
              </div>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => void downloadManualExcelSampleTemplate()}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
              >
                <Download className="w-3.5 h-3.5 text-slate-600" />
                Sample Manual Excel
              </button>
              <button
                type="button"
                disabled={busyParse}
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-md disabled:opacity-50"
              >
                <Upload className="w-3.5 h-3.5" />
                {busyParse
                  ? 'Reading Excel...'
                  : workbookData
                  ? 'Change Excel File'
                  : 'Choose Excel File'}
              </button>
            </div>
          </div>

          {parseError && (
            <div className="p-3 bg-red-50 border border-red-200 rounded-md text-xs text-red-800 flex items-center gap-2">
              <AlertCircle className="w-4 h-4 shrink-0" />
              <span>{parseError}</span>
            </div>
          )}

          {workbookData && currentSheet && (
            <>
              {/* Multi-Sheet Switcher */}
              {workbookData.sheetNames.length > 1 && (
                <div className="flex flex-wrap items-center gap-1.5 p-2 bg-slate-100 rounded-md">
                  <span className="text-[11px] font-semibold text-slate-600 px-1.5 flex items-center gap-1">
                    <Layers className="w-3.5 h-3.5" />
                    Excel Sheets:
                  </span>
                  {workbookData.sheetNames.map((sName) => {
                    const active = sName === currentSheet.sheetName;
                    const sData = workbookData.sheets[sName];
                    return (
                      <button
                        key={sName}
                        type="button"
                        onClick={() => handleSheetSelect(sName)}
                        className={`px-2.5 py-1 text-xs font-medium rounded transition-colors ${
                          active
                            ? 'bg-slate-900 text-white'
                            : 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-50'
                        }`}
                      >
                        {sName} ({sData?.rows.length || 0})
                      </button>
                    );
                  })}
                </div>
              )}

              {/* Detection Summary & Warnings */}
              <div className="p-3 bg-teal-50/70 border border-teal-200 rounded-md space-y-1.5 text-xs">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-semibold text-teal-950">
                    Sheet: {currentSheet.sheetName} ({currentSheet.format === 'matrix' ? 'Matrix' : 'Row-Wise'})
                  </span>
                  <span className="text-slate-400">·</span>
                  <span
                    className={`font-medium ${
                      currentSheet.hasDrCodeCol ? 'text-emerald-800' : 'text-amber-800'
                    }`}
                  >
                    {currentSheet.hasDrCodeCol ? 'DR Code Detected' : 'No DR Code Col (Optional)'}
                  </span>
                  <span className="text-slate-400">·</span>
                  <span
                    className={`font-medium ${
                      currentSheet.hasPartyNameCol ? 'text-emerald-800' : 'text-amber-800'
                    }`}
                  >
                    {currentSheet.hasPartyNameCol
                      ? 'Party Name Detected'
                      : 'No Ship-to / Party Col (Optional)'}
                  </span>
                  {currentSheet.hasTotalCol && (
                    <>
                      <span className="text-slate-400">·</span>
                      <span className="font-mono-num text-slate-700">
                        TOTAL Col: {currentSheet.totalColLetter}
                      </span>
                    </>
                  )}
                  {currentSheet.customFeedColLetters.length > 0 && (
                    <>
                      <span className="text-slate-400">·</span>
                      <span className="font-mono-num font-bold text-teal-900 bg-teal-100 px-2 py-0.5 rounded">
                        Col {currentSheet.customFeedColLetters.join(' & ')} → FG500014
                      </span>
                    </>
                  )}
                </div>
                {currentSheet.warnings.length > 0 && (
                  <div className="text-[11px] text-teal-900/90 space-y-0.5">
                    {currentSheet.warnings.map((w, idx) => (
                      <div key={idx}>• {w}</div>
                    ))}
                  </div>
                )}
              </div>

              {/* Target Mode & Gaadi / Route Settings */}
              <div className="p-3.5 border border-slate-200 rounded-lg space-y-3 bg-white">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="text-xs font-semibold uppercase tracking-wide text-slate-600">
                    Planning Target Action
                  </span>
                  <div className="flex flex-wrap items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => setTarget('create_demand')}
                      className={`px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                        target === 'create_demand'
                          ? 'bg-blue-700 text-white border-blue-700'
                          : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                      }`}
                    >
                      1. Create New Truck Demand
                    </button>
                    {canAppend && activeMatrix && (
                      <button
                        type="button"
                        onClick={() => setTarget('append_demand')}
                        className={`px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                          target === 'append_demand'
                            ? 'bg-indigo-700 text-white border-indigo-700'
                            : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                        }`}
                      >
                        2. Add to Active Truck ({activeMatrix.vehicleNo})
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => setTarget('add_pending')}
                      className={`px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                        target === 'add_pending'
                          ? 'bg-emerald-700 text-white border-emerald-700'
                          : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                      }`}
                    >
                      3. Load to Pending Orders / Route Plan
                    </button>
                  </div>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-4 gap-3">
                  <div>
                    <label className="block text-[11px] font-medium text-slate-700 mb-1">
                      Gaadi / Vehicle No {target === 'add_pending' ? '(Optional)' : '*'}
                    </label>
                    <input
                      type="text"
                      disabled={target === 'append_demand' && canAppend}
                      value={
                        target === 'append_demand' && activeMatrix
                          ? activeMatrix.vehicleNo
                          : vehicleNo
                      }
                      onChange={(e) => setVehicleNo(e.target.value.toUpperCase())}
                      placeholder="e.g. HR38X1446"
                      className="w-full px-3 py-1.5 text-xs font-mono-num uppercase border border-slate-300 rounded-md disabled:bg-slate-100 focus:outline-none focus:ring-2 focus:ring-blue-600"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-700 mb-1">
                      Route (Default if blank)
                    </label>
                    <input
                      type="text"
                      value={route}
                      onChange={(e) => setRoute(e.target.value)}
                      placeholder="e.g. R-5"
                      className="w-full px-3 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-700 mb-1">
                      Plan Channel
                    </label>
                    <select
                      value={channel}
                      onChange={(e) => setChannel(e.target.value as DispatchChannel)}
                      className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-blue-600"
                    >
                      <option value="STANDARD">Standard</option>
                      <option value="POS">POS + DR Code</option>
                      <option value="OPEN_MARKET">Open Market + DR</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-700 mb-1">
                      POS Code (Optional)
                    </label>
                    <input
                      type="text"
                      value={posCode}
                      onChange={(e) => setPosCode(e.target.value.toUpperCase())}
                      placeholder="e.g. POS1717"
                      className="w-full px-3 py-1.5 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                    />
                  </div>
                </div>
              </div>

              {/* Product Column Mapping Strip */}
              <div className="border border-slate-200 rounded-lg overflow-hidden">
                <div className="px-3.5 py-2 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2">
                  <div className="text-xs font-semibold text-slate-900 flex items-center gap-1.5">
                    <Sparkles className="w-3.5 h-3.5 text-teal-700" />
                    Detected Product Columns ({currentSheet.productColumns.length}) — Custom
                    Feed Auto-Mapped to FG500014
                  </div>
                </div>
                <div className="p-3 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2.5 bg-white">
                  {currentSheet.productColumns.map((col, idx) => (
                    <div
                      key={`${col.colIndex}_${idx}`}
                      className={`p-2 rounded border text-xs space-y-1.5 ${
                        col.mappedToCustomFeedFg500014
                          ? 'bg-teal-50/70 border-teal-300'
                          : 'bg-slate-50/70 border-slate-200'
                      }`}
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="font-mono-num font-semibold text-slate-700">
                          Col {col.colLetter}{' '}
                          <span className="text-slate-400 font-normal">
                            ({col.rawHeader})
                          </span>
                        </span>
                        <span className="font-mono-num font-semibold text-slate-900">
                          Qty {col.totalQty}
                        </span>
                      </div>
                      <div className="grid grid-cols-2 gap-1.5">
                        <input
                          type="text"
                          value={col.materialCode}
                          onChange={(e) =>
                            handleUpdateProductColMeta(idx, { materialCode: e.target.value })
                          }
                          placeholder="Material Code"
                          className="px-2 py-1 text-[11px] font-mono-num uppercase bg-white border border-slate-300 rounded focus:outline-none focus:ring-1 focus:ring-teal-600"
                        />
                        <input
                          type="text"
                          value={col.productDescription}
                          onChange={(e) =>
                            handleUpdateProductColMeta(idx, { productDescription: e.target.value })
                          }
                          placeholder="Description"
                          className="px-2 py-1 text-[11px] bg-white border border-slate-300 rounded focus:outline-none focus:ring-1 focus:ring-teal-600"
                        />
                      </div>
                      {col.mappedToCustomFeedFg500014 && (
                        <div className="text-[10px] font-semibold text-teal-800">
                          Pre-Total No-Code Column → FG500014 Custom Feed
                        </div>
                      )}
                    </div>
                  ))}
                </div>
              </div>

              {/* Editable Preview Table */}
              <div className="border border-slate-200 rounded-lg overflow-hidden">
                <div className="px-3.5 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                  <div className="text-xs font-semibold text-slate-900">
                    Parsed Demand Lines: {summaryStats.includedCount}/{currentSheet.rows.length}{' '}
                    selected · Total Qty:{' '}
                    <span className="font-mono-num text-blue-700">{summaryStats.totalQty}</span>
                    {summaryStats.fg500014Qty > 0 && (
                      <>
                        {' '}
                        · FG500014 Custom Feed:{' '}
                        <span className="font-mono-num text-teal-800">
                          {summaryStats.fg500014Qty}
                        </span>
                      </>
                    )}
                    {summaryStats.mismatchCount > 0 && (
                      <span className="ml-2 text-amber-700">
                        ({summaryStats.mismatchCount} row total mismatch vs File Total)
                      </span>
                    )}
                  </div>
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={handleEnrichFromPending}
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded"
                    >
                      <RefreshCw className="w-3 h-3" />
                      Match AG from Pending
                    </button>
                    <button
                      type="button"
                      onClick={() => handleToggleAllRows(true)}
                      className="px-2.5 py-1 text-[11px] font-medium text-blue-700 bg-blue-50 border border-blue-200 rounded hover:bg-blue-100"
                    >
                      Select All
                    </button>
                    <button
                      type="button"
                      onClick={() => handleToggleAllRows(false)}
                      className="px-2.5 py-1 text-[11px] font-medium text-slate-600 bg-white border border-slate-300 rounded hover:bg-slate-50"
                    >
                      Unselect All
                    </button>
                  </div>
                </div>

                <div className="max-h-72 overflow-auto">
                  <table className="w-full text-xs border-collapse">
                    <thead className="sticky top-0 bg-slate-900 text-white z-10">
                      <tr>
                        <th className="px-2 py-2 text-center border-r border-slate-700 w-9">
                          Use
                        </th>
                        <th className="px-2 py-2 text-center border-r border-slate-700 w-10">
                          SR
                        </th>
                        <th className="px-2 py-2 text-left border-r border-slate-700 min-w-[78px]">
                          AG No
                        </th>
                        <th className="px-2 py-2 text-left border-r border-slate-700 min-w-[96px]">
                          DR Code (Opt)
                        </th>
                        <th className="px-2 py-2 text-left border-r border-slate-700 min-w-[140px]">
                          Party Name (Opt)
                        </th>
                        <th className="px-2 py-2 text-left border-r border-slate-700 min-w-[70px]">
                          Route
                        </th>
                        {displayProductCols.map((col) => (
                          <th
                            key={col.prodKey}
                            className={`px-2 py-1.5 text-right border-r border-slate-700 min-w-[92px] ${
                              col.mappedToCustomFeedFg500014 ? 'bg-teal-900' : ''
                            }`}
                          >
                            <div className="font-mono-num text-[10px] text-slate-300">
                              {col.materialCode}
                            </div>
                            <div className="truncate max-w-[110px]" title={col.productDescription}>
                              {col.productDescription}
                            </div>
                          </th>
                        ))}
                        <th className="px-2 py-2 text-right border-r border-slate-700 w-16">
                          Total
                        </th>
                        {currentSheet.hasTotalCol && (
                          <th className="px-2 py-2 text-right w-16">File Tot</th>
                        )}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {currentSheet.rows.map((row) => {
                        const mismatch =
                          row.fileTotalColVal !== null &&
                          Math.abs(row.rowTotal - row.fileTotalColVal) > 0.01;
                        return (
                          <tr
                            key={row.id}
                            className={row.included ? 'bg-white' : 'bg-slate-100 opacity-60'}
                          >
                            <td className="px-2 py-1.5 text-center border-r border-slate-200">
                              <input
                                type="checkbox"
                                checked={row.included}
                                onChange={(e) =>
                                  handleRowFieldChange(row.id, { included: e.target.checked })
                                }
                              />
                            </td>
                            <td className="px-2 py-1.5 text-center font-mono-num border-r border-slate-200">
                              {row.sr}
                            </td>
                            <td className="px-1.5 py-1 border-r border-slate-200">
                              <input
                                type="text"
                                value={row.agNo}
                                onChange={(e) =>
                                  handleRowFieldChange(row.id, { agNo: e.target.value })
                                }
                                placeholder="AG"
                                className="w-full px-1.5 py-1 text-xs font-mono-num border border-slate-200 rounded"
                              />
                            </td>
                            <td className="px-1.5 py-1 border-r border-slate-200">
                              <input
                                type="text"
                                value={row.drCode}
                                onChange={(e) =>
                                  handleRowFieldChange(row.id, {
                                    drCode: e.target.value.toUpperCase(),
                                  })
                                }
                                placeholder="Optional"
                                className="w-full px-1.5 py-1 text-xs font-mono-num uppercase border border-slate-200 rounded"
                              />
                            </td>
                            <td className="px-1.5 py-1 border-r border-slate-200">
                              <input
                                type="text"
                                value={row.partyName}
                                onChange={(e) =>
                                  handleRowFieldChange(row.id, { partyName: e.target.value })
                                }
                                placeholder={row.agNo ? `Agency ${row.agNo}` : 'Optional'}
                                className="w-full px-1.5 py-1 text-xs border border-slate-200 rounded"
                              />
                            </td>
                            <td className="px-1.5 py-1 border-r border-slate-200">
                              <input
                                type="text"
                                value={row.route}
                                onChange={(e) =>
                                  handleRowFieldChange(row.id, { route: e.target.value })
                                }
                                placeholder={route || 'R-5'}
                                className="w-full px-1.5 py-1 text-xs font-mono-num border border-slate-200 rounded"
                              />
                            </td>
                            {displayProductCols.map((col) => {
                              const val = Number(row.quantities[col.prodKey]) || 0;
                              return (
                                <td
                                  key={col.prodKey}
                                  className={`px-1 py-1 border-r border-slate-200 ${
                                    col.mappedToCustomFeedFg500014 ? 'bg-teal-50/50' : ''
                                  }`}
                                >
                                  <input
                                    type="number"
                                    min={0}
                                    step={1}
                                    value={val || ''}
                                    placeholder="0"
                                    onChange={(e) =>
                                      handleRowQtyChange(
                                        row.id,
                                        col.prodKey,
                                        Number(e.target.value) || 0
                                      )
                                    }
                                    className="w-full px-1.5 py-1 text-xs text-right font-mono-num border border-slate-200 rounded bg-white"
                                  />
                                </td>
                              );
                            })}
                            <td className="px-2 py-1.5 text-right font-mono-num font-bold border-r border-slate-200">
                              {row.rowTotal}
                            </td>
                            {currentSheet.hasTotalCol && (
                              <td
                                className={`px-2 py-1.5 text-right font-mono-num ${
                                  mismatch
                                    ? 'bg-amber-100 text-amber-900 font-semibold'
                                    : 'text-slate-600'
                                }`}
                              >
                                {row.fileTotalColVal ?? '—'}
                              </td>
                            )}
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            </>
          )}

          {formError && (
            <div className="px-3 py-2 text-xs font-medium text-red-800 bg-red-50 border border-red-200 rounded-md">
              {formError}
            </div>
          )}

          {/* Footer */}
          <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-slate-200">
            <div className="text-[11px] text-slate-500">
              {workbookData && currentSheet
                ? `Planned lines appear in Demand View, SAP Punch, Product Tally, Archive & Excel Export (incl. FG500014).`
                : 'Sample format download karke bhi exact layout check kar sakte hain.'}
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onClose}
                className="px-4 py-2 text-xs font-medium text-slate-700 border border-slate-300 rounded-md hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                type="submit"
                disabled={!workbookData || !currentSheet || summaryStats.includedCount === 0}
                className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-md disabled:opacity-45"
              >
                {target === 'add_pending' ? (
                  <Plus className="w-3.5 h-3.5" />
                ) : target === 'append_demand' ? (
                  <Truck className="w-3.5 h-3.5" />
                ) : (
                  <CheckCircle2 className="w-3.5 h-3.5" />
                )}
                {target === 'add_pending'
                  ? `Load ${summaryStats.includedCount} Rows into Pending Orders`
                  : target === 'append_demand' && activeMatrix
                  ? `Add ${summaryStats.totalQty} Qty to ${activeMatrix.vehicleNo}`
                  : `Plan Truck Demand (${summaryStats.includedCount} rows · ${summaryStats.totalQty} Qty)`}
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
};
