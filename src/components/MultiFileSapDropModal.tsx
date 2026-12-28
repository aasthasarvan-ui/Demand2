import React, { useEffect, useRef, useState } from 'react';
import {
  CheckCircle2,
  FileSpreadsheet,
  Layers,
  Loader2,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import {
  classifyWatchedSpreadsheet,
  getSpreadsheetFileAccept,
  WatchDetectedFileType,
  WatchFolderConfig,
} from '../utils/watchFolderSync';

export interface ClassifiedDropFile {
  id: string;
  file: File;
  detectedType: WatchDetectedFileType;
  selectedType: 'fg_stock' | 'pending_orders' | 'billing_obd';
}

interface MultiFileSapDropModalProps {
  open: boolean;
  onClose: () => void;
  watchConfig: WatchFolderConfig;
  onSyncFiles: (
    items: Array<{ file: File; type: 'fg_stock' | 'pending_orders' | 'billing_obd' }>
  ) => Promise<void>;
}

const TYPE_OPTIONS: Array<{
  value: 'fg_stock' | 'pending_orders' | 'billing_obd';
  label: string;
  orderHint: string;
}> = [
  { value: 'fg_stock', label: '1. FG Stock (MB52 / MMBE)', orderHint: 'Syncs 1st' },
  { value: 'pending_orders', label: '2. Pending Orders (VA05 / Cleaned)', orderHint: 'Syncs 2nd' },
  { value: 'billing_obd', label: '3. VL06O / Billing / OBD Report', orderHint: 'Syncs 3rd' },
];

export const MultiFileSapDropModal: React.FC<MultiFileSapDropModalProps> = ({
  open,
  onClose,
  watchConfig,
  onSyncFiles,
}) => {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [items, setItems] = useState<ClassifiedDropFile[]>([]);
  const [isDragging, setIsDragging] = useState(false);
  const [classifying, setClassifying] = useState(false);
  const [syncing, setSyncing] = useState(false);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !syncing) onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, syncing, onClose]);

  if (!open) return null;

  const addFiles = async (fileList: FileList | File[]) => {
    const valid = Array.from(fileList).filter((f) => /\.(xlsx|xls|xlsm|csv)$/i.test(f.name));
    if (valid.length === 0) return;
    setClassifying(true);
    try {
      const classified: ClassifiedDropFile[] = [];
      for (const file of valid) {
        const detectedType = await classifyWatchedSpreadsheet(file, watchConfig);
        const lower = file.name.toLowerCase();
        let selectedType: 'fg_stock' | 'pending_orders' | 'billing_obd' = 'pending_orders';
        if (detectedType === 'fg_stock') selectedType = 'fg_stock';
        else if (detectedType === 'billing_obd') selectedType = 'billing_obd';
        else if (detectedType === 'pending_orders') selectedType = 'pending_orders';
        else if (lower.includes('fg') || lower.includes('mb52') || lower.includes('stock')) {
          selectedType = 'fg_stock';
        } else if (lower.includes('vl06') || lower.includes('obd') || lower.includes('bill')) {
          selectedType = 'billing_obd';
        }
        classified.push({
          id: `${file.name}_${file.size}_${file.lastModified}_${Math.random().toString(36).slice(2, 6)}`,
          file,
          detectedType,
          selectedType,
        });
      }
      setItems((prev) => {
        const seen = new Set(prev.map((x) => `${x.file.name}::${x.file.size}`));
        const merged = [...prev];
        for (const c of classified) {
          const sig = `${c.file.name}::${c.file.size}`;
          if (!seen.has(sig)) {
            seen.add(sig);
            merged.push(c);
          }
        }
        return merged;
      });
    } finally {
      setClassifying(false);
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      void addFiles(e.dataTransfer.files);
    }
  };

  const handleRunSync = async () => {
    if (items.length === 0 || syncing) return;
    setSyncing(true);
    try {
      const rank = { fg_stock: 1, pending_orders: 2, billing_obd: 3 };
      const ordered = [...items]
        .sort((a, b) => rank[a.selectedType] - rank[b.selectedType])
        .map((it) => ({ file: it.file, type: it.selectedType }));
      await onSyncFiles(ordered);
      setItems([]);
      onClose();
    } finally {
      setSyncing(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-2xl max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between gap-3 bg-slate-50">
          <div className="min-w-0">
            <h2 className="text-base font-bold text-slate-900 flex items-center gap-2">
              <Layers className="w-4 h-4 text-blue-700 shrink-0" />
              <span>Multi-File SAP Auto-Drop (FG + Pending + VL06O)</span>
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Mobile aur Desktop dono par kaam karta hai — teeno files ek saath select ya drop karein.
            </p>
          </div>
          <button
            type="button"
            disabled={syncing}
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:text-slate-700 rounded-md hover:bg-slate-200/70 shrink-0"
            aria-label="Close"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 overflow-y-auto space-y-4">
          <input
            ref={inputRef}
            type="file"
            multiple
            accept={getSpreadsheetFileAccept()}
            onChange={(e) => {
              if (e.target.files && e.target.files.length > 0) {
                void addFiles(e.target.files);
              }
              e.target.value = '';
            }}
            className="hidden"
          />

          <div
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleDrop}
            onClick={() => inputRef.current?.click()}
            className={`border-2 border-dashed rounded-lg p-6 text-center cursor-pointer transition-colors ${
              isDragging
                ? 'border-blue-600 bg-blue-50'
                : 'border-slate-300 bg-slate-50/70 hover:border-blue-500 hover:bg-blue-50/40'
            }`}
          >
            <Upload className="w-8 h-8 text-blue-700 mx-auto mb-2" />
            <div className="text-sm font-semibold text-slate-900">
              {classifying
                ? 'Files scan aur auto-detect ho rahi hain...'
                : 'Tap karein ya yahan SAP Excel files drag & drop karein'}
            </div>
            <div className="text-xs text-slate-500 mt-1">
              Pending Orders + FG Stock (MB52) + VL06O Billing — app khud type pehchan legi
            </div>
          </div>

          {items.length > 0 && (
            <div className="space-y-2">
              <div className="flex items-center justify-between text-xs font-semibold text-slate-700">
                <span>Selected Files ({items.length}) — Order: FG → Pending → VL06O</span>
                <button
                  type="button"
                  onClick={() => setItems([])}
                  className="text-red-700 hover:underline"
                >
                  Clear All
                </button>
              </div>
              <div className="divide-y divide-slate-200 border border-slate-200 rounded-lg overflow-hidden">
                {items.map((it) => (
                  <div
                    key={it.id}
                    className="p-2.5 bg-white flex flex-wrap items-center justify-between gap-2 text-xs"
                  >
                    <div className="flex items-center gap-2 min-w-0 flex-1">
                      <FileSpreadsheet className="w-4 h-4 text-emerald-700 shrink-0" />
                      <div className="min-w-0">
                        <div className="font-semibold text-slate-900 truncate">{it.file.name}</div>
                        <div className="text-[11px] text-slate-500 font-mono-num">
                          {(it.file.size / 1024).toFixed(1)} KB · Auto:{' '}
                          {it.detectedType === 'fg_stock'
                            ? 'FG Stock'
                            : it.detectedType === 'pending_orders'
                            ? 'Pending Orders'
                            : it.detectedType === 'billing_obd'
                            ? 'VL06O Billing'
                            : 'Needs Confirm'}
                        </div>
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <select
                        value={it.selectedType}
                        onChange={(e) => {
                          const nextVal = e.target.value as
                            | 'fg_stock'
                            | 'pending_orders'
                            | 'billing_obd';
                          setItems((prev) =>
                            prev.map((x) =>
                              x.id === it.id ? { ...x, selectedType: nextVal } : x
                            )
                          );
                        }}
                        className="px-2 py-1 border border-slate-300 rounded text-xs font-medium bg-white text-slate-800"
                      >
                        {TYPE_OPTIONS.map((opt) => (
                          <option key={opt.value} value={opt.value}>
                            {opt.label}
                          </option>
                        ))}
                      </select>
                      <button
                        type="button"
                        onClick={() => setItems((prev) => prev.filter((x) => x.id !== it.id))}
                        className="p-1 text-slate-400 hover:text-red-700 rounded"
                        title="Remove file"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>

        <div className="px-4 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-between gap-2">
          <span className="text-[11px] text-slate-500">
            Sequence: 1. FG Stock → 2. Pending Orders → 3. VL06O Match
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={syncing}
              onClick={onClose}
              className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
            >
              Cancel
            </button>
            <button
              type="button"
              disabled={items.length === 0 || syncing || classifying}
              onClick={() => void handleRunSync()}
              className="inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 disabled:opacity-50 rounded-md"
            >
              {syncing ? (
                <>
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  Syncing All...
                </>
              ) : (
                <>
                  <CheckCircle2 className="w-3.5 h-3.5" />
                  Sync {items.length > 0 ? `${items.length} File(s)` : 'Files'}
                </>
              )}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
