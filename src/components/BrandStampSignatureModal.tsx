import React, { useEffect, useRef, useState } from 'react';
import {
  Building2,
  Check,
  Eraser,
  FileCheck2,
  PenTool,
  RotateCcw,
  Save,
  Stamp,
  Upload,
  X,
} from 'lucide-react';
import { StampShape, WorkspaceBrandingConfig } from '../types/demand';
import {
  compressSignatureOrStampImage,
  DEFAULT_BRAND_NAME,
  DEFAULT_BRANDING_CONFIG,
  generateVectorStampPngDataUrl,
  resolveBrandingConfig,
} from '../utils/documentBranding';

interface BrandStampSignatureModalProps {
  open: boolean;
  onClose: () => void;
  branding: WorkspaceBrandingConfig;
  onSaveBranding: (next: WorkspaceBrandingConfig) => void;
  notify: (type: 'success' | 'info' | 'warning' | 'error', title: string, detail?: string) => void;
}

type StudioTab = 'branding' | 'signature' | 'stamp';

const INK_PALETTE: Array<{ label: string; color: string }> = [
  { label: 'Royal Blue', color: '#1d4ed8' },
  { label: 'Deep Navy', color: '#0f172a' },
  { label: 'Crimson Red', color: '#b91c1c' },
  { label: 'Forest Green', color: '#047857' },
];

export const BrandStampSignatureModal: React.FC<BrandStampSignatureModalProps> = ({
  open,
  onClose,
  branding,
  onSaveBranding,
  notify,
}) => {
  const [activeTab, setActiveTab] = useState<StudioTab>('branding');
  const [draft, setDraft] = useState<WorkspaceBrandingConfig>(() =>
    resolveBrandingConfig(null, branding)
  );

  // Signature pad state
  const sigCanvasRef = useRef<HTMLCanvasElement | null>(null);
  const sigUploadRef = useRef<HTMLInputElement | null>(null);
  const stampUploadRef = useRef<HTMLInputElement | null>(null);
  const isDrawingRef = useRef(false);
  const skipNextSigRedrawRef = useRef(false);
  const [stampAutoLive, setStampAutoLive] = useState(false);
  const [sigInkColor, setSigInkColor] = useState('#0f172a');
  const [sigPenWidth, setSigPenWidth] = useState(2.6);
  const [sigStrokeSnapshots, setSigStrokeSnapshots] = useState<string[]>([]);

  useEffect(() => {
    if (!open) return;
    const resolved = resolveBrandingConfig(null, branding);
    setDraft(resolved);
    setSigStrokeSnapshots([]);
    setStampAutoLive(false);
  }, [open, branding]);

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

  const initSignaturePadCanvas = () => {
    const canvas = sigCanvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    setSigStrokeSnapshots([]);
  };

  useEffect(() => {
    if (open && activeTab === 'signature') {
      if (skipNextSigRedrawRef.current) {
        skipNextSigRedrawRef.current = false;
        return undefined;
      }
      const id = window.setTimeout(() => {
        const canvas = sigCanvasRef.current;
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        if (!draft.signatureDataUrl) {
          ctx.clearRect(0, 0, canvas.width, canvas.height);
          return;
        }
        const img = new Image();
        img.onload = () => {
          ctx.clearRect(0, 0, canvas.width, canvas.height);
          if (img.width === canvas.width && img.height === canvas.height) {
            ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
          } else {
            const scale = Math.min(
              (canvas.width - 20) / Math.max(1, img.width),
              (canvas.height - 20) / Math.max(1, img.height)
            );
            const w = img.width * scale;
            const h = img.height * scale;
            ctx.drawImage(img, (canvas.width - w) / 2, (canvas.height - h) / 2, w, h);
          }
        };
        img.src = draft.signatureDataUrl;
      }, 25);
      return () => window.clearTimeout(id);
    }
    return undefined;
  }, [open, activeTab, draft.signatureDataUrl]);

  if (!open) return null;

  const getPointerCoords = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const canvas = sigCanvasRef.current;
    if (!canvas) return { x: 0, y: 0 };
    const rect = canvas.getBoundingClientRect();
    const scaleX = canvas.width / Math.max(1, rect.width);
    const scaleY = canvas.height / Math.max(1, rect.height);
    return {
      x: (e.clientX - rect.left) * scaleX,
      y: (e.clientY - rect.top) * scaleY,
    };
  };

  const handleSigPointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const canvas = sigCanvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    try {
      setSigStrokeSnapshots((prev) => [...prev.slice(-14), canvas.toDataURL('image/png')]);
    } catch {
      // ignore snapshot failure
    }
    try {
      canvas.setPointerCapture(e.pointerId);
    } catch {
      // ignore if capture unavailable
    }
    const { x, y } = getPointerCoords(e);
    ctx.strokeStyle = sigInkColor;
    ctx.lineWidth = sigPenWidth;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    ctx.moveTo(x, y);
    ctx.lineTo(x + 0.01, y + 0.01);
    ctx.stroke();
    isDrawingRef.current = true;
  };

  const handleSigPointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!isDrawingRef.current) return;
    const canvas = sigCanvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    const { x, y } = getPointerCoords(e);
    ctx.lineTo(x, y);
    ctx.stroke();
  };

  const finishSigStroke = () => {
    if (!isDrawingRef.current) return;
    isDrawingRef.current = false;
    const canvas = sigCanvasRef.current;
    if (!canvas) return;
    skipNextSigRedrawRef.current = true;
    setDraft((prev) => ({
      ...prev,
      signatureDataUrl: canvas.toDataURL('image/png'),
    }));
  };

  const handleUndoSignatureStroke = () => {
    const canvas = sigCanvasRef.current;
    if (!canvas || sigStrokeSnapshots.length === 0) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    const last = sigStrokeSnapshots[sigStrokeSnapshots.length - 1];
    const nextStack = sigStrokeSnapshots.slice(0, -1);
    setSigStrokeSnapshots(nextStack);
    const img = new Image();
    img.onload = () => {
      ctx.clearRect(0, 0, canvas.width, canvas.height);
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      skipNextSigRedrawRef.current = true;
      setDraft((prev) => ({ ...prev, signatureDataUrl: canvas.toDataURL('image/png') }));
    };
    img.src = last;
  };

  const handleUploadSignature = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const png = await compressSignatureOrStampImage(file, {
        maxWidth: 340,
        maxHeight: 140,
        knockOutWhitePaper: true,
      });
      skipNextSigRedrawRef.current = false;
      setDraft((prev) => ({ ...prev, signatureDataUrl: png }));
      notify('success', 'Signature Uploaded', 'Transparent signature image ready for printouts.');
    } catch (err) {
      notify(
        'error',
        'Upload Failed',
        err instanceof Error ? err.message : 'Invalid signature file'
      );
    }
  };

  const handleUploadStamp = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const png = await compressSignatureOrStampImage(file, {
        maxWidth: 280,
        maxHeight: 280,
        knockOutWhitePaper: true,
      });
      setStampAutoLive(false);
      setDraft((prev) => ({ ...prev, stampDataUrl: png }));
      notify('success', 'Stamp Uploaded', 'Company rubber stamp image uploaded and optimized.');
    } catch (err) {
      notify('error', 'Upload Failed', err instanceof Error ? err.message : 'Invalid stamp image');
    }
  };

  const buildStampPng = (
    st: WorkspaceBrandingConfig['stampStyle'],
    cfg: WorkspaceBrandingConfig
  ) =>
    generateVectorStampPngDataUrl({
      shape: st.shape,
      topText: st.topText || cfg.companyLegalName || cfg.appName || DEFAULT_BRAND_NAME,
      centerText: st.centerText || 'DISPATCHED',
      bottomText: st.bottomText || 'AUTHORIZED SIGNATORY',
      inkColor: st.inkColor || '#1d4ed8',
    });

  const handleGenerateStamp = (nextStyle?: WorkspaceBrandingConfig['stampStyle']) => {
    setStampAutoLive(true);
    setDraft((prev) => {
      const st = nextStyle || prev.stampStyle;
      return {
        ...prev,
        stampStyle: st,
        stampDataUrl: buildStampPng(st, prev),
      };
    });
  };

  const updateStampTextField = (
    patch: Partial<WorkspaceBrandingConfig['stampStyle']>
  ) => {
    setStampAutoLive(true);
    setDraft((prev) => {
      const st = { ...prev.stampStyle, ...patch };
      return {
        ...prev,
        stampStyle: st,
        stampDataUrl: buildStampPng(st, prev),
      };
    });
  };

  const handleSaveAll = () => {
    const cleanAppName = draft.appName.trim() || DEFAULT_BRAND_NAME;
    const cleanLegal = draft.companyLegalName.trim();
    const shouldAutoGenerateStamp =
      stampAutoLive && !draft.stampDataUrl && Boolean(cleanLegal || draft.stampStyle.topText.trim());
    const finalStampUrl = shouldAutoGenerateStamp
      ? buildStampPng(draft.stampStyle, { ...draft, appName: cleanAppName, companyLegalName: cleanLegal })
      : draft.stampDataUrl;

    const clean: WorkspaceBrandingConfig = {
      ...draft,
      appName: cleanAppName,
      companyLegalName: cleanLegal,
      gstin: draft.gstin.trim().toUpperCase(),
      bankIfsc: draft.bankIfsc.trim().toUpperCase(),
      invoicePrefix: draft.invoicePrefix.trim() || 'INV-',
      challanPrefix: draft.challanPrefix.trim() || 'DC-',
      nextInvoiceSeq: Math.max(1, Math.floor(Number(draft.nextInvoiceSeq) || 1001)),
      nextChallanSeq: Math.max(1, Math.floor(Number(draft.nextChallanSeq) || 1001)),
      stampDataUrl: finalStampUrl,
    };
    onSaveBranding(clean);
    notify(
      'success',
      'Brand, Stamp & Signature Saved',
      `${clean.appName} profile synced across app and all printable documents.`
    );
    onClose();
  };

  const effectiveBrandPreview = draft.appName.trim() || DEFAULT_BRAND_NAME;

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/55 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-4"
      onClick={onClose}
    >
      <div
        className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-4xl max-h-[92vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-3 shrink-0">
          <div className="min-w-0">
            <h2 className="text-base font-bold text-slate-900 flex items-center gap-2 truncate">
              <Stamp className="w-4 h-4 text-blue-700 shrink-0" />
              App Name, Firm Profile, Digital Stamp &amp; Signature
            </h2>
            <p className="text-xs text-slate-500 mt-0.5 truncate">
              Customize software brand name, GST/Bank details, aur printable Challan / Invoice seal
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close Brand and Stamp Studio"
            className="p-1.5 text-slate-400 hover:text-slate-800 rounded-md"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Navigation Tabs */}
        <div className="px-5 py-2.5 border-b border-slate-200 bg-white flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={() => setActiveTab('branding')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors whitespace-nowrap ${
              activeTab === 'branding'
                ? 'bg-slate-900 text-white border-slate-900'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            <Building2 className="w-3.5 h-3.5" />
            1. App Name &amp; Firm Profile
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('signature')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors whitespace-nowrap ${
              activeTab === 'signature'
                ? 'bg-slate-900 text-white border-slate-900'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            <PenTool className="w-3.5 h-3.5" />
            2. Digital Signature Pad
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('stamp')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors whitespace-nowrap ${
              activeTab === 'stamp'
                ? 'bg-slate-900 text-white border-slate-900'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            <Stamp className="w-3.5 h-3.5" />
            3. Digital Rubber Stamp &amp; Print Rules
          </button>
        </div>

        {/* Body */}
        <div className="p-5 overflow-y-auto flex-1 space-y-5 text-xs">
          {activeTab === 'branding' && (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              <div className="md:col-span-2 p-3.5 rounded-lg border border-blue-200 bg-blue-50/60 flex flex-wrap items-center justify-between gap-3">
                <div className="space-y-1 flex-1 min-w-[220px]">
                  <label className="block font-semibold text-slate-800">
                    Custom Software / Display Name (Replaces &ldquo;GaadiDispatch&rdquo;)
                  </label>
                  <input
                    type="text"
                    value={draft.appName}
                    onChange={(e) => setDraft((p) => ({ ...p, appName: e.target.value }))}
                    placeholder="e.g. PashuAahar Dispatch / Shree Mill Logistics"
                    className="w-full px-3 py-2 text-sm font-bold text-slate-900 bg-white border border-blue-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                  />
                </div>
                <div className="flex items-center gap-2 shrink-0">
                  <div className="px-3 py-2 rounded-md bg-slate-900 text-white text-sm font-bold">
                    {effectiveBrandPreview}
                  </div>
                  <button
                    type="button"
                    onClick={() =>
                      setDraft((p) => ({ ...p, appName: DEFAULT_BRAND_NAME }))
                    }
                    className="px-2.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
                  >
                    Reset Default
                  </button>
                </div>
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">
                  Company / Mill Legal Name (For Challan &amp; Invoice Header)
                </label>
                <input
                  type="text"
                  value={draft.companyLegalName}
                  onChange={(e) =>
                    setDraft((p) => ({ ...p, companyLegalName: e.target.value }))
                  }
                  placeholder="e.g. Shree Agro Feeds Pvt. Ltd."
                  className="w-full px-3 py-2 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">
                  Tagline / Branch / Depot Label
                </label>
                <input
                  type="text"
                  value={draft.tagline}
                  onChange={(e) => setDraft((p) => ({ ...p, tagline: e.target.value }))}
                  placeholder="e.g. Dispatch & Logistics Control"
                  className="w-full px-3 py-2 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">Seller GSTIN</label>
                <input
                  type="text"
                  value={draft.gstin}
                  onChange={(e) =>
                    setDraft((p) => ({ ...p, gstin: e.target.value.toUpperCase() }))
                  }
                  placeholder="e.g. 07AABCU9603R1ZM"
                  className="w-full px-3 py-2 border border-slate-300 rounded-md font-mono uppercase focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>

              <div className="grid grid-cols-2 gap-2.5">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Phone</label>
                  <input
                    type="text"
                    value={draft.phone}
                    onChange={(e) => setDraft((p) => ({ ...p, phone: e.target.value }))}
                    placeholder="+91 98XXXXXXXX"
                    className="w-full px-3 py-2 border border-slate-300 rounded-md font-mono"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Email</label>
                  <input
                    type="email"
                    value={draft.email}
                    onChange={(e) => setDraft((p) => ({ ...p, email: e.target.value }))}
                    placeholder="dispatch@firm.in"
                    className="w-full px-3 py-2 border border-slate-300 rounded-md"
                  />
                </div>
              </div>

              <div className="md:col-span-2">
                <label className="block font-semibold text-slate-700 mb-1">
                  Plant / Office Full Address
                </label>
                <textarea
                  rows={2}
                  value={draft.address}
                  onChange={(e) => setDraft((p) => ({ ...p, address: e.target.value }))}
                  placeholder="Plot No, Industrial Area, City, State, PIN Code"
                  className="w-full px-3 py-2 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>

              <div className="md:col-span-2 border-t border-slate-200 pt-3 grid grid-cols-1 sm:grid-cols-2 md:grid-cols-4 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Bank Name</label>
                  <input
                    type="text"
                    value={draft.bankName}
                    onChange={(e) => setDraft((p) => ({ ...p, bankName: e.target.value }))}
                    placeholder="SBI / HDFC"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-md"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Account No</label>
                  <input
                    type="text"
                    value={draft.bankAccountNo}
                    onChange={(e) => setDraft((p) => ({ ...p, bankAccountNo: e.target.value }))}
                    placeholder="XXXXXXXXXXXX"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-md font-mono"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">IFSC Code</label>
                  <input
                    type="text"
                    value={draft.bankIfsc}
                    onChange={(e) =>
                      setDraft((p) => ({ ...p, bankIfsc: e.target.value.toUpperCase() }))
                    }
                    placeholder="SBIN0001234"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-md font-mono uppercase"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">UPI ID</label>
                  <input
                    type="text"
                    value={draft.upiId}
                    onChange={(e) => setDraft((p) => ({ ...p, upiId: e.target.value }))}
                    placeholder="firm@upi"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-md font-mono"
                  />
                </div>
              </div>

              <div className="md:col-span-2 border-t border-slate-200 pt-3 grid grid-cols-2 sm:grid-cols-4 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Challan Prefix</label>
                  <input
                    type="text"
                    value={draft.challanPrefix}
                    onChange={(e) => setDraft((p) => ({ ...p, challanPrefix: e.target.value }))}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-md font-mono"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Next Challan #</label>
                  <input
                    type="number"
                    min={1}
                    value={draft.nextChallanSeq}
                    onChange={(e) =>
                      setDraft((p) => ({
                        ...p,
                        nextChallanSeq: Math.max(1, Number(e.target.value) || 1),
                      }))
                    }
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-md font-mono tabular-nums"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Invoice Prefix</label>
                  <input
                    type="text"
                    value={draft.invoicePrefix}
                    onChange={(e) => setDraft((p) => ({ ...p, invoicePrefix: e.target.value }))}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-md font-mono"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Next Invoice #</label>
                  <input
                    type="number"
                    min={1}
                    value={draft.nextInvoiceSeq}
                    onChange={(e) =>
                      setDraft((p) => ({
                        ...p,
                        nextInvoiceSeq: Math.max(1, Number(e.target.value) || 1),
                      }))
                    }
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded-md font-mono tabular-nums"
                  />
                </div>
              </div>
            </div>
          )}

          {activeTab === 'signature' && (
            <div className="space-y-4">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Signatory Name (Shown below signature)
                  </label>
                  <input
                    type="text"
                    value={draft.signatoryName}
                    onChange={(e) =>
                      setDraft((p) => ({ ...p, signatoryName: e.target.value }))
                    }
                    placeholder="e.g. Rajesh Sharma"
                    className="w-full px-3 py-2 border border-slate-300 rounded-md"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Designation</label>
                  <input
                    type="text"
                    value={draft.signatoryDesignation}
                    onChange={(e) =>
                      setDraft((p) => ({ ...p, signatoryDesignation: e.target.value }))
                    }
                    placeholder="Authorized Signatory / Dispatch Manager"
                    className="w-full px-3 py-2 border border-slate-300 rounded-md"
                  />
                </div>
              </div>

              <div className="border border-slate-300 rounded-lg p-3.5 bg-slate-50 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="font-semibold text-slate-800">
                    Draw Signature with Mouse / Touch Finger / Stylus
                  </span>
                  <div className="flex flex-wrap items-center gap-2">
                    <div className="flex items-center gap-1">
                      {INK_PALETTE.slice(0, 3).map((ink) => (
                        <button
                          key={ink.color}
                          type="button"
                          onClick={() => setSigInkColor(ink.color)}
                          title={ink.label}
                          className={`w-5 h-5 rounded-full border-2 transition-transform ${
                            sigInkColor === ink.color
                              ? 'border-slate-900 scale-110'
                              : 'border-white shadow-xs'
                          }`}
                          style={{ backgroundColor: ink.color }}
                        />
                      ))}
                    </div>
                    <select
                      value={sigPenWidth}
                      onChange={(e) => setSigPenWidth(Number(e.target.value) || 2.6)}
                      className="px-2 py-1 border border-slate-300 rounded bg-white text-[11px] font-medium"
                    >
                      <option value={1.8}>Thin Pen</option>
                      <option value={2.6}>Medium Pen</option>
                      <option value={3.8}>Bold Pen</option>
                    </select>
                    <button
                      type="button"
                      disabled={sigStrokeSnapshots.length === 0}
                      onClick={handleUndoSignatureStroke}
                      className="inline-flex items-center gap-1 px-2.5 py-1 border border-slate-300 bg-white hover:bg-slate-100 rounded text-[11px] font-medium disabled:opacity-45"
                    >
                      <RotateCcw className="w-3 h-3" />
                      Undo
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        initSignaturePadCanvas();
                        setDraft((p) => ({ ...p, signatureDataUrl: '' }));
                      }}
                      className="inline-flex items-center gap-1 px-2.5 py-1 border border-red-200 bg-white text-red-700 hover:bg-red-50 rounded text-[11px] font-medium"
                    >
                      <Eraser className="w-3 h-3" />
                      Clear
                    </button>
                    <input
                      ref={sigUploadRef}
                      type="file"
                      accept="image/png,image/jpeg,image/webp"
                      onChange={handleUploadSignature}
                      className="hidden"
                    />
                    <button
                      type="button"
                      onClick={() => sigUploadRef.current?.click()}
                      className="inline-flex items-center gap-1 px-2.5 py-1 border border-blue-300 bg-blue-50 text-blue-900 hover:bg-blue-100 rounded text-[11px] font-semibold"
                    >
                      <Upload className="w-3 h-3" />
                      Upload Sign Image
                    </button>
                  </div>
                </div>

                <div className="bg-white border border-dashed border-slate-400 rounded-lg overflow-hidden">
                  <canvas
                    ref={sigCanvasRef}
                    width={680}
                    height={190}
                    onPointerDown={handleSigPointerDown}
                    onPointerMove={handleSigPointerMove}
                    onPointerUp={finishSigStroke}
                    onPointerCancel={finishSigStroke}
                    className="w-full h-44 touch-none cursor-crosshair block"
                  />
                </div>
                <p className="text-[11px] text-slate-500">
                  Tip: White paper par photo khinch kar upload karne par safed background automatic
                  hatakar transparent PNG signature ban jayega.
                </p>
              </div>
            </div>
          )}

          {activeTab === 'stamp' && (
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
              <div className="lg:col-span-7 space-y-3 border border-slate-200 rounded-lg p-3.5 bg-slate-50">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-bold text-slate-900">Auto-Generate Company Rubber Stamp</span>
                  <div className="flex items-center gap-1.5">
                    <input
                      ref={stampUploadRef}
                      type="file"
                      accept="image/png,image/jpeg,image/webp"
                      onChange={handleUploadStamp}
                      className="hidden"
                    />
                    <button
                      type="button"
                      onClick={() => stampUploadRef.current?.click()}
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-blue-900 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded"
                    >
                      <Upload className="w-3 h-3" />
                      Upload Stamp PNG/JPG
                    </button>
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">Stamp Shape</label>
                    <div className="grid grid-cols-2 gap-1.5">
                      {(['round', 'rect'] as StampShape[]).map((sh) => (
                        <button
                          key={sh}
                          type="button"
                          onClick={() =>
                            handleGenerateStamp({ ...draft.stampStyle, shape: sh })
                          }
                          className={`px-2.5 py-1.5 rounded border text-xs font-semibold ${
                            draft.stampStyle.shape === sh
                              ? 'bg-slate-900 text-white border-slate-900'
                              : 'bg-white text-slate-700 border-slate-300'
                          }`}
                        >
                          {sh === 'round' ? 'Round Circle' : 'Rectangular'}
                        </button>
                      ))}
                    </div>
                  </div>

                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">Stamp Ink Color</label>
                    <div className="flex items-center gap-2 pt-1">
                      {INK_PALETTE.map((ink) => (
                        <button
                          key={ink.color}
                          type="button"
                          onClick={() =>
                            handleGenerateStamp({ ...draft.stampStyle, inkColor: ink.color })
                          }
                          title={ink.label}
                          className={`w-7 h-7 rounded-full border-2 flex items-center justify-center ${
                            draft.stampStyle.inkColor === ink.color
                              ? 'border-slate-900 scale-110'
                              : 'border-white shadow-xs'
                          }`}
                          style={{ backgroundColor: ink.color }}
                        >
                          {draft.stampStyle.inkColor === ink.color && (
                            <Check className="w-3.5 h-3.5 text-white" />
                          )}
                        </button>
                      ))}
                    </div>
                  </div>
                </div>

                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Top Ring / Firm Text
                  </label>
                  <input
                    type="text"
                    value={draft.stampStyle.topText}
                    onChange={(e) => updateStampTextField({ topText: e.target.value })}
                    placeholder="SHREE AGRO FEEDS PVT LTD"
                    className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-md uppercase font-semibold"
                  />
                </div>

                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      Center Seal Tag
                    </label>
                    <input
                      type="text"
                      value={draft.stampStyle.centerText}
                      onChange={(e) => updateStampTextField({ centerText: e.target.value })}
                      placeholder="DISPATCHED"
                      className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-md uppercase font-semibold"
                    />
                  </div>
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      Bottom City / Role Text
                    </label>
                    <input
                      type="text"
                      value={draft.stampStyle.bottomText}
                      onChange={(e) => updateStampTextField({ bottomText: e.target.value })}
                      placeholder="AUTHORIZED SIGNATORY"
                      className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-md uppercase font-semibold"
                    />
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2 pt-1">
                  <button
                    type="button"
                    onClick={() => handleGenerateStamp()}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
                  >
                    <Stamp className="w-3.5 h-3.5" />
                    Generate &amp; Apply Digital Stamp
                  </button>
                  {draft.stampDataUrl && (
                    <button
                      type="button"
                      onClick={() => {
                        setStampAutoLive(false);
                        setDraft((p) => ({ ...p, stampDataUrl: '' }));
                      }}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-red-700 bg-white border border-red-200 hover:bg-red-50 rounded-md"
                    >
                      Remove Stamp
                    </button>
                  )}
                </div>

                {/* Print Visibility Matrix */}
                <div className="border-t border-slate-200 pt-3 space-y-2">
                  <div className="font-semibold text-slate-800">
                    Include Stamp &amp; Signature Automatically On:
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                    <label className="flex items-center gap-2 bg-white px-2.5 py-2 rounded border border-slate-200 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={draft.showStampOnDemand}
                        onChange={(e) =>
                          setDraft((p) => ({ ...p, showStampOnDemand: e.target.checked }))
                        }
                      />
                      <span>Demand Sheet Print &amp; PDF</span>
                    </label>
                    <label className="flex items-center gap-2 bg-white px-2.5 py-2 rounded border border-slate-200 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={draft.showStampOnChallan}
                        onChange={(e) =>
                          setDraft((p) => ({ ...p, showStampOnChallan: e.target.checked }))
                        }
                      />
                      <span>A5 / Batch / Delivery Challan</span>
                    </label>
                    <label className="flex items-center gap-2 bg-white px-2.5 py-2 rounded border border-slate-200 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={draft.showStampOnBilling}
                        onChange={(e) =>
                          setDraft((p) => ({ ...p, showStampOnBilling: e.target.checked }))
                        }
                      />
                      <span>Tax Invoice &amp; Billing PDF</span>
                    </label>
                    <label className="flex items-center gap-2 bg-white px-2.5 py-2 rounded border border-slate-200 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={draft.showStampOnThermal}
                        onChange={(e) =>
                          setDraft((p) => ({ ...p, showStampOnThermal: e.target.checked }))
                        }
                      />
                      <span>80mm Thermal / A4 Gate Token</span>
                    </label>
                  </div>
                </div>
              </div>

              {/* Right Live Seal + Signature Lockup Preview */}
              <div className="lg:col-span-5 border border-slate-200 rounded-lg p-4 bg-white flex flex-col justify-between">
                <div>
                  <div className="font-bold text-slate-900 flex items-center gap-1.5 mb-2">
                    <FileCheck2 className="w-4 h-4 text-emerald-700" />
                    Live Document Seal Preview
                  </div>
                  <p className="text-[11px] text-slate-500">
                    Printing aur PDF download ke right-bottom corner par aapka seal aisa dikhega:
                  </p>
                </div>

                <div className="my-4 p-4 border-2 border-dashed border-slate-300 rounded-lg bg-slate-50/60 flex flex-col items-end justify-between min-h-[190px]">
                  <div className="text-[11px] font-bold text-slate-900">
                    For {draft.companyLegalName.trim() || effectiveBrandPreview}
                  </div>
                  <div className="flex items-center justify-end gap-3 my-2 w-full">
                    {draft.stampDataUrl ? (
                      <img
                        src={draft.stampDataUrl}
                        alt="Digital Company Stamp"
                        className="h-24 w-auto object-contain select-none pointer-events-none"
                      />
                    ) : (
                      <div className="h-20 w-20 rounded-full border border-dashed border-slate-300 flex items-center justify-center text-[10px] text-slate-400 text-center px-1">
                        No Stamp Set
                      </div>
                    )}
                    {draft.signatureDataUrl ? (
                      <img
                        src={draft.signatureDataUrl}
                        alt="Authorized Digital Signature"
                        className="h-14 max-w-[140px] object-contain select-none pointer-events-none"
                      />
                    ) : (
                      <div className="h-12 w-28 border-b border-slate-300 flex items-end justify-center pb-1 text-[10px] text-slate-400">
                        No Signature Set
                      </div>
                    )}
                  </div>
                  <div className="text-right text-[11px] text-slate-700">
                    {draft.signatoryName.trim() && (
                      <div className="font-bold text-slate-900">{draft.signatoryName.trim()}</div>
                    )}
                    <div>{draft.signatoryDesignation.trim() || 'Authorized Signatory'}</div>
                  </div>
                </div>

                <div className="text-[11px] text-slate-500 flex items-center justify-between">
                  <span>Cloud Sync Ready (Auto-compressed PNG)</span>
                  <button
                    type="button"
                    onClick={() => {
                      setDraft({
                        ...DEFAULT_BRANDING_CONFIG,
                        stampStyle: { ...DEFAULT_BRANDING_CONFIG.stampStyle },
                      });
                    }}
                    className="text-red-700 hover:underline font-medium"
                  >
                    Reset All Branding
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2 shrink-0">
          <div className="text-[11px] text-slate-600">
            Active Brand: <strong className="text-slate-900">{effectiveBrandPreview}</strong>
            {draft.stampDataUrl ? ' · Stamp Ready' : ''}
            {draft.signatureDataUrl ? ' · Signature Ready' : ''}
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
            >
              Cancel
            </button>
            <button
              type="button"
              onClick={handleSaveAll}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md shadow-xs"
            >
              <Save className="w-3.5 h-3.5" />
              Save Brand, Stamp &amp; Signature
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
