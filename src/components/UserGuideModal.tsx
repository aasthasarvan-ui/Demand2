import React, { useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  BookOpen,
  CheckCircle2,
  Download,
  Lightbulb,
  Printer,
  Search,
  X,
} from 'lucide-react';
import { downloadUserGuidePdf, USER_GUIDE_CHAPTERS } from '../utils/userGuidePdf';

interface UserGuideModalProps {
  open: boolean;
  brandName?: string;
  onClose: () => void;
  onDownloaded?: () => void;
}

function triggerGuideModalPrint(): void {
  if (typeof document === 'undefined' || typeof window === 'undefined') return;
  document.body.classList.add('gd-printing-modal', 'gd-print-portrait');
  let cleaned = false;
  let mql: MediaQueryList | null = null;
  let safetyTimer: number | null = null;
  const cleanup = () => {
    if (cleaned) return;
    cleaned = true;
    document.body.classList.remove('gd-printing-modal', 'gd-print-portrait');
    window.removeEventListener('afterprint', cleanup);
    if (mql) {
      try {
        mql.removeEventListener('change', onMediaChange);
      } catch {
        // Ignore
      }
    }
    if (safetyTimer !== null) {
      window.clearTimeout(safetyTimer);
    }
  };
  const onMediaChange = (e: MediaQueryListEvent) => {
    if (!e.matches) cleanup();
  };
  window.addEventListener('afterprint', cleanup);
  if (typeof window.matchMedia === 'function') {
    mql = window.matchMedia('print');
    try {
      mql.addEventListener('change', onMediaChange);
    } catch {
      // Ignore
    }
  }
  safetyTimer = window.setTimeout(cleanup, 120000);
  requestAnimationFrame(() => {
    try {
      window.print();
    } catch {
      cleanup();
    }
  });
}

export const UserGuideModal: React.FC<UserGuideModalProps> = ({
  open,
  brandName = 'GaadiDispatch',
  onClose,
  onDownloaded,
}) => {
  const cleanBrand = brandName.trim() || 'GaadiDispatch';
  const [selectedChapterId, setSelectedChapterId] = useState<string>('ALL');
  const [search, setSearch] = useState('');

  const filteredChapters = useMemo(() => {
    const q = search.trim().toLowerCase();
    return USER_GUIDE_CHAPTERS.filter((ch) => {
      if (selectedChapterId !== 'ALL' && ch.id !== selectedChapterId && !q) {
        return false;
      }
      if (!q) return true;
      const inTitle =
        ch.title.toLowerCase().includes(q) || ch.subtitle.toLowerCase().includes(q);
      const inBlocks = ch.blocks.some(
        (b) =>
          b.heading.toLowerCase().includes(q) ||
          (b.tip || '').toLowerCase().includes(q) ||
          b.steps.some((s) => s.toLowerCase().includes(q))
      );
      return inTitle || inBlocks;
    });
  }, [selectedChapterId, search]);

  if (!open) return null;

  const handleDownloadPdf = () => {
    downloadUserGuidePdf(cleanBrand);
    if (onDownloaded) onDownloaded();
  };

  const modalContent = (
    <div className="gd-print-modal-root fixed inset-0 z-50 bg-slate-900/55 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-5">
      <div className="gd-print-modal-dialog bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-5xl max-h-[92vh] flex flex-col overflow-hidden">
        {/* Top Header Bar */}
        <div className="no-print px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-lg bg-blue-700 text-white flex items-center justify-center shrink-0">
              <BookOpen className="w-4 h-4" />
            </div>
            <div>
              <h2 className="text-base font-semibold text-slate-900">
                {cleanBrand} — Complete User Guide &amp; Operations Manual
              </h2>
              <p className="text-xs text-slate-500">
                Complete Hinglish + English SOP: Morning &amp; FG Re-Upload Math, Inline Edit, SAP Punch, Gate Queue, MIS &amp; All 50+ Shortcuts
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handleDownloadPdf}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md shadow-xs"
            >
              <Download className="w-3.5 h-3.5" />
              Download Full Guide (.pdf)
            </button>
            <button
              type="button"
              onClick={triggerGuideModalPrint}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
            >
              <Printer className="w-3.5 h-3.5" />
              Print Guide
            </button>
            <button
              type="button"
              onClick={onClose}
              aria-label="Close User Guide"
              className="p-1.5 text-slate-500 hover:text-slate-900 rounded-md hover:bg-slate-100"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Filter & Search Bar */}
        <div className="no-print px-5 py-2.5 border-b border-slate-200 bg-white flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-1.5">
            <button
              type="button"
              onClick={() => setSelectedChapterId('ALL')}
              className={`px-2.5 py-1 text-[11px] font-semibold rounded border transition-colors ${
                selectedChapterId === 'ALL'
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              All {USER_GUIDE_CHAPTERS.length} Chapters
            </button>
            {USER_GUIDE_CHAPTERS.map((ch) => (
              <button
                key={ch.id}
                type="button"
                onClick={() => setSelectedChapterId(ch.id)}
                className={`px-2.5 py-1 text-[11px] font-medium rounded border transition-colors whitespace-nowrap ${
                  selectedChapterId === ch.id
                    ? 'bg-blue-700 text-white border-blue-700 font-semibold'
                    : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                }`}
              >
                {ch.number}. {ch.title.split('&')[0].split(',')[0].trim()}
              </button>
            ))}
          </div>

          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search (e.g. FG 300, VL06O, Shortcut, QR)..."
              className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md w-60 focus:outline-none focus:ring-2 focus:ring-blue-600"
            />
          </div>
        </div>

        {/* Printable Scroll Body */}
        <div className="gd-print-modal-scroll p-5 overflow-y-auto space-y-5 text-xs bg-slate-50/50">
          <div className="hidden print:block border-b-2 border-slate-900 pb-3 mb-4">
            <h1 className="text-lg font-bold text-slate-900">
              {cleanBrand} — Complete User Guide &amp; Dispatch Operations Manual
            </h1>
            <p className="text-xs text-slate-600 mt-0.5">
              Generated {new Date().toLocaleDateString('en-IN')} · Billing, Godown, Gate &amp; SAP OBD Desk
            </p>
          </div>

          {filteredChapters.length === 0 ? (
            <div className="bg-white border border-slate-200 rounded-lg p-10 text-center text-slate-500">
              Koi matching topic nahi mila &ldquo;{search}&rdquo; ke liye.
            </div>
          ) : (
            filteredChapters.map((ch) => (
              <section
                key={ch.id}
                className="bg-white border border-slate-200 rounded-lg overflow-hidden"
              >
                <div className="px-4 py-3 bg-slate-900 text-white flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <div className="text-[10px] font-mono-num uppercase tracking-wider text-sky-300">
                      Chapter {ch.number}
                    </div>
                    <h3 className="text-sm font-semibold">{ch.title}</h3>
                  </div>
                  <span className="text-[11px] text-slate-300">{ch.subtitle}</span>
                </div>

                <div className="p-4 space-y-4">
                  {ch.blocks.map((blk) => (
                    <div key={blk.heading} className="space-y-2">
                      <h4 className="text-xs font-bold text-slate-900 border-b border-slate-100 pb-1">
                        {blk.heading}
                      </h4>
                      <ul className="space-y-1.5">
                        {blk.steps.map((st, sIdx) => (
                          <li
                            key={sIdx}
                            className="flex items-start gap-2 text-slate-700 leading-relaxed"
                          >
                            <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0 mt-0.5" />
                            <span>{st}</span>
                          </li>
                        ))}
                      </ul>
                      {blk.tip && (
                        <div className="bg-amber-50 border border-amber-200 rounded-md px-3 py-2 text-[11px] text-amber-950 flex items-start gap-2">
                          <Lightbulb className="w-3.5 h-3.5 text-amber-700 shrink-0 mt-0.5" />
                          <span>
                            <strong>Pro Tip:</strong> {blk.tip}
                          </span>
                        </div>
                      )}
                    </div>
                  ))}
                </div>
              </section>
            ))
          )}
        </div>
      </div>
    </div>
  );

  return typeof document !== 'undefined' ? createPortal(modalContent, document.body) : modalContent;
};
