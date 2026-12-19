import React, { useState } from 'react';
import { Check, Copy } from 'lucide-react';
import { copyTextToClipboard } from '../utils/clipboard';
import { markSalesOrderCopied } from '../utils/soCopyTracker';

interface CopyableValueProps {
  value: string | number | null | undefined;
  label?: string;
  emptyFallback?: string;
  className?: string;
  iconAlwaysVisible?: boolean;
  nowrap?: boolean;
  title?: string;
  /** Visual state for Sales Order copy tracking: 'copied' (green), 'next' (amber NEXT ->), or null */
  soStatus?: 'copied' | 'next' | 'pending' | null;
  /** Automatically mark in soCopyTracker when copied (defaults to true when label === 'Sales Order') */
  trackSoCopy?: boolean;
  onCopied?: (copiedText: string) => void;
}

/**
 * High-density table cell value with 1-click copy.
 * Clicking the value or its inline copy icon copies the raw value cleanly
 * and shows a brief emerald checkmark without clipping text behind ellipses.
 * For Sales Orders, also persists copy state and highlights COPIED / NEXT ->.
 */
export const CopyableValue: React.FC<CopyableValueProps> = ({
  value,
  label = 'Value',
  emptyFallback = '—',
  className = '',
  iconAlwaysVisible = false,
  nowrap = false,
  title,
  soStatus = null,
  trackSoCopy,
  onCopied,
}) => {
  const [copied, setCopied] = useState(false);
  const text = String(value ?? '').trim();
  const shouldTrackSo = trackSoCopy ?? label.toLowerCase() === 'sales order';

  if (!text) {
    return <span className={className}>{emptyFallback}</span>;
  }

  const handleCopy = async (e: React.MouseEvent) => {
    e.stopPropagation();
    const ok = await copyTextToClipboard(text, label);
    if (ok) {
      if (shouldTrackSo) {
        markSalesOrderCopied(text);
      }
      onCopied?.(text);
      setCopied(true);
      setTimeout(() => setCopied(false), 1400);
    }
  };

  const statusClasses =
    soStatus === 'copied'
      ? 'bg-emerald-100 text-emerald-950 border border-emerald-400 hover:bg-emerald-200/80 px-1.5 py-0.5 -mx-0.5'
      : soStatus === 'next'
      ? 'bg-amber-200 text-amber-950 border border-amber-500 ring-2 ring-amber-400/60 hover:bg-amber-300/80 px-1.5 py-0.5 -mx-0.5'
      : 'px-1 -mx-1 py-0.5 -my-0.5 hover:bg-black/6 active:bg-black/10';

  const statusTooltip =
    soStatus === 'copied'
      ? `Copied ✓ — Click to copy ${label} ${text} again`
      : soStatus === 'next'
      ? `NEXT ORDER TO COPY — Click to copy ${label}: ${text}`
      : title || `Click to copy ${label}: ${text}`;

  return (
    <button
      type="button"
      onClick={(e) => void handleCopy(e)}
      title={statusTooltip}
      className={`group/copy inline-flex items-center gap-1 max-w-full text-left rounded transition-colors cursor-pointer ${statusClasses} ${className}`}
    >
      <span className={nowrap ? 'whitespace-nowrap' : 'break-words whitespace-normal leading-snug'}>
        {text}
      </span>
      {soStatus === 'copied' && (
        <span className="no-print inline-flex items-center gap-0.5 px-1 py-0.2 rounded bg-emerald-600 text-white text-[9px] font-bold tracking-wide shrink-0">
          <Check className="w-2.5 h-2.5" />
          DONE
        </span>
      )}
      {soStatus === 'next' && (
        <span className="no-print inline-flex items-center px-1 py-0.2 rounded bg-amber-600 text-white text-[9px] font-bold tracking-wide shrink-0">
          NEXT →
        </span>
      )}
      {copied ? (
        <Check className="no-print w-3 h-3 text-emerald-600 shrink-0" />
      ) : (
        <Copy
          className={`no-print w-3 h-3 shrink-0 transition-opacity ${
            iconAlwaysVisible || soStatus === 'next'
              ? 'opacity-65 group-hover/copy:opacity-100'
              : 'opacity-0 group-hover/copy:opacity-75'
          }`}
        />
      )}
    </button>
  );
};

interface QuickCopyButtonProps {
  getText: () => string;
  label: string;
  copiedLabel?: string;
  toastLabel?: string;
  title?: string;
  disabled?: boolean;
  tone?: 'default' | 'amber' | 'blue' | 'emerald';
  shortcutHint?: string;
  onCopied?: (copiedText: string) => void;
}

export const QuickCopyButton: React.FC<QuickCopyButtonProps> = ({
  getText,
  label,
  copiedLabel = 'Copied',
  toastLabel,
  title,
  disabled = false,
  tone = 'default',
  shortcutHint,
  onCopied,
}) => {
  const [copied, setCopied] = useState(false);

  const toneClasses =
    tone === 'amber'
      ? 'text-amber-900 bg-amber-50 border-amber-300 hover:bg-amber-100 font-semibold'
      : tone === 'blue'
      ? 'text-blue-800 bg-blue-50 border-blue-200 hover:bg-blue-100 font-medium'
      : tone === 'emerald'
      ? 'text-emerald-800 bg-emerald-50 border-emerald-200 hover:bg-emerald-100 font-medium'
      : 'text-slate-700 bg-white border-slate-300 hover:bg-slate-50 font-medium';

  const handleClick = async () => {
    const text = getText();
    if (!text) return;
    const ok = await copyTextToClipboard(text, toastLabel || label);
    if (ok) {
      onCopied?.(text);
      setCopied(true);
      setTimeout(() => setCopied(false), 1700);
    }
  };

  return (
    <button
      type="button"
      disabled={disabled}
      onClick={() => void handleClick()}
      title={title || label}
      className={`gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs rounded-md border transition-colors whitespace-nowrap shrink-0 disabled:opacity-45 disabled:cursor-not-allowed ${toneClasses}`}
    >
      {copied ? (
        <Check className="w-3.5 h-3.5 text-emerald-600" />
      ) : (
        <Copy className="w-3.5 h-3.5 opacity-80" />
      )}
      <span>{copied ? copiedLabel : label}</span>
      {shortcutHint && (
        <kbd className="hidden sm:inline-block px-1 py-0.2 text-[10px] font-mono-num opacity-75 bg-black/5 border border-black/15 rounded">
          {shortcutHint}
        </kbd>
      )}
    </button>
  );
};
