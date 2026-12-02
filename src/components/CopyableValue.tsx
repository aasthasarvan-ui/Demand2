import React, { useState } from 'react';
import { Check, Copy } from 'lucide-react';
import { copyTextToClipboard } from '../utils/clipboard';

interface CopyableValueProps {
  value: string | number | null | undefined;
  label?: string;
  emptyFallback?: string;
  className?: string;
  iconAlwaysVisible?: boolean;
  nowrap?: boolean;
  title?: string;
}

/**
 * High-density table cell value with 1-click copy.
 * Clicking the value or its inline copy icon copies the raw value cleanly
 * and shows a brief emerald checkmark without clipping text behind ellipses.
 */
export const CopyableValue: React.FC<CopyableValueProps> = ({
  value,
  label = 'Value',
  emptyFallback = '—',
  className = '',
  iconAlwaysVisible = false,
  nowrap = false,
  title,
}) => {
  const [copied, setCopied] = useState(false);
  const text = String(value ?? '').trim();

  if (!text) {
    return <span className={className}>{emptyFallback}</span>;
  }

  const handleCopy = async (e: React.MouseEvent) => {
    e.stopPropagation();
    const ok = await copyTextToClipboard(text, label);
    if (ok) {
      setCopied(true);
      setTimeout(() => setCopied(false), 1400);
    }
  };

  return (
    <button
      type="button"
      onClick={(e) => void handleCopy(e)}
      title={title || `Click to copy ${label}: ${text}`}
      className={`group/copy inline-flex items-center gap-1 max-w-full text-left rounded px-1 -mx-1 py-0.5 -my-0.5 hover:bg-black/6 active:bg-black/10 transition-colors cursor-pointer ${className}`}
    >
      <span className={nowrap ? 'whitespace-nowrap' : 'break-words whitespace-normal leading-snug'}>
        {text}
      </span>
      {copied ? (
        <Check className="no-print w-3 h-3 text-emerald-600 shrink-0" />
      ) : (
        <Copy
          className={`no-print w-3 h-3 shrink-0 transition-opacity ${
            iconAlwaysVisible
              ? 'opacity-45 group-hover/copy:opacity-100'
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
}

export const QuickCopyButton: React.FC<QuickCopyButtonProps> = ({
  getText,
  label,
  copiedLabel = 'Copied',
  toastLabel,
  title,
  disabled = false,
  tone = 'default',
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
      className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs rounded-md border transition-colors whitespace-nowrap shrink-0 disabled:opacity-45 disabled:cursor-not-allowed ${toneClasses}`}
    >
      {copied ? (
        <Check className="w-3.5 h-3.5 text-emerald-600" />
      ) : (
        <Copy className="w-3.5 h-3.5 opacity-80" />
      )}
      {copied ? copiedLabel : label}
    </button>
  );
};
