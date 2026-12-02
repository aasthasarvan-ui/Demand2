export interface CopiedNoticeDetail {
  label: string;
  preview: string;
}

export const COPIED_EVENT_NAME = 'gaadidispatch:copied';

/**
 * Reliable clipboard writer with automatic textarea + execCommand('copy') fallback
 * so 1-click copy always works inside iframes, non-focused contexts, and strict browsers.
 */
export async function copyTextToClipboard(
  text: string,
  label?: string
): Promise<boolean> {
  const clean = text ?? '';
  if (!clean) return false;

  let copied = false;

  // 1. Try modern Clipboard API first
  if (
    typeof navigator !== 'undefined' &&
    navigator.clipboard &&
    typeof navigator.clipboard.writeText === 'function'
  ) {
    try {
      await navigator.clipboard.writeText(clean);
      copied = true;
    } catch {
      copied = false;
    }
  }

  // 2. Fallback to off-screen textarea + execCommand('copy')
  if (!copied && typeof document !== 'undefined') {
    try {
      const textarea = document.createElement('textarea');
      textarea.value = clean;
      textarea.setAttribute('readonly', '');
      textarea.style.position = 'fixed';
      textarea.style.top = '-9999px';
      textarea.style.left = '-9999px';
      textarea.style.opacity = '0';
      document.body.appendChild(textarea);
      textarea.focus();
      textarea.select();
      textarea.setSelectionRange(0, clean.length);
      copied = document.execCommand('copy');
      document.body.removeChild(textarea);
    } catch {
      copied = false;
    }
  }

  if (copied && typeof window !== 'undefined' && label) {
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

  return copied;
}

export function uniqueNonEmpty(values: Array<string | number | null | undefined>): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const v of values) {
    const str = String(v ?? '').trim();
    if (str && !seen.has(str)) {
      seen.add(str);
      out.push(str);
    }
  }
  return out;
}
