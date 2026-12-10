import { useCallback, useEffect, useState } from 'react';

const STORAGE_KEY = 'gaadidispatch_copied_sos_v1';
export const SO_COPY_CHANGED_EVENT = 'gaadidispatch:so-copy-changed';

export function normalizeSalesOrderKey(so: string | number | null | undefined): string {
  return String(so ?? '').trim().toUpperCase();
}

function readStoredCopiedSos(): Set<string> {
  if (typeof window === 'undefined') return new Set();
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) return new Set();
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return new Set();
    const set = new Set<string>();
    for (const item of parsed) {
      const k = normalizeSalesOrderKey(item);
      if (k) set.add(k);
    }
    return set;
  } catch {
    return new Set();
  }
}

function writeStoredCopiedSos(set: Set<string>): void {
  if (typeof window === 'undefined') return;
  try {
    // Keep up to the most recent 600 SO keys to keep localStorage fast
    const arr = Array.from(set);
    const trimmed = arr.length > 600 ? arr.slice(arr.length - 600) : arr;
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(trimmed));
  } catch {
    // Ignore storage quota errors
  }
  window.dispatchEvent(new CustomEvent(SO_COPY_CHANGED_EVENT));
}

export function markSalesOrderCopied(so: string | number | null | undefined): void {
  const k = normalizeSalesOrderKey(so);
  if (!k) return;
  const set = readStoredCopiedSos();
  if (set.has(k)) {
    // Move to end (most recently copied)
    set.delete(k);
  }
  set.add(k);
  writeStoredCopiedSos(set);
}

export function markSalesOrdersCopied(sos: Array<string | number | null | undefined>): void {
  const set = readStoredCopiedSos();
  let changed = false;
  for (const so of sos) {
    const k = normalizeSalesOrderKey(so);
    if (k) {
      if (set.has(k)) set.delete(k);
      set.add(k);
      changed = true;
    }
  }
  if (changed) writeStoredCopiedSos(set);
}

export function unmarkSalesOrderCopied(so: string | number | null | undefined): void {
  const k = normalizeSalesOrderKey(so);
  if (!k) return;
  const set = readStoredCopiedSos();
  if (set.delete(k)) {
    writeStoredCopiedSos(set);
  }
}

export function toggleSalesOrderCopied(so: string | number | null | undefined): void {
  const k = normalizeSalesOrderKey(so);
  if (!k) return;
  const set = readStoredCopiedSos();
  if (set.has(k)) set.delete(k);
  else set.add(k);
  writeStoredCopiedSos(set);
}

export function clearCopiedSalesOrders(onlyKeys?: string[]): void {
  if (!onlyKeys || onlyKeys.length === 0) {
    writeStoredCopiedSos(new Set());
    return;
  }
  const set = readStoredCopiedSos();
  let changed = false;
  for (const k of onlyKeys) {
    const nk = normalizeSalesOrderKey(k);
    if (nk && set.delete(nk)) changed = true;
  }
  if (changed) writeStoredCopiedSos(set);
}

/**
 * Given ordered Sales Orders from the active table/view and the copied set,
 * returns the normalized key of the very first uncopied Sales Order ("NEXT ->").
 */
export function getNextUncopiedSalesOrder(
  orderedSos: Array<string | number | null | undefined>,
  copiedSet: Set<string>
): string {
  for (const raw of orderedSos) {
    const k = normalizeSalesOrderKey(raw);
    if (k && !copiedSet.has(k)) {
      return k;
    }
  }
  return '';
}

export function getNextUncopiedFromStorage(
  orderedSos: Array<string | number | null | undefined>
): string {
  return getNextUncopiedSalesOrder(orderedSos, readStoredCopiedSos());
}

export function getSoCopyProgress(
  orderedUniqueSos: string[],
  copiedSet: Set<string>
): { copiedCount: number; totalCount: number; nextSo: string } {
  let copiedCount = 0;
  let nextSo = '';
  for (const raw of orderedUniqueSos) {
    const k = normalizeSalesOrderKey(raw);
    if (!k) continue;
    if (copiedSet.has(k)) {
      copiedCount += 1;
    } else if (!nextSo) {
      nextSo = k;
    }
  }
  return {
    copiedCount,
    totalCount: orderedUniqueSos.length,
    nextSo,
  };
}

export function useCopiedSalesOrders() {
  const [copiedSos, setCopiedSos] = useState<Set<string>>(() => readStoredCopiedSos());

  useEffect(() => {
    const sync = () => setCopiedSos(readStoredCopiedSos());
    window.addEventListener(SO_COPY_CHANGED_EVENT, sync);
    window.addEventListener('storage', sync);
    return () => {
      window.removeEventListener(SO_COPY_CHANGED_EVENT, sync);
      window.removeEventListener('storage', sync);
    };
  }, []);

  const markCopied = useCallback((so: string) => markSalesOrderCopied(so), []);
  const markManyCopied = useCallback((sos: string[]) => markSalesOrdersCopied(sos), []);
  const toggleCopied = useCallback((so: string) => toggleSalesOrderCopied(so), []);
  const resetCopied = useCallback((onlyKeys?: string[]) => clearCopiedSalesOrders(onlyKeys), []);

  return {
    copiedSos,
    markCopied,
    markManyCopied,
    toggleCopied,
    resetCopied,
  };
}
