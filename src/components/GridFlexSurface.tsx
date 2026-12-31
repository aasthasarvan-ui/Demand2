import React, { useCallback, useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  Maximize2,
  Minimize2,
  MoveHorizontal,
  MoveVertical,
  RotateCcw,
  SlidersHorizontal,
  X,
} from 'lucide-react';
import { SheetTabId } from '../types/demand';
import {
  DEFAULT_EXCEL_SHEET_LAYOUT,
  ExcelSheetLayoutPrefs,
  ExcelTableColWidthMap,
} from './ExcelWorkbookChrome';

export type TableBoxHeightMap = Record<string, number>;

export interface PerTableAdjustPrefs {
  widthPct?: number; // 70..180, default 100
  colScalePct?: number; // 70..180, default 100
  rowHeightPx?: number; // 0 = inherit sheet default, else 19..56
  fontPx?: number; // 0 = inherit sheet default, else 9.5..15
}

export type PerTableAdjustMap = Record<string, PerTableAdjustPrefs>;

const TABLE_BOX_HEIGHTS_STORAGE_KEY = 'gaadidispatch_v24_table_box_heights';
const PER_TABLE_ADJUST_STORAGE_KEY = 'gaadidispatch_v25_per_table_adjust';
const PER_TABLE_EXPANDED_STORAGE_KEY = 'gaadidispatch_v25_per_table_expanded';
const FLEX_TOOLBAR_OPEN_KEY = 'gaadidispatch_v24_flex_toolbar_open';

export function loadTableBoxHeights(): TableBoxHeightMap {
  try {
    const raw = localStorage.getItem(TABLE_BOX_HEIGHTS_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as TableBoxHeightMap;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

export function saveTableBoxHeights(next: TableBoxHeightMap): void {
  try {
    localStorage.setItem(TABLE_BOX_HEIGHTS_STORAGE_KEY, JSON.stringify(next));
  } catch {
    // ignore storage errors
  }
}

function loadPerTableAdjustMap(): PerTableAdjustMap {
  try {
    const raw = localStorage.getItem(PER_TABLE_ADJUST_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as PerTableAdjustMap;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

function savePerTableAdjustMap(next: PerTableAdjustMap): void {
  try {
    localStorage.setItem(PER_TABLE_ADJUST_STORAGE_KEY, JSON.stringify(next));
  } catch {
    // ignore
  }
}

function loadExpandedTableMap(): Record<string, boolean> {
  try {
    const raw = localStorage.getItem(PER_TABLE_EXPANDED_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, boolean>;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

function saveExpandedTableMap(next: Record<string, boolean>): void {
  try {
    localStorage.setItem(PER_TABLE_EXPANDED_STORAGE_KEY, JSON.stringify(next));
  } catch {
    // ignore
  }
}

export function loadFlexToolbarOpen(): boolean {
  try {
    return localStorage.getItem(FLEX_TOOLBAR_OPEN_KEY) === '1';
  } catch {
    return false;
  }
}

export function saveFlexToolbarOpen(open: boolean): void {
  try {
    localStorage.setItem(FLEX_TOOLBAR_OPEN_KEY, open ? '1' : '0');
  } catch {
    // ignore
  }
}

export function computeUniversalTablePersistKey(
  table: HTMLTableElement,
  activeTab: string
): string {
  const existing = table.getAttribute('data-xl-table-id');
  if (existing) return existing;
  const headers = Array.from(table.querySelectorAll('thead th'))
    .slice(0, 6)
    .map((th) => (th.textContent || '').replace(/\s+/g, ' ').trim().slice(0, 14))
    .join('|');
  const key = `${activeTab}::${headers || `cols_${table.rows[0]?.cells.length || 0}`}`;
  table.setAttribute('data-xl-table-id', key);
  return key;
}

function findScrollableTableContainer(table: HTMLTableElement): HTMLElement | null {
  let cur: HTMLElement | null = table.parentElement;
  let depth = 0;
  while (cur && depth < 3) {
    const cls = cur.className || '';
    if (
      typeof cls === 'string' &&
      (cls.includes('overflow-x-auto') ||
        cls.includes('overflow-y-auto') ||
        cls.includes('overflow-auto') ||
        cls.includes('gd-freeze-panes') ||
        cls.includes('gd-xl-box-managed'))
    ) {
      return cur;
    }
    cur = cur.parentElement;
    depth += 1;
  }
  return null;
}

function isEligibleDataTable(table: HTMLTableElement): boolean {
  if (table.classList.contains('gd-qi-excel-table')) return false;
  if (table.closest('.gd-no-table-adjust') || table.closest('.gd-per-table-adjust-slot')) {
    return false;
  }
  const hasThead = Boolean(table.querySelector('thead th'));
  const colCount = table.rows[0]?.cells.length || 0;
  if (!hasThead && colCount < 2) return false;
  if (table.rows.length === 0 || colCount < 2) return false;
  return true;
}

interface TableAdjustSlotEntry {
  key: string;
  slotEl: HTMLDivElement;
}

export const UniversalGridFlexSurface: React.FC<{
  activeTab: SheetTabId;
  excelMode: boolean;
  layoutPrefs: ExcelSheetLayoutPrefs;
  hasCustomRowStyle: boolean;
  onChangeLayoutPrefs: (next: ExcelSheetLayoutPrefs) => void;
  tableColWidths: ExcelTableColWidthMap;
  onUpdateTableColWidths: (next: ExcelTableColWidthMap) => void;
  tableBoxHeights: TableBoxHeightMap;
  onUpdateTableBoxHeights: (next: TableBoxHeightMap) => void;
  defaultBoxMaxHeightPx: number;
  children: React.ReactNode;
}> = React.memo(({
  activeTab,
  excelMode,
  layoutPrefs,
  hasCustomRowStyle,
  onChangeLayoutPrefs,
  tableColWidths,
  onUpdateTableColWidths,
  tableBoxHeights,
  onUpdateTableBoxHeights,
  defaultBoxMaxHeightPx,
  children,
}) => {
  const surfaceRef = useRef<HTMLDivElement | null>(null);
  const slotMapRef = useRef<Map<HTMLTableElement, TableAdjustSlotEntry>>(new Map());
  const [tableSlots, setTableSlots] = useState<TableAdjustSlotEntry[]>([]);

  const [perTablePrefs, setPerTablePrefs] = useState<PerTableAdjustMap>(() =>
    loadPerTableAdjustMap()
  );
  const [expandedTables, setExpandedTables] = useState<Record<string, boolean>>(() =>
    loadExpandedTableMap()
  );

  const [dragGuide, setDragGuide] = useState<{
    mode: 'col' | 'row' | 'box';
    pos: number;
    label: string;
  } | null>(null);

  const tableColWidthsRef = useRef(tableColWidths);
  tableColWidthsRef.current = tableColWidths;
  const tableBoxHeightsRef = useRef(tableBoxHeights);
  tableBoxHeightsRef.current = tableBoxHeights;
  const layoutPrefsRef = useRef(layoutPrefs);
  layoutPrefsRef.current = layoutPrefs;
  const defaultBoxMaxHeightRef = useRef(defaultBoxMaxHeightPx);
  defaultBoxMaxHeightRef.current = defaultBoxMaxHeightPx;
  const perTablePrefsRef = useRef(perTablePrefs);
  perTablePrefsRef.current = perTablePrefs;

  const updateSingleTablePrefs = useCallback(
    (tKey: string, patch: Partial<PerTableAdjustPrefs>) => {
      setPerTablePrefs((prev) => {
        const merged: PerTableAdjustPrefs = { ...(prev[tKey] || {}), ...patch };
        if (merged.widthPct === 100) delete merged.widthPct;
        if (merged.colScalePct === 100) delete merged.colScalePct;
        if (!merged.rowHeightPx) delete merged.rowHeightPx;
        if (!merged.fontPx) delete merged.fontPx;

        const next = { ...prev };
        if (Object.keys(merged).length === 0) {
          delete next[tKey];
        } else {
          next[tKey] = merged;
        }
        savePerTableAdjustMap(next);
        return next;
      });
    },
    []
  );

  const toggleTableAdjustExpanded = useCallback(
    (tKey: string) => {
      setExpandedTables((prev) => {
        const currentlyOpen = Boolean(prev[tKey]);
        const next = { ...prev, [tKey]: !currentlyOpen };
        saveExpandedTableMap(next);
        return next;
      });
    },
    []
  );

  const handleResetSingleTable = useCallback(
    (tKey: string) => {
      // Reset per-table adjust prefs
      setPerTablePrefs((prev) => {
        if (!prev[tKey]) return prev;
        const next = { ...prev };
        delete next[tKey];
        savePerTableAdjustMap(next);
        return next;
      });
      // Reset container height
      if (tableBoxHeightsRef.current[tKey] !== undefined) {
        const nextBox = { ...tableBoxHeightsRef.current };
        delete nextBox[tKey];
        onUpdateTableBoxHeights(nextBox);
      }
      // Reset dragged column widths
      if (tableColWidthsRef.current[tKey] !== undefined) {
        const nextCols = { ...tableColWidthsRef.current };
        delete nextCols[tKey];
        onUpdateTableColWidths(nextCols);
      }
    },
    [onUpdateTableBoxHeights, onUpdateTableColWidths]
  );

  const syncTablesAndSlots = useCallback(() => {
    const root = surfaceRef.current;
    if (!root) return;
    const widthsMap = tableColWidthsRef.current;
    const boxMap = tableBoxHeightsRef.current;
    const defBoxH = defaultBoxMaxHeightRef.current;
    const tblPrefsMap = perTablePrefsRef.current;
    const sheetPrefs = layoutPrefsRef.current;

    const liveTables = new Set<HTMLTableElement>();
    const seenAnchorNodes = new Set<HTMLElement>();
    const tables = root.querySelectorAll<HTMLTableElement>('table');
    const seenKeys = new Map<string, number>();

    tables.forEach((tbl) => {
      if (tbl.closest('.gd-no-table-adjust') || tbl.closest('.gd-per-table-adjust-slot')) {
        return;
      }
      let tKey = computeUniversalTablePersistKey(tbl, activeTab);
      const countSoFar = seenKeys.get(tKey) || 0;
      seenKeys.set(tKey, countSoFar + 1);
      if (countSoFar > 0 && !tbl.getAttribute('data-xl-table-unique')) {
        tKey = `${tKey}__#${countSoFar + 1}`;
        tbl.setAttribute('data-xl-table-id', tKey);
      }
      tbl.setAttribute('data-xl-table-unique', '1');

      const colRecord = widthsMap[tKey];
      const tPref = tblPrefsMap[tKey] || {};
      const colScale = tPref.colScalePct && tPref.colScalePct !== 100 ? tPref.colScalePct : 100;
      const widthPct = tPref.widthPct && tPref.widthPct !== 100 ? tPref.widthPct : 100;

      // Apply per-table row height / font / cell padding CSS variables
      const hasAnyTblCssVar =
        Boolean(tPref.rowHeightPx && tPref.rowHeightPx > 0) ||
        Boolean(tPref.fontPx && tPref.fontPx > 0) ||
        colScale !== 100;

      if (hasAnyTblCssVar) {
        tbl.setAttribute('data-gd-tbl-flex', '1');
        if (tPref.rowHeightPx && tPref.rowHeightPx > 0) {
          tbl.style.setProperty('--gd-tbl-row-h', `${tPref.rowHeightPx}px`);
        } else {
          tbl.style.removeProperty('--gd-tbl-row-h');
        }
        if (tPref.fontPx && tPref.fontPx > 0) {
          tbl.style.setProperty('--gd-tbl-font', `${tPref.fontPx}px`);
        } else {
          tbl.style.removeProperty('--gd-tbl-font');
        }
        if (colScale !== 100) {
          const scaledPad = Math.max(2, Math.round(sheetPrefs.colPaddingPx * (colScale / 100)));
          tbl.style.setProperty('--gd-tbl-cell-pad', `${scaledPad}px`);
        } else {
          tbl.style.removeProperty('--gd-tbl-cell-pad');
        }
      } else if (tbl.hasAttribute('data-gd-tbl-flex')) {
        tbl.removeAttribute('data-gd-tbl-flex');
        tbl.style.removeProperty('--gd-tbl-row-h');
        tbl.style.removeProperty('--gd-tbl-font');
        tbl.style.removeProperty('--gd-tbl-cell-pad');
      }

      // Apply per-table width percentage
      const wrap = findScrollableTableContainer(tbl);
      if (widthPct > 100) {
        const wStr = `${widthPct}%`;
        tbl.style.width = wStr;
        tbl.style.minWidth = wStr;
        tbl.setAttribute('data-gd-tbl-w', '1');
        if (wrap) {
          wrap.style.maxWidth = '';
          wrap.style.width = '';
          wrap.style.overflowX = 'auto';
        }
      } else if (widthPct < 100) {
        tbl.style.width = '';
        tbl.style.minWidth = '';
        tbl.removeAttribute('data-gd-tbl-w');
        if (wrap) {
          wrap.style.width = `${widthPct}%`;
          wrap.style.maxWidth = `${widthPct}%`;
        } else {
          tbl.style.width = `${widthPct}%`;
          tbl.setAttribute('data-gd-tbl-w', '1');
        }
      } else {
        if (tbl.hasAttribute('data-gd-tbl-w')) {
          tbl.style.width = '';
          tbl.style.minWidth = '';
          tbl.removeAttribute('data-gd-tbl-w');
        }
        if (wrap && (wrap.style.width || wrap.style.maxWidth)) {
          wrap.style.width = '';
          wrap.style.maxWidth = '';
        }
      }

      // Apply per-column dragged widths + colScale multiplier
      const hdrRows = tbl.querySelectorAll<HTMLTableRowElement>('thead tr');
      const targetRow = hdrRows.length > 0 ? hdrRows[hdrRows.length - 1] : tbl.rows[0];
      if (targetRow) {
        Array.from(targetRow.cells).forEach((cell, cIdx) => {
          const savedW = colRecord?.[cIdx];
          if (savedW && savedW >= 28) {
            const effW = colScale !== 100 ? Math.round((savedW * colScale) / 100) : savedW;
            const pxStr = `${effW}px`;
            if (cell.style.width !== pxStr) {
              cell.style.width = pxStr;
              cell.style.minWidth = pxStr;
            }
            cell.setAttribute('data-xl-resized', '1');
          } else if (colScale !== 100) {
            let baseW = Number(cell.getAttribute('data-gd-base-w') || '0');
            if (!baseW) {
              baseW = Math.max(42, Math.round(cell.getBoundingClientRect().width));
              if (baseW > 0) cell.setAttribute('data-gd-base-w', String(baseW));
            }
            if (baseW > 0) {
              const effW = Math.max(32, Math.round((baseW * colScale) / 100));
              const pxStr = `${effW}px`;
              cell.style.width = pxStr;
              cell.style.minWidth = pxStr;
              cell.setAttribute('data-xl-resized', '1');
            }
          } else if (cell.hasAttribute('data-xl-resized')) {
            cell.style.width = '';
            cell.style.minWidth = '';
            cell.removeAttribute('data-xl-resized');
            cell.removeAttribute('data-gd-base-w');
          }
        });
      }

      // Apply scrollable table container height
      if (wrap) {
        wrap.setAttribute('data-gd-flex-box', tKey);
        const savedBoxH = boxMap[tKey];
        const effectiveH = savedBoxH && savedBoxH >= 140 ? savedBoxH : defBoxH > 0 ? defBoxH : 0;
        if (effectiveH > 0) {
          const hStr = `${effectiveH}px`;
          if (wrap.style.maxHeight !== hStr) {
            wrap.style.maxHeight = hStr;
          }
          if (wrap.style.overflowY !== 'auto') {
            wrap.style.overflowY = 'auto';
          }
          wrap.setAttribute('data-gd-flex-box-sized', '1');
        } else if (wrap.hasAttribute('data-gd-flex-box-sized')) {
          wrap.style.maxHeight = '';
          wrap.style.overflowY = '';
          wrap.removeAttribute('data-gd-flex-box-sized');
        }
      }

      // Manage per-table Adjust Bar portal slot for every eligible data table (at most 1 slot per anchor wrapper)
      const anchorNode: HTMLElement = wrap || tbl;
      const isSharedMultiTableWrap = Boolean(wrap && wrap.querySelectorAll('table').length > 1);
      if (isEligibleDataTable(tbl) && !isSharedMultiTableWrap && !seenAnchorNodes.has(anchorNode)) {
        seenAnchorNodes.add(anchorNode);
        liveTables.add(tbl);
        const parentEl = anchorNode.parentElement;
        if (parentEl && !parentEl.classList.contains('gd-per-table-adjust-slot')) {
          let existingEntry = slotMapRef.current.get(tbl);
          if (!existingEntry || !existingEntry.slotEl.isConnected) {
            const slotEl = document.createElement('div');
            slotEl.className = 'gd-per-table-adjust-slot no-print';
            slotEl.setAttribute('data-gd-slot-key', tKey);
            parentEl.insertBefore(slotEl, anchorNode);
            existingEntry = { key: tKey, slotEl };
            slotMapRef.current.set(tbl, existingEntry);
          } else {
            if (existingEntry.key !== tKey) {
              existingEntry.key = tKey;
              existingEntry.slotEl.setAttribute('data-gd-slot-key', tKey);
            }
            if (existingEntry.slotEl.nextSibling !== anchorNode || existingEntry.slotEl.parentElement !== parentEl) {
              parentEl.insertBefore(existingEntry.slotEl, anchorNode);
            }
          }
        }
      }
    });

    // Clean up orphaned slots whose tables were unmounted
    const nextSlots: TableAdjustSlotEntry[] = [];
    for (const [tbl, entry] of Array.from(slotMapRef.current.entries())) {
      if (!tbl.isConnected || !liveTables.has(tbl)) {
        if (entry.slotEl.parentNode) {
          entry.slotEl.parentNode.removeChild(entry.slotEl);
        }
        slotMapRef.current.delete(tbl);
      } else {
        nextSlots.push(entry);
      }
    }

    setTableSlots((prev) => {
      if (
        prev.length === nextSlots.length &&
        prev.every((p, idx) => p.key === nextSlots[idx].key && p.slotEl === nextSlots[idx].slotEl)
      ) {
        return prev;
      }
      return nextSlots;
    });
  }, [activeTab]);

  useEffect(() => {
    const root = surfaceRef.current;
    if (!root) return;
    let rafId = 0;
    let timerId = 0;

    const scheduleSync = (delayMs: number) => {
      if (timerId) window.clearTimeout(timerId);
      if (rafId) cancelAnimationFrame(rafId);
      if (delayMs <= 0) {
        rafId = requestAnimationFrame(() => {
          rafId = 0;
          syncTablesAndSlots();
        });
      } else {
        timerId = window.setTimeout(() => {
          timerId = 0;
          rafId = requestAnimationFrame(() => {
            rafId = 0;
            syncTablesAndSlots();
          });
        }, delayMs);
      }
    };

    // Defer initial DOM scan until after browser paints the switched tab
    scheduleSync(0);

    const obs = new MutationObserver((mutations) => {
      const onlySlotMutations = mutations.every((m) => {
        const target = m.target as HTMLElement | null;
        if (target?.closest?.('.gd-per-table-adjust-slot')) return true;
        const added = Array.from(m.addedNodes);
        const removed = Array.from(m.removedNodes);
        const allAddedSlot = added.every(
          (n) => n instanceof HTMLElement && n.classList.contains('gd-per-table-adjust-slot')
        );
        const allRemovedSlot = removed.every(
          (n) => n instanceof HTMLElement && n.classList.contains('gd-per-table-adjust-slot')
        );
        return (added.length > 0 || removed.length > 0) && allAddedSlot && allRemovedSlot;
      });
      if (onlySlotMutations) return;
      scheduleSync(48);
    });
    obs.observe(root, { childList: true, subtree: true });
    return () => {
      if (timerId) window.clearTimeout(timerId);
      if (rafId) cancelAnimationFrame(rafId);
      obs.disconnect();
    };
  }, [
    syncTablesAndSlots,
    tableColWidths,
    tableBoxHeights,
    defaultBoxMaxHeightPx,
    perTablePrefs,
    layoutPrefs,
  ]);

  const detectResizeTarget = (ev: MouseEvent | React.MouseEvent<HTMLElement>) => {
    const el = ev.target as HTMLElement | null;
    if (!el || el.closest('.gd-per-table-adjust-slot')) return null;

    // Quick skip when pointer is not inside a table or resizable box
    const boxEl = el.closest('[data-gd-flex-box]') as HTMLElement | null;
    const cell = el.closest('table td, table th') as HTMLTableCellElement | null;
    if (!boxEl && !cell) return null;

    // 1. Check bottom border of any scrollable table box wrapper (7px zone)
    if (boxEl) {
      const boxRect = boxEl.getBoundingClientRect();
      if (
        Math.abs(boxRect.bottom - ev.clientY) <= 7 &&
        ev.clientX >= boxRect.left &&
        ev.clientX <= boxRect.right
      ) {
        return { kind: 'box' as const, box: boxEl, rect: boxRect };
      }
    }

    // 2. Check right edge of any <th> header cell (7px zone) -> column resize
    if (cell && cell.tagName === 'TH') {
      const rect = cell.getBoundingClientRect();
      if (rect.right - ev.clientX <= 7 && rect.right - ev.clientX >= -2) {
        return { kind: 'col' as const, cell, rect };
      }
    }

    // 3. Check bottom edge of any <td> or <th> -> global row height resize
    if (cell) {
      const rect = cell.getBoundingClientRect();
      if (rect.bottom - ev.clientY <= 5 && rect.bottom - ev.clientY >= -2) {
        return { kind: 'row' as const, cell, rect };
      }
    }

    return null;
  };

  const handleSurfaceMouseMove = (ev: React.MouseEvent<HTMLDivElement>) => {
    if (!surfaceRef.current) return;
    const hit = detectResizeTarget(ev);
    const nextCursor =
      hit?.kind === 'col'
        ? 'col-resize'
        : hit?.kind === 'row'
        ? 'row-resize'
        : hit?.kind === 'box'
        ? 'ns-resize'
        : '';
    if (surfaceRef.current.style.cursor !== nextCursor) {
      surfaceRef.current.style.cursor = nextCursor;
    }
  };

  const handleSurfaceMouseDown = (ev: React.MouseEvent<HTMLDivElement>) => {
    if (ev.button !== 0) return;
    const hit = detectResizeTarget(ev);
    if (!hit) return;
    ev.preventDefault();
    ev.stopPropagation();

    if (hit.kind === 'col') {
      const th = hit.cell;
      const tbl = th.closest('table') as HTMLTableElement | null;
      if (!tbl) return;
      const startX = ev.clientX;
      const startW = Math.max(32, Math.round(hit.rect.width));
      const colIdx = th.cellIndex >= 0 ? th.cellIndex : 0;
      const tKey = computeUniversalTablePersistKey(tbl, activeTab);
      th.setAttribute('data-xl-resized', '1');

      const onMove = (moveEv: MouseEvent) => {
        const nextW = Math.max(36, Math.min(820, Math.round(startW + (moveEv.clientX - startX))));
        const pxStr = `${nextW}px`;
        th.style.width = pxStr;
        th.style.minWidth = pxStr;
        setDragGuide({ mode: 'col', pos: moveEv.clientX, label: `${nextW} px` });
      };

      const onUp = (upEv: MouseEvent) => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        setDragGuide(null);
        const finalW = Math.max(36, Math.min(820, Math.round(startW + (upEv.clientX - startX))));
        const prevMap = tableColWidthsRef.current;
        onUpdateTableColWidths({
          ...prevMap,
          [tKey]: { ...(prevMap[tKey] || {}), [colIdx]: finalW },
        });
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    } else if (hit.kind === 'row') {
      const startY = ev.clientY;
      const startH = layoutPrefsRef.current.rowHeightPx;

      const onMove = (moveEv: MouseEvent) => {
        const nextH = Math.max(19, Math.min(56, Math.round(startH + (moveEv.clientY - startY))));
        onChangeLayoutPrefs({ ...layoutPrefsRef.current, rowHeightPx: nextH });
        setDragGuide({ mode: 'row', pos: moveEv.clientY, label: `Row Ht: ${nextH} px` });
      };

      const onUp = () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        setDragGuide(null);
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    } else if (hit.kind === 'box') {
      const boxEl = hit.box;
      const tKey = boxEl.getAttribute('data-gd-flex-box') || `${activeTab}::box`;
      const startY = ev.clientY;
      const startH = Math.max(150, Math.round(hit.rect.height));
      boxEl.setAttribute('data-gd-flex-box-sized', '1');

      const onMove = (moveEv: MouseEvent) => {
        const nextH = Math.max(150, Math.min(920, Math.round(startH + (moveEv.clientY - startY))));
        boxEl.style.maxHeight = `${nextH}px`;
        boxEl.style.overflowY = 'auto';
        setDragGuide({ mode: 'box', pos: moveEv.clientY, label: `Table Box: ${nextH} px` });
      };

      const onUp = (upEv: MouseEvent) => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        setDragGuide(null);
        const finalH = Math.max(150, Math.min(920, Math.round(startH + (upEv.clientY - startY))));
        onUpdateTableBoxHeights({
          ...tableBoxHeightsRef.current,
          [tKey]: finalH,
        });
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    }
  };

  const handleSurfaceDoubleClick = (ev: React.MouseEvent<HTMLDivElement>) => {
    const hit = detectResizeTarget(ev);
    if (!hit) return;

    if (hit.kind === 'col') {
      const th = hit.cell;
      const tbl = th.closest('table') as HTMLTableElement | null;
      if (!tbl) return;
      const colIdx = th.cellIndex >= 0 ? th.cellIndex : 0;
      const tKey = computeUniversalTablePersistKey(tbl, activeTab);
      th.style.width = '';
      th.style.minWidth = '';
      th.removeAttribute('data-xl-resized');
      const prevMap = tableColWidthsRef.current;
      if (prevMap[tKey] && prevMap[tKey][colIdx] !== undefined) {
        const nextRec = { ...prevMap[tKey] };
        delete nextRec[colIdx];
        const nextMap = { ...prevMap };
        if (Object.keys(nextRec).length === 0) delete nextMap[tKey];
        else nextMap[tKey] = nextRec;
        onUpdateTableColWidths(nextMap);
      }
    } else if (hit.kind === 'box') {
      const boxEl = hit.box;
      const tKey = boxEl.getAttribute('data-gd-flex-box');
      boxEl.style.maxHeight = '';
      boxEl.style.overflowY = '';
      boxEl.removeAttribute('data-gd-flex-box-sized');
      if (tKey && tableBoxHeightsRef.current[tKey] !== undefined) {
        const nextMap = { ...tableBoxHeightsRef.current };
        delete nextMap[tKey];
        onUpdateTableBoxHeights(nextMap);
      }
    } else if (hit.kind === 'row') {
      onChangeLayoutPrefs({
        ...layoutPrefsRef.current,
        rowHeightPx: DEFAULT_EXCEL_SHEET_LAYOUT.rowHeightPx,
      });
    }
  };

  const applyCustomCssVars = excelMode || hasCustomRowStyle;

  return (
    <div
      ref={surfaceRef}
      onMouseMove={handleSurfaceMouseMove}
      onMouseDown={handleSurfaceMouseDown}
      onDoubleClick={handleSurfaceDoubleClick}
      data-gd-custom-flex={applyCustomCssVars ? '1' : '0'}
      style={
        applyCustomCssVars
          ? ({
              '--gd-xl-row-h': `${layoutPrefs.rowHeightPx}px`,
              '--gd-xl-cell-pad': `${layoutPrefs.colPaddingPx}px`,
              '--gd-xl-font-size': `${layoutPrefs.colFontPx}px`,
            } as React.CSSProperties)
          : undefined
      }
      className="gd-universal-grid-surface gd-excel-sheet-surface min-w-0 relative"
    >
      {dragGuide && dragGuide.mode === 'col' && (
        <div
          className="fixed inset-y-0 z-50 w-0.5 bg-[#217346] pointer-events-none"
          style={{ left: `${dragGuide.pos}px` }}
        >
          <span className="fixed top-28 translate-x-2 px-2 py-0.5 rounded-[2px] bg-[#217346] text-white font-mono-num text-[11px] font-bold shadow">
            Col Width: {dragGuide.label}
          </span>
        </div>
      )}
      {dragGuide && (dragGuide.mode === 'row' || dragGuide.mode === 'box') && (
        <div
          className={`fixed inset-x-0 z-50 h-0.5 pointer-events-none ${
            dragGuide.mode === 'box' ? 'bg-sky-600' : 'bg-[#217346]'
          }`}
          style={{ top: `${dragGuide.pos}px` }}
        >
          <span
            className={`fixed left-10 -translate-y-6 px-2 py-0.5 rounded-[2px] text-white font-mono-num text-[11px] font-bold shadow ${
              dragGuide.mode === 'box' ? 'bg-sky-700' : 'bg-[#217346]'
            }`}
          >
            {dragGuide.label}
          </span>
        </div>
      )}
      {children}

      {/* Per-Table "Adjust Size" Button & Inline Excel Width/Height/Row Stepper Bar on EVERY Table */}
      {tableSlots.map((slot) => {
        const tPref = perTablePrefs[slot.key] || {};
        const boxH =
          tableBoxHeights[slot.key] !== undefined
            ? tableBoxHeights[slot.key]
            : defaultBoxMaxHeightPx;
        const widthPct = tPref.widthPct ?? 100;
        const colScalePct = tPref.colScalePct ?? 100;
        const effRowH =
          tPref.rowHeightPx && tPref.rowHeightPx > 0
            ? tPref.rowHeightPx
            : layoutPrefs.rowHeightPx;
        const effFontPx =
          tPref.fontPx && tPref.fontPx > 0 ? tPref.fontPx : layoutPrefs.colFontPx;
        const customColCount = Object.keys(tableColWidths[slot.key] || {}).length;
        const hasAnyTweaks =
          widthPct !== 100 ||
          colScalePct !== 100 ||
          boxH > 0 ||
          Boolean(tPref.rowHeightPx) ||
          Boolean(tPref.fontPx) ||
          customColCount > 0;
        const isExpanded =
          expandedTables[slot.key] !== undefined ? expandedTables[slot.key] : excelMode;

        return createPortal(
          isExpanded ? (
            <div className="bg-[#f3f2f1] border border-[#bfbfbf] rounded-[2px] px-2 py-1 flex flex-wrap items-center justify-between gap-1.5 text-[11px] select-none">
              <div className="flex flex-wrap items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => toggleTableAdjustExpanded(slot.key)}
                  title="Collapse this table adjust bar"
                  className="font-bold text-[#145331] inline-flex items-center gap-1 px-1.5 py-0.5 rounded-[2px] bg-[#eaf4ee] hover:bg-[#d9eadf] border border-[#a6cdb6]"
                >
                  <SlidersHorizontal className="w-3 h-3 text-[#217346]" />
                  <span>Adjust Size</span>
                </button>

                {/* Table Width % */}
                <div className="inline-flex items-center gap-1 bg-white border border-[#d4d4d4] px-1.5 py-0.5 rounded-[2px]">
                  <span className="text-[#4b5563]">Table W:</span>
                  <button
                    type="button"
                    onClick={() =>
                      updateSingleTablePrefs(slot.key, {
                        widthPct: Math.max(70, widthPct - 10),
                      })
                    }
                    className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
                  >
                    ◀
                  </button>
                  <span className="font-mono-num font-bold text-[#145331] min-w-[36px] text-center">
                    {widthPct}%
                  </span>
                  <button
                    type="button"
                    onClick={() =>
                      updateSingleTablePrefs(slot.key, {
                        widthPct: Math.min(180, widthPct + 10),
                      })
                    }
                    className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
                  >
                    ▶
                  </button>
                </div>

                {/* Table Box Height */}
                <div className="inline-flex items-center gap-1 bg-white border border-[#d4d4d4] px-1.5 py-0.5 rounded-[2px]">
                  <span className="text-[#4b5563]">Table Ht:</span>
                  <button
                    type="button"
                    onClick={() => {
                      const next = boxH === 0 ? 320 : boxH <= 180 ? 0 : boxH - 40;
                      const nextMap = { ...tableBoxHeightsRef.current };
                      if (next === 0) delete nextMap[slot.key];
                      else nextMap[slot.key] = next;
                      onUpdateTableBoxHeights(nextMap);
                    }}
                    className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
                  >
                    −
                  </button>
                  <span className="font-mono-num font-bold text-[#145331] min-w-[40px] text-center">
                    {boxH > 0 ? `${boxH}px` : 'Auto'}
                  </span>
                  <button
                    type="button"
                    onClick={() => {
                      const next = boxH === 0 ? 360 : Math.min(880, boxH + 40);
                      onUpdateTableBoxHeights({
                        ...tableBoxHeightsRef.current,
                        [slot.key]: next,
                      });
                    }}
                    className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
                  >
                    +
                  </button>
                </div>

                {/* Column Width Scale % */}
                <div className="inline-flex items-center gap-1 bg-white border border-[#d4d4d4] px-1.5 py-0.5 rounded-[2px]">
                  <span className="text-[#4b5563]">Col W:</span>
                  <button
                    type="button"
                    onClick={() =>
                      updateSingleTablePrefs(slot.key, {
                        colScalePct: Math.max(70, colScalePct - 10),
                      })
                    }
                    className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
                  >
                    −
                  </button>
                  <span className="font-mono-num font-bold text-[#145331] min-w-[36px] text-center">
                    {colScalePct}%
                  </span>
                  <button
                    type="button"
                    onClick={() =>
                      updateSingleTablePrefs(slot.key, {
                        colScalePct: Math.min(180, colScalePct + 10),
                      })
                    }
                    className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
                  >
                    +
                  </button>
                </div>

                {/* Row Height */}
                <div className="inline-flex items-center gap-1 bg-white border border-[#d4d4d4] px-1.5 py-0.5 rounded-[2px]">
                  <span className="text-[#4b5563]">Row Ht:</span>
                  <button
                    type="button"
                    onClick={() =>
                      updateSingleTablePrefs(slot.key, {
                        rowHeightPx: Math.max(19, effRowH - 2),
                      })
                    }
                    className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
                  >
                    −
                  </button>
                  <span className="font-mono-num font-bold text-[#145331] min-w-[34px] text-center">
                    {effRowH}px
                  </span>
                  <button
                    type="button"
                    onClick={() =>
                      updateSingleTablePrefs(slot.key, {
                        rowHeightPx: Math.min(54, effRowH + 2),
                      })
                    }
                    className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
                  >
                    +
                  </button>
                </div>

                {/* Font Size */}
                <div className="inline-flex items-center gap-1 bg-white border border-[#d4d4d4] px-1.5 py-0.5 rounded-[2px]">
                  <span className="text-[#4b5563]">Text:</span>
                  <button
                    type="button"
                    onClick={() =>
                      updateSingleTablePrefs(slot.key, {
                        fontPx: Math.max(9.5, Number((effFontPx - 0.5).toFixed(1))),
                      })
                    }
                    className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
                  >
                    −
                  </button>
                  <span className="font-mono-num font-bold text-[#145331] min-w-[32px] text-center">
                    {effFontPx}
                  </span>
                  <button
                    type="button"
                    onClick={() =>
                      updateSingleTablePrefs(slot.key, {
                        fontPx: Math.min(15, Number((effFontPx + 0.5).toFixed(1))),
                      })
                    }
                    className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
                  >
                    +
                  </button>
                </div>
              </div>

              <div className="flex items-center gap-1.5">
                <span className="hidden xl:inline text-[10px] text-[#605e5c]">
                  Drag header/row/box border to resize
                </span>
                {hasAnyTweaks && (
                  <button
                    type="button"
                    onClick={() => handleResetSingleTable(slot.key)}
                    className="inline-flex items-center gap-1 px-2 py-0.5 bg-white hover:bg-[#eaf4ee] border border-[#bfbfbf] rounded-[2px] text-[10.5px] font-semibold text-[#1f2937]"
                  >
                    <RotateCcw className="w-2.5 h-2.5" />
                    Reset Size
                  </button>
                )}
              </div>
            </div>
          ) : (
            <div className="flex flex-wrap items-center justify-end gap-1.5 text-[11px]">
              {hasAnyTweaks && (
                <span className="px-1.5 py-0.5 bg-[#eaf4ee] border border-[#a6cdb6] text-[#145331] rounded-[2px] font-mono-num text-[10px] font-semibold">
                  {widthPct !== 100 ? `W:${widthPct}% ` : ''}
                  {boxH > 0 ? `Ht:${boxH}px ` : ''}
                  {colScalePct !== 100 ? `Col:${colScalePct}% ` : ''}
                  {tPref.rowHeightPx ? `Row:${tPref.rowHeightPx}px ` : ''}
                  {customColCount > 0 ? `${customColCount} cols` : ''}
                </span>
              )}
              {hasAnyTweaks && (
                <button
                  type="button"
                  onClick={() => handleResetSingleTable(slot.key)}
                  className="inline-flex items-center gap-1 px-2 py-0.5 bg-white hover:bg-amber-50 border border-slate-300 rounded-[4px] text-[10.5px] font-semibold text-slate-700"
                >
                  <RotateCcw className="w-3 h-3" />
                  Reset
                </button>
              )}
              <button
                type="button"
                onClick={() => toggleTableAdjustExpanded(slot.key)}
                title="Adjust Table Width, Height, Column Width & Row Size"
                className="inline-flex items-center gap-1 px-2.5 py-0.5 bg-white hover:bg-[#eaf4ee] border border-[#bfbfbf] text-[#1f2937] hover:text-[#145331] rounded-[4px] text-[11px] font-semibold shadow-2xs"
              >
                <SlidersHorizontal className="w-3 h-3 text-[#217346]" />
                <span>Adjust Size</span>
              </button>
            </div>
          ),
          slot.slotEl,
          slot.key
        );
      })}
    </div>
  );
});

interface StandardGridFlexToolbarProps {
  activeTabLabel: string;
  layoutPrefs: ExcelSheetLayoutPrefs;
  onChangeLayoutPrefs: (next: ExcelSheetLayoutPrefs) => void;
  defaultBoxMaxHeightPx: number;
  onChangeDefaultBoxMaxHeightPx: (px: number) => void;
  customCountForTab: number;
  onResetCurrentTab: () => void;
  onClose: () => void;
}

export const StandardGridFlexToolbar: React.FC<StandardGridFlexToolbarProps> = React.memo(({
  activeTabLabel,
  layoutPrefs,
  onChangeLayoutPrefs,
  defaultBoxMaxHeightPx,
  onChangeDefaultBoxMaxHeightPx,
  customCountForTab,
  onResetCurrentTab,
  onClose,
}) => {
  return (
    <div className="no-print bg-[#f3f2f1] border-b border-[#bfbfbf] px-3 lg:px-5 py-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-800">
      <div className="flex flex-wrap items-center gap-2">
        <span className="inline-flex items-center gap-1 font-bold text-[#145331]">
          <SlidersHorizontal className="w-3.5 h-3.5 text-[#217346]" />
          <span>Sheet &amp; Table Adjust ({activeTabLabel}):</span>
        </span>

        {/* Row Height */}
        <div className="inline-flex items-center gap-1 bg-white border border-[#d4d4d4] rounded-[2px] px-1.5 py-0.5">
          <MoveVertical className="w-3 h-3 text-[#217346]" />
          <span className="font-semibold text-[#4b5563]">Row Ht:</span>
          <button
            type="button"
            onClick={() =>
              onChangeLayoutPrefs({
                ...layoutPrefs,
                rowHeightPx: Math.max(19, layoutPrefs.rowHeightPx - 2),
              })
            }
            className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
          >
            −
          </button>
          <span className="font-mono-num font-bold text-[#145331] min-w-[34px] text-center">
            {layoutPrefs.rowHeightPx}px
          </span>
          <button
            type="button"
            onClick={() =>
              onChangeLayoutPrefs({
                ...layoutPrefs,
                rowHeightPx: Math.min(56, layoutPrefs.rowHeightPx + 2),
              })
            }
            className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
          >
            +
          </button>
        </div>

        {/* Column Padding */}
        <div className="inline-flex items-center gap-0.5 bg-white border border-[#d4d4d4] rounded-[2px] p-0.5">
          <MoveHorizontal className="w-3 h-3 text-[#217346] mx-1" />
          {[
            { label: 'Tight', pad: 4 },
            { label: 'Med', pad: 7 },
            { label: 'Wide', pad: 12 },
          ].map((p) => (
            <button
              key={p.label}
              type="button"
              onClick={() => onChangeLayoutPrefs({ ...layoutPrefs, colPaddingPx: p.pad })}
              className={`px-2 py-0.5 rounded-[1px] font-semibold ${
                layoutPrefs.colPaddingPx === p.pad
                  ? 'bg-[#217346] text-white'
                  : 'text-slate-600 hover:bg-[#eaf4ee]'
              }`}
            >
              {p.label}
            </button>
          ))}
        </div>

        {/* Text Size */}
        <div className="inline-flex items-center gap-0.5 bg-white border border-[#d4d4d4] rounded-[2px] p-0.5">
          <span className="font-semibold text-[#4b5563] px-1">Font:</span>
          {[
            { label: 'S', sz: 10.5 },
            { label: 'M', sz: 11.5 },
            { label: 'L', sz: 13 },
          ].map((f) => (
            <button
              key={f.label}
              type="button"
              onClick={() => onChangeLayoutPrefs({ ...layoutPrefs, colFontPx: f.sz })}
              className={`px-1.5 py-0.5 rounded-[1px] font-semibold ${
                Math.abs(layoutPrefs.colFontPx - f.sz) < 0.3
                  ? 'bg-[#217346] text-white'
                  : 'text-slate-600 hover:bg-[#eaf4ee]'
              }`}
            >
              {f.label}
            </button>
          ))}
        </div>

        {/* Table Scroll Box Max-Height */}
        <div className="inline-flex items-center gap-0.5 bg-white border border-[#d4d4d4] rounded-[2px] p-0.5">
          {defaultBoxMaxHeightPx > 0 ? (
            <Minimize2 className="w-3 h-3 text-[#217346] mx-1" />
          ) : (
            <Maximize2 className="w-3 h-3 text-[#217346] mx-1" />
          )}
          <span className="font-semibold text-[#4b5563] pr-1">Table Box:</span>
          {[
            { label: 'Auto', px: 0 },
            { label: '280px', px: 280 },
            { label: '420px', px: 420 },
            { label: '600px', px: 600 },
          ].map((b) => (
            <button
              key={b.label}
              type="button"
              onClick={() => onChangeDefaultBoxMaxHeightPx(b.px)}
              className={`px-1.5 py-0.5 rounded-[1px] font-semibold ${
                defaultBoxMaxHeightPx === b.px
                  ? 'bg-[#217346] text-white'
                  : 'text-slate-600 hover:bg-[#eaf4ee]'
              }`}
            >
              {b.label}
            </button>
          ))}
        </div>
      </div>

      <div className="flex items-center gap-2">
        <span className="hidden xl:inline text-[10.5px] text-[#605e5c]">
          Har table ke upar &quot;Adjust Size&quot; button bhi hai · Border drag = Resize
        </span>
        <button
          type="button"
          onClick={onResetCurrentTab}
          className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-semibold text-[#1f2937] bg-white hover:bg-[#eaf4ee] border border-[#bfbfbf] rounded-[2px]"
        >
          <RotateCcw className="w-3 h-3" />
          <span>Reset Sheet{customCountForTab > 0 ? ` (${customCountForTab})` : ''}</span>
        </button>
        <button
          type="button"
          onClick={onClose}
          title="Hide Table & Box Flex bar"
          className="p-1 text-slate-500 hover:text-slate-900 rounded hover:bg-[#e5e7eb]"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>
    </div>
  );
});
