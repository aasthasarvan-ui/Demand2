import * as XLSX from 'xlsx';
import { loadSapColumnMapping } from './excelIO';

export type WatchMode = 'FG_ONLY' | 'PENDING_ONLY' | 'BILLING_ONLY' | 'BOTH';

export type WatchBackendKind =
  | 'electron'
  | 'browser_fsa'
  | 'unsupported_file_protocol'
  | 'unsupported_browser';

export type WatchDetectedFileType = 'fg_stock' | 'pending_orders' | 'billing_obd' | 'unknown';

export const CURRENT_WATCH_CONFIG_VERSION = 9;

export interface WatchFolderConfig {
  configVersion?: number;
  mode: WatchMode;
  electronFolderPath: string;
  folderLabel: string;
  fgKeywords: string;
  pendingKeywords: string;
  billingKeywords: string;
  skipExistingOnStart: boolean;
  pollIntervalSec: number;
  clearDaytimeReceiptsOnFgSync: boolean;
  smartTimestampFgReceiptSync: boolean;
  autoResetReceiptsOnMorningFirstFg: boolean;
  autoAdjustUndeductedPendingSync: boolean;
  autoSyncBillingObd: boolean;
  autoCreateDemandsFromWatchBilling: boolean;
  allowedPlantsCsv: string;
  allowedSlocsCsv: string;
  excludeBlockedPendingOrders: boolean;
  autoConvertMtToBags: boolean;
}

export interface WatchSyncLogEntry {
  id: string;
  atIso: string;
  fileName: string;
  detectedType: WatchDetectedFileType;
  status: 'imported' | 'skipped' | 'error';
  message: string;
}

export interface ScannedWatchEntry {
  name: string;
  size: number;
  mtimeMs: number;
  handle?: FileSystemFileHandleLike;
}

export interface FileSystemFileHandleLike {
  kind: 'file';
  name: string;
  getFile: () => Promise<File>;
}

export interface FileSystemDirectoryHandleLike {
  kind: 'directory';
  name: string;
  values: () => AsyncIterable<FileSystemFileHandleLike | { kind: 'directory'; name: string }>;
  queryPermission?: (opts?: { mode?: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
  requestPermission?: (opts?: { mode?: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
}

export interface ElectronWatchBridge {
  isElectron: boolean;
  platform?: string;
  pickWatchFolder?: () => Promise<{
    cancelled: boolean;
    folderPath?: string;
    folderName?: string;
    error?: string;
  }>;
  scanWatchFolder?: (folderPath: string) => Promise<{
    ok: boolean;
    folderPath?: string;
    files?: Array<{ name: string; size: number; mtimeMs: number }>;
    error?: string;
  }>;
  readWatchFile?: (
    folderPath: string,
    fileName: string
  ) => Promise<{
    ok: boolean;
    name?: string;
    size?: number;
    mtimeMs?: number;
    data?: Uint8Array;
    error?: string;
  }>;
  saveWatchBackup?: (
    folderPath: string,
    fileName: string,
    content: string
  ) => Promise<{
    ok: boolean;
    savedPath?: string;
    error?: string;
  }>;
}

declare global {
  interface Window {
    __GD_ELECTRON_RUNTIME__?: ElectronWatchBridge;
    showDirectoryPicker?: (options?: {
      id?: string;
      mode?: 'read' | 'readwrite';
      startIn?: 'desktop' | 'documents' | 'downloads';
    }) => Promise<FileSystemDirectoryHandleLike>;
  }
}

export const WATCH_CONFIG_STORAGE_KEY = 'gaadidispatch_watch_config_v1';
export const WATCH_PROCESSED_STORAGE_KEY = 'gaadidispatch_watch_processed_v1';
export const WATCH_LOGS_STORAGE_KEY = 'gaadidispatch_watch_logs_v1';

const WATCH_IDB_NAME = 'gaadidispatch_fs_watch_db';
const WATCH_IDB_STORE = 'handles';
const WATCH_IDB_KEY = 'sap_watch_dir_handle';

const ALLOWED_EXT_REGEX = /\.(xlsx|xls|xlsm|csv)$/i;
const STABILITY_WAIT_MS = 1500;

export type WatchProcessedKind =
  | 'fg_stock'
  | 'pending_orders'
  | 'billing_obd'
  | 'error'
  | 'superseded';

export type WatchProcessedRecord =
  | number
  | {
      ts: number;
      kind?: WatchProcessedKind;
      hash?: string;
      name?: string;
    };

export function getWatchProcessedTimestamp(rec: WatchProcessedRecord | undefined): number {
  if (typeof rec === 'number') return rec;
  if (rec && typeof rec === 'object' && typeof rec.ts === 'number') return rec.ts;
  return 0;
}

export function getWatchProcessedKind(
  rec: WatchProcessedRecord | undefined
): WatchProcessedKind | undefined {
  if (rec && typeof rec === 'object' && typeof rec.kind === 'string') {
    return rec.kind;
  }
  return undefined;
}

export function getWatchProcessedHash(rec: WatchProcessedRecord | undefined): string {
  if (rec && typeof rec === 'object' && typeof rec.hash === 'string') {
    return rec.hash;
  }
  return '';
}

export function getWatchProcessedName(rec: WatchProcessedRecord | undefined): string {
  if (rec && typeof rec === 'object' && typeof rec.name === 'string') {
    return rec.name;
  }
  return '';
}

export function computeFastContentHash(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  let h1 = 0x811c9dc5;
  let h2 = 0x811c9dc5 ^ bytes.length;
  const len = bytes.length;
  // Deterministic 2-lane FNV-1a mix across all bytes (sub-millisecond even for MB-scale Excel files)
  for (let i = 0; i < len; i++) {
    const b = bytes[i];
    h1 ^= b;
    h1 = Math.imul(h1, 0x01000193);
    if ((i & 3) === 0 || i === len - 1) {
      h2 ^= b + (i & 255);
      h2 = Math.imul(h2, 0x01000193);
    }
  }
  return `${len.toString(16)}_${(h1 >>> 0).toString(16)}_${(h2 >>> 0).toString(16)}`;
}

export function parseWhitelistCsv(csv?: string): string[] {
  return String(csv || '')
    .split(/[,;\n\s]+/)
    .map((x) => x.trim().toUpperCase())
    .filter(Boolean);
}

export function getDefaultWatchFolderConfig(): WatchFolderConfig {
  return {
    configVersion: CURRENT_WATCH_CONFIG_VERSION,
    mode: 'BOTH',
    electronFolderPath: '',
    folderLabel: '',
    fgKeywords: 'fg,stock,mb52,mmbe,inventory,unrestricted',
    pendingKeywords: 'pending,cleaned,va05,order,open_order,zsd',
    billingKeywords:
      'vl06,vl06o,vf05,billing,obd,delivery,invoice,punch,dispatch,despatch,register,sale_reg,sales_reg',
    skipExistingOnStart: false,
    pollIntervalSec: 4,
    clearDaytimeReceiptsOnFgSync: false,
    smartTimestampFgReceiptSync: true,
    autoResetReceiptsOnMorningFirstFg: true,
    autoAdjustUndeductedPendingSync: true,
    autoSyncBillingObd: true,
    autoCreateDemandsFromWatchBilling: false,
    allowedPlantsCsv: '',
    allowedSlocsCsv: '',
    excludeBlockedPendingOrders: false,
    autoConvertMtToBags: true,
  };
}

export function loadWatchFolderConfig(): WatchFolderConfig {
  const defaults = getDefaultWatchFolderConfig();
  try {
    const raw = localStorage.getItem(WATCH_CONFIG_STORAGE_KEY);
    if (!raw) return defaults;
    const parsed = JSON.parse(raw) as Partial<WatchFolderConfig>;
    // One-time migrations through v5/v6/v7/v8/v9
    const needsV5Migration = (parsed.configVersion || 0) < 5;
    const needsV6Migration = (parsed.configVersion || 0) < 6;
    const needsV8Migration = (parsed.configVersion || 0) < 8;
    const needsV9Migration = (parsed.configVersion || 0) < 9;
    const needsVersionSave = (parsed.configVersion || 0) < CURRENT_WATCH_CONFIG_VERSION;
    const migratedSkipExisting = needsV5Migration ? false : Boolean(parsed.skipExistingOnStart);
    const migratedMode: WatchMode =
      needsV6Migration && parsed.mode === 'FG_ONLY'
        ? 'BOTH'
        : parsed.mode === 'FG_ONLY' ||
          parsed.mode === 'PENDING_ONLY' ||
          parsed.mode === 'BILLING_ONLY' ||
          parsed.mode === 'BOTH'
        ? parsed.mode
        : defaults.mode;
    const migratedAutoAdjust = needsV6Migration
      ? true
      : parsed.autoAdjustUndeductedPendingSync ?? defaults.autoAdjustUndeductedPendingSync;
    let mergedBillingKeywords = (parsed.billingKeywords ?? defaults.billingKeywords).trim();
    if (needsV8Migration && mergedBillingKeywords) {
      const existingTokens = mergedBillingKeywords
        .split(/[,;\n]+/)
        .map((k) => k.trim().toLowerCase())
        .filter(Boolean);
      const existingSet = new Set(existingTokens);
      for (const extra of ['dispatch', 'despatch', 'register', 'sale_reg', 'sales_reg']) {
        if (!existingSet.has(extra)) {
          existingTokens.push(extra);
          existingSet.add(extra);
        }
      }
      mergedBillingKeywords = existingTokens.join(',');
    }
    const loaded: WatchFolderConfig = {
      ...defaults,
      ...parsed,
      configVersion: CURRENT_WATCH_CONFIG_VERSION,
      skipExistingOnStart: migratedSkipExisting,
      mode: migratedMode,
      billingKeywords: mergedBillingKeywords || defaults.billingKeywords,
      autoAdjustUndeductedPendingSync: migratedAutoAdjust,
      autoCreateDemandsFromWatchBilling: needsV9Migration
        ? false
        : parsed.autoCreateDemandsFromWatchBilling ?? defaults.autoCreateDemandsFromWatchBilling,
      pollIntervalSec: Math.min(30, Math.max(2, Number(parsed.pollIntervalSec) || 4)),
    };
    if (needsV5Migration) {
      saveWatchFolderConfig(loaded);
      clearProcessedWatchSignatures();
    } else if (needsVersionSave) {
      saveWatchFolderConfig(loaded);
    }
    return loaded;
  } catch {
    return defaults;
  }
}

export function saveWatchFolderConfig(cfg: WatchFolderConfig): void {
  try {
    localStorage.setItem(WATCH_CONFIG_STORAGE_KEY, JSON.stringify(cfg));
  } catch {
    // ignore storage quota errors
  }
}

export function loadProcessedWatchSignatures(): Record<string, WatchProcessedRecord> {
  try {
    const raw = localStorage.getItem(WATCH_PROCESSED_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, WatchProcessedRecord>;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

export function saveProcessedWatchSignatures(map: Record<string, WatchProcessedRecord>): void {
  try {
    const entries = Object.entries(map);
    const trimmed =
      entries.length > 500
        ? Object.fromEntries(
            entries
              .sort((a, b) => getWatchProcessedTimestamp(b[1]) - getWatchProcessedTimestamp(a[1]))
              .slice(0, 400)
          )
        : map;
    localStorage.setItem(WATCH_PROCESSED_STORAGE_KEY, JSON.stringify(trimmed));
  } catch {
    // ignore
  }
}

export function clearProcessedWatchSignatures(): void {
  try {
    localStorage.removeItem(WATCH_PROCESSED_STORAGE_KEY);
  } catch {
    // ignore
  }
}

export function clearProcessedWatchSignaturesByType(
  targetKind: 'fg_stock' | 'pending_orders' | 'billing_obd'
): void {
  try {
    const map = loadProcessedWatchSignatures();
    let changed = false;
    for (const [sig, rec] of Object.entries(map)) {
      const kind = getWatchProcessedKind(rec);
      if (kind === targetKind || kind === undefined) {
        delete map[sig];
        changed = true;
      }
    }
    if (changed) {
      saveProcessedWatchSignatures(map);
    }
  } catch {
    // ignore
  }
}

export function loadWatchSyncLogs(): WatchSyncLogEntry[] {
  try {
    const raw = localStorage.getItem(WATCH_LOGS_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as WatchSyncLogEntry[];
    return Array.isArray(parsed) ? parsed.slice(0, 30) : [];
  } catch {
    return [];
  }
}

export function saveWatchSyncLogs(logs: WatchSyncLogEntry[]): void {
  try {
    localStorage.setItem(WATCH_LOGS_STORAGE_KEY, JSON.stringify(logs.slice(0, 30)));
  } catch {
    // ignore
  }
}

export function buildWatchFileSignature(file: Pick<ScannedWatchEntry, 'name' | 'size' | 'mtimeMs'>): string {
  return `${file.name}::${file.size}::${Math.round(file.mtimeMs)}`;
}

export function detectWatchBackend(): WatchBackendKind {
  if (typeof window === 'undefined') return 'unsupported_browser';
  const electronBridge = window.__GD_ELECTRON_RUNTIME__;
  if (electronBridge?.isElectron && electronBridge.pickWatchFolder && electronBridge.scanWatchFolder) {
    return 'electron';
  }
  if (window.location.protocol === 'file:') {
    return 'unsupported_file_protocol';
  }
  if (typeof window.showDirectoryPicker === 'function') {
    return 'browser_fsa';
  }
  return 'unsupported_browser';
}

export function isAndroidMobileRuntime(): boolean {
  if (typeof window === 'undefined') return false;
  if ((window as unknown as { GaadiAndroidBridge?: unknown }).GaadiAndroidBridge) return true;
  return /Android/i.test(navigator.userAgent || '');
}

export function getSpreadsheetFileAccept(includeJson = false): string {
  if (isAndroidMobileRuntime()) {
    return '*/*';
  }
  return includeJson ? '.xlsx,.xls,.xlsm,.csv,.json,application/json' : '.xlsx,.xls,.xlsm,.csv';
}

export async function saveBrowserDirHandleToIdb(
  handle: FileSystemDirectoryHandleLike | null
): Promise<void> {
  if (typeof indexedDB === 'undefined') return;
  await new Promise<void>((resolve) => {
    try {
      const req = indexedDB.open(WATCH_IDB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(WATCH_IDB_STORE)) {
          db.createObjectStore(WATCH_IDB_STORE);
        }
      };
      req.onsuccess = () => {
        try {
          const db = req.result;
          const tx = db.transaction(WATCH_IDB_STORE, 'readwrite');
          const store = tx.objectStore(WATCH_IDB_STORE);
          if (handle) {
            store.put(handle, WATCH_IDB_KEY);
          } else {
            store.delete(WATCH_IDB_KEY);
          }
          tx.oncomplete = () => {
            db.close();
            resolve();
          };
          tx.onerror = () => {
            db.close();
            resolve();
          };
        } catch {
          resolve();
        }
      };
      req.onerror = () => resolve();
    } catch {
      resolve();
    }
  });
}

export async function loadBrowserDirHandleFromIdb(): Promise<FileSystemDirectoryHandleLike | null> {
  if (typeof indexedDB === 'undefined') return null;
  return new Promise((resolve) => {
    try {
      const req = indexedDB.open(WATCH_IDB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(WATCH_IDB_STORE)) {
          db.createObjectStore(WATCH_IDB_STORE);
        }
      };
      req.onsuccess = () => {
        try {
          const db = req.result;
          const tx = db.transaction(WATCH_IDB_STORE, 'readonly');
          const store = tx.objectStore(WATCH_IDB_STORE);
          const getReq = store.get(WATCH_IDB_KEY);
          getReq.onsuccess = () => {
            const val = (getReq.result as FileSystemDirectoryHandleLike | undefined) || null;
            db.close();
            resolve(val);
          };
          getReq.onerror = () => {
            db.close();
            resolve(null);
          };
        } catch {
          resolve(null);
        }
      };
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

export async function ensureBrowserDirPermission(
  handle: FileSystemDirectoryHandleLike,
  requestIfPrompt = true
): Promise<boolean> {
  try {
    if (handle.queryPermission) {
      const q = await handle.queryPermission({ mode: 'read' });
      if (q === 'granted') return true;
      if (q === 'denied') return false;
    }
    if (requestIfPrompt && handle.requestPermission) {
      const r = await handle.requestPermission({ mode: 'read' });
      return r === 'granted';
    }
    return false;
  } catch {
    return false;
  }
}

export async function scanElectronOrBrowserFolder(opts: {
  backend: WatchBackendKind;
  electronFolderPath: string;
  browserHandle: FileSystemDirectoryHandleLike | null;
}): Promise<{ ok: boolean; files: ScannedWatchEntry[]; error?: string }> {
  if (opts.backend === 'electron') {
    const bridge = window.__GD_ELECTRON_RUNTIME__;
    if (!bridge?.scanWatchFolder) {
      return { ok: false, files: [], error: 'Electron folder scanner unavailable.' };
    }
    if (!opts.electronFolderPath) {
      return { ok: false, files: [], error: 'No local folder selected yet.' };
    }
    const res = await bridge.scanWatchFolder(opts.electronFolderPath);
    if (!res.ok) {
      return { ok: false, files: [], error: res.error || 'Unable to scan selected folder.' };
    }
    const files: ScannedWatchEntry[] = (res.files || [])
      .filter((f) => ALLOWED_EXT_REGEX.test(f.name) && !f.name.startsWith('~$') && !f.name.startsWith('.'))
      .map((f) => ({ name: f.name, size: f.size, mtimeMs: f.mtimeMs }))
      .sort((a, b) => a.mtimeMs - b.mtimeMs);
    return { ok: true, files };
  }

  if (opts.backend === 'browser_fsa') {
    if (!opts.browserHandle) {
      return { ok: false, files: [], error: 'No browser folder selected yet.' };
    }
    const permitted = await ensureBrowserDirPermission(opts.browserHandle, false);
    if (!permitted) {
      return { ok: false, files: [], error: 'PERMISSION_NEEDED' };
    }
    const files: ScannedWatchEntry[] = [];
    for await (const entry of opts.browserHandle.values()) {
      if (entry.kind !== 'file') continue;
      const name = entry.name || '';
      if (!name || name.startsWith('.') || name.startsWith('~$')) continue;
      if (!ALLOWED_EXT_REGEX.test(name)) continue;
      try {
        const f = await entry.getFile();
        if (f.size <= 0) continue;
        files.push({
          name,
          size: f.size,
          mtimeMs: Math.round(f.lastModified),
          handle: entry,
        });
      } catch {
        // File might still be locked while SAP/Excel saves it
      }
    }
    files.sort((a, b) => a.mtimeMs - b.mtimeMs);
    return { ok: true, files };
  }

  return { ok: false, files: [], error: 'Watch Folder is not supported in this runtime.' };
}

export async function readWatchedEntryAsFile(opts: {
  backend: WatchBackendKind;
  electronFolderPath: string;
  entry: ScannedWatchEntry;
}): Promise<File> {
  if (opts.backend === 'electron') {
    const bridge = window.__GD_ELECTRON_RUNTIME__;
    if (!bridge?.readWatchFile) {
      throw new Error('Electron file reader unavailable.');
    }
    const res = await bridge.readWatchFile(opts.electronFolderPath, opts.entry.name);
    if (!res.ok || !res.data) {
      throw new Error(res.error || `Failed to read "${opts.entry.name}" from disk.`);
    }
    const bytes = res.data instanceof Uint8Array ? res.data : new Uint8Array(res.data);
    const copy = new Uint8Array(bytes.byteLength);
    copy.set(bytes);
    return new File([copy.buffer], opts.entry.name, {
      lastModified: opts.entry.mtimeMs,
    });
  }

  if (opts.entry.handle) {
    return opts.entry.handle.getFile();
  }

  throw new Error(`Unable to read "${opts.entry.name}".`);
}

function parseKeywords(csv?: string): string[] {
  return String(csv || '')
    .split(',')
    .map((k) => k.trim().toLowerCase())
    .filter(Boolean);
}

function normalizeHeaderCell(v: unknown): string {
  return String(v || '')
    .replace(/[\uFEFF\u200B-\u200D]/g, '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .replace(/[.:#]+$/g, '')
    .trim()
    .toLowerCase();
}

export async function classifyWatchedSpreadsheet(
  file: File,
  cfg: WatchFolderConfig,
  preloadedBuffer?: ArrayBuffer
): Promise<WatchDetectedFileType> {
  const lowerName = file.name.toLowerCase();
  const fgKeys = parseKeywords(cfg.fgKeywords);
  const pendingKeys = parseKeywords(cfg.pendingKeywords);
  const billingKeys = parseKeywords(cfg.billingKeywords);
  const nameMatchesFg = fgKeys.some((k) => lowerName.includes(k));
  const nameMatchesPending = pendingKeys.some((k) => lowerName.includes(k));
  const nameMatchesBilling = billingKeys.some((k) => lowerName.includes(k));

  // Verify actual column headers inside sheet so we never mis-route a file
  try {
    const buf = preloadedBuffer || (await file.arrayBuffer());
    const wb = XLSX.read(buf, { type: 'array', sheetRows: 48 });
    const customMap = loadSapColumnMapping();
    const fgSheetName =
      wb.SheetNames.find((n) => {
        const l = n.toLowerCase();
        return l.includes('fg') || l.includes('mb52') || l.includes('mmbe') || l.includes('stock');
      }) || wb.SheetNames[0];
    const primarySheetName =
      wb.SheetNames.find((n) => n.toLowerCase().replace(/[^a-z0-9]/g, '') === 'cleaneddata') ||
      wb.SheetNames[0];

    const inspectSheet = (sheetName: string | undefined) => {
      if (!sheetName) return { looksFg: false, looksPending: false, looksBilling: false };
      const sheet = wb.Sheets[sheetName];
      if (!sheet) return { looksFg: false, looksPending: false, looksBilling: false };
      const grid = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
      let looksFg = false;
      let looksPending = false;
      let looksBilling = false;
      const customDr = normalizeHeaderCell(customMap.drCode || '');
      const customQty = normalizeHeaderCell(customMap.openQuantity || '');
      const customSo = normalizeHeaderCell(customMap.salesOrder || '');
      const customMat = normalizeHeaderCell(customMap.productCode || '');
      const customBillObd = normalizeHeaderCell(customMap.billingObd || '');
      const customBillQty = normalizeHeaderCell(customMap.billingQty || '');
      const customBillVeh = normalizeHeaderCell(customMap.billingVeh || '');

      for (let r = 0; r < Math.min(45, grid.length); r++) {
        const hdrs = (grid[r] as unknown[]).map(normalizeHeaderCell);
        if (hdrs.filter(Boolean).length < 2) continue;

        const hasMat = hdrs.some((h) =>
          [
            'material code',
            'material number',
            'material no',
            'material id',
            'mat. code',
            'mat code',
            'matl',
            'material',
            'fg material',
            'fg code',
            'product code',
            'product id',
            'product',
            'sku code',
            'sku id',
            'sku',
            'item code',
            'item no',
            'grade',
            'variety',
            'matnr',
            ...(customMat ? [customMat] : []),
          ].some((c) => h === c || (c.length >= 4 && h.includes(c)))
        );

        const isNonStockValueCol = (h: string) => {
          const isValuatedUnrestr =
            h.includes('valuated unrestr') ||
            (h.includes('val.') && h.includes('unrest')) ||
            (h.includes('val ') && h.includes('unrest'));
          if (isValuatedUnrestr && !h.includes('value') && !h.includes('currency')) return false;
          return (
            h.includes('blocked') ||
            h.includes('quality') ||
            h.includes('insp') ||
            h.includes('transit') ||
            h.includes('value') ||
            h.includes('total val') ||
            h.includes('stock val') ||
            h.includes('amount') ||
            h.includes('currency')
          );
        };

        const hasStrictFgStock = hdrs.some(
          (h) =>
            !isNonStockValueCol(h) &&
            [
              'current fg stock',
              'fg stock',
              'unrestricted stock',
              'unrestricted-use',
              'unrestricted use',
              'unrestr.-use',
              'unrestr. use',
              'unrestr. stock',
              'unrest. use',
              'unrestricted',
              'unrestr',
              'total stock',
              'available stock',
              'available qty',
              'closing stock',
              'closing balance',
              'opening stock',
              'opening balance',
              'current stock',
              'physical stock',
              'godown stock',
              'free stock',
              'sellable stock',
              'net stock',
              'on-hand',
              'on hand',
              'stock in hand',
              'stock (bags)',
              'stock (mt)',
              'stock quantity',
              'stock qty',
              'labst',
              'clabs',
            ].some((c) => h.includes(c))
        );

        const hasFgQty =
          hasStrictFgStock ||
          hdrs.some((h) => h === 'stock' || h === 'quantity' || h === 'qty' || h === 'bags' || h === 'soh');

        const hasDr = hdrs.some((h) =>
          [
            'sold-to party',
            'sold to party',
            'sold-to pt',
            'sold to pt',
            'dr code',
            'sold-to',
            'sold to',
            'party code',
            'party id',
            'party name',
            'party',
            'customer code',
            'customer id',
            'customer no',
            'customer number',
            'customer',
            'dealer code',
            'dealer',
            'consignee',
            'buyer',
            'distributor code',
            'receiving plant',
            'ship-to party',
            'kunag',
            'kunnr',
            ...(customDr ? [customDr] : []),
          ].some((c) => h === c || h.includes(c))
        );

        const hasStrictOpenQty = hdrs.some((h) =>
          [
            'open quantity',
            'open qty',
            'open delivery qty',
            'open deliv. qty',
            'open deliv qty',
            'pending qty',
            'pending quantity',
            'pending order qty',
            'pending order quantity',
            'still to be delivered',
            'open order qty',
            'open bags',
            'pending bags',
            'omeng',
            ...(customQty ? [customQty] : []),
          ].some((c) => h.includes(c) && !h.includes('amount') && !h.includes('value'))
        );

        const hasPendingQty =
          hasStrictOpenQty ||
          hdrs.some(
            (h) =>
              (
                [
                  'balance qty',
                  'balance quantity',
                  'bal qty',
                  'bal. qty',
                  'order quantity',
                  'order qty',
                  'confirmed qty',
                  'confirmed quantity',
                  'remaining qty',
                  'remaining quantity',
                  'total bags',
                  'kwmeng',
                ].some((c) => h.includes(c)) ||
                h === 'quantity' ||
                h === 'qty' ||
                h === 'bags'
              ) &&
              !h.includes('amount') &&
              !h.includes('value')
          );

        const hasSo = hdrs.some((h) =>
          [
            'sales order',
            'sales document',
            'sale order',
            'purchasing document',
            'order no',
            'order number',
            'document no',
            ...(customSo ? [customSo] : []),
          ].some((c) => h === c || h.includes(c)) ||
          h === 'so' ||
          h === 'so no'
        );

        // Exclude Pending-Order / date / amount columns so Pending Order files NEVER misclassify as billing_obd.
        const isPendingDeliveryMetaCol = (h: string) =>
          h.includes('delivery block') ||
          h.includes('deliv. block') ||
          h.includes('del. block') ||
          h.includes('delivery blk') ||
          h.includes('delivery date') ||
          h.includes('deliv. date') ||
          h.includes('delivery priority') ||
          h.includes('open delivery') ||
          h.includes('open deliv') ||
          h.includes('delivery creation') ||
          h.includes('challan date') ||
          h.includes('bill date') ||
          h.includes('billing date') ||
          h.includes('invoice date') ||
          h.includes('amount') ||
          /\bamt\b/.test(h);

        const hasObdOrBilling = hdrs.some(
          (h) =>
            !isPendingDeliveryMetaCol(h) &&
            (h === 'delivery' ||
              h === 'deliv' ||
              h === 'obd' ||
              h === 'vbeln' ||
              h === 'bill' ||
              h === 'challan' ||
              h === 'invoice' ||
              [
                'outbound delivery',
                'delivery document',
                'sap obd',
                'obd no',
                'billing document',
                'billing doc',
                'billing no',
                'billing number',
                'bill doc',
                'bill no',
                'invoice no',
                'invoice number',
                'inv no',
                'inv. no',
                'tax invoice',
                'dispatch doc',
                'despatch doc',
                'dispatch no',
                'despatch no',
                'desp no',
                'challan no',
                'lr no',
                'do no',
                'waybill',
                'slip no',
                ...(customBillObd ? [customBillObd] : []),
              ].some((c) => h === c || h.includes(c)))
        );

        const hasVehCol = hdrs.some((h) =>
          [
            'vehicle',
            'vechicle',
            'truck',
            'lorry',
            'gaadi',
            'reg no',
            'registration',
            ...(customBillVeh ? [customBillVeh] : []),
          ].some((c) => h.includes(c))
        );

        const hasRefDocOrSo = hdrs.some((h) =>
          [
            'sales order',
            'sales document',
            'sale order',
            'reference document',
            'ref. document',
            'ref. doc',
            'preceding doc',
            'originating doc',
            'order ref',
            'ord ref',
            'so ref',
            'order no',
            'order number',
            'so no',
            'so number',
            'vgbel',
          ].some((c) => h === c || h.includes(c))
        );

        const hasExplicitDispatchOrBillingQty = hdrs.some((h) =>
          [
            'billed qty',
            'billed quantity',
            'billing qty',
            'billing quantity',
            'invoiced qty',
            'invoiced quantity',
            'invoice qty',
            'fkimg',
            'despatch qty',
            'despatched qty',
            'despatch quantity',
            'dispatch qty',
            'dispatched qty',
            'dispatch quantity',
            'desp qty',
            'desp wt',
            'despatch wt',
            'dispatch wt',
            'billed wt',
            'actual gi',
            'act gi',
            'actual delivery',
            'deliv qty',
            'delivery qty',
            'lfimg',
            'net wt',
            'net weight',
            ...(customBillQty ? [customBillQty] : []),
          ].some((c) => h.includes(c))
        );

        if (
          !hasStrictOpenQty &&
          !hasStrictFgStock &&
          ((hasObdOrBilling && (hasRefDocOrSo || hasDr || hasMat || hasVehCol || hasExplicitDispatchOrBillingQty)) ||
            (nameMatchesBilling && (hasVehCol || hasExplicitDispatchOrBillingQty || hasDr)))
        ) {
          looksBilling = true;
        }
        if ((hasDr && (hasPendingQty || hasSo)) && !looksBilling) {
          looksPending = true;
        }
        if (
          hasMat &&
          hasFgQty &&
          !hasStrictOpenQty &&
          (hasStrictFgStock || (!hasDr && !hasSo && !hasObdOrBilling))
        ) {
          looksFg = true;
        }
      }
      return { looksFg, looksPending, looksBilling };
    };

    const pInfo = inspectSheet(primarySheetName);
    const fInfo =
      fgSheetName && fgSheetName !== primarySheetName ? inspectSheet(fgSheetName) : pInfo;

    if (pInfo.looksBilling && !pInfo.looksPending && !fInfo.looksFg) return 'billing_obd';
    if (pInfo.looksPending && !fInfo.looksFg && !pInfo.looksBilling) return 'pending_orders';
    if (fInfo.looksFg && !pInfo.looksPending && !pInfo.looksBilling) return 'fg_stock';
    if (pInfo.looksBilling && (nameMatchesBilling || !nameMatchesPending)) return 'billing_obd';
    if (pInfo.looksPending && fInfo.looksFg) {
      if (nameMatchesFg && !nameMatchesPending) return 'fg_stock';
      return 'pending_orders';
    }
    if (!pInfo.looksPending && !pInfo.looksBilling && !fInfo.looksFg) {
      for (const sName of wb.SheetNames.slice(0, 5)) {
        if (sName === primarySheetName || sName === fgSheetName) continue;
        const extra = inspectSheet(sName);
        if (extra.looksBilling && !extra.looksPending && !extra.looksFg) return 'billing_obd';
        if (extra.looksPending && !extra.looksFg && !extra.looksBilling) return 'pending_orders';
        if (extra.looksFg && !extra.looksPending && !extra.looksBilling) return 'fg_stock';
      }
    }
  } catch {
    // Fallback to filename hints if fast header peek fails
  }

  if (nameMatchesBilling && !nameMatchesPending && !nameMatchesFg) return 'billing_obd';
  if (nameMatchesPending && !nameMatchesFg) return 'pending_orders';
  if (nameMatchesFg && !nameMatchesPending) return 'fg_stock';
  return 'unknown';
}

export function isWatchFileStable(
  entry: ScannedWatchEntry,
  nowMs = Date.now(),
  firstSeenAtMs?: number
): boolean {
  // Ignore files modified within the last 1.5s so SAP / Excel finish flushing bytes.
  // Also tolerate shared-drive / OneDrive clock skew when observed unchanged for >= 1.5s.
  if (nowMs - entry.mtimeMs >= STABILITY_WAIT_MS) return true;
  if (firstSeenAtMs !== undefined && nowMs - firstSeenAtMs >= STABILITY_WAIT_MS) return true;
  return false;
}

export function filterEntriesMatchingModeKeywords(
  entries: ScannedWatchEntry[],
  cfg: WatchFolderConfig
): ScannedWatchEntry[] {
  const fgKeys = parseKeywords(cfg.fgKeywords);
  const pendingKeys = parseKeywords(cfg.pendingKeywords);
  const billingKeys = parseKeywords(cfg.billingKeywords);
  const isDefaultSapExportName = (lowerName: string) => /^export(\b|[\s_(.-])/i.test(lowerName);
  return entries.filter((e) => {
    const lower = e.name.toLowerCase();
    if (isDefaultSapExportName(lower)) return true;
    const isFg = fgKeys.some((k) => lower.includes(k));
    const isPending = pendingKeys.some((k) => lower.includes(k));
    const isBilling = billingKeys.some((k) => lower.includes(k));

    // Neutral filenames (not matching any specific category keyword) pass through
    // so classifyWatchedSpreadsheet can detect them reliably from actual column headers.
    const isNeutralFilename = !isFg && !isPending && !isBilling;
    if (isNeutralFilename) return true;

    if (cfg.mode === 'FG_ONLY') {
      return isFg || fgKeys.length === 0;
    }
    if (cfg.mode === 'PENDING_ONLY') {
      return isPending || pendingKeys.length === 0;
    }
    if (cfg.mode === 'BILLING_ONLY') {
      return isBilling || billingKeys.length === 0;
    }
    // BOTH mode: skip billing-keyword files only when autoSyncBillingObd is OFF
    if (!cfg.autoSyncBillingObd && isBilling && !isFg && !isPending) {
      return false;
    }
    return true;
  });
}
