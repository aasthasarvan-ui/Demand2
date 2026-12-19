const IDB_NAME = 'gaadidispatch_large_store_v1';
const IDB_STORE = 'kv_blobs';
const IDB_VERSION = 1;

let dbPromise: Promise<IDBDatabase | null> | null = null;

function openLargeStoreDb(): Promise<IDBDatabase | null> {
  if (typeof window === 'undefined' || typeof indexedDB === 'undefined') {
    return Promise.resolve(null);
  }
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve) => {
    try {
      const req = indexedDB.open(IDB_NAME, IDB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(IDB_STORE)) {
          db.createObjectStore(IDB_STORE);
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
  return dbPromise;
}

export async function idbGetJson<T>(key: string): Promise<T | null> {
  const db = await openLargeStoreDb();
  if (!db) return null;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const store = tx.objectStore(IDB_STORE);
      const req = store.get(key);
      req.onsuccess = () => {
        const raw = req.result;
        if (typeof raw === 'string') {
          try {
            resolve(JSON.parse(raw) as T);
          } catch {
            resolve(null);
          }
        } else if (raw !== undefined && raw !== null) {
          resolve(raw as T);
        } else {
          resolve(null);
        }
      };
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

export async function idbSetJson<T>(key: string, value: T): Promise<boolean> {
  const db = await openLargeStoreDb();
  if (!db) return false;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      const store = tx.objectStore(IDB_STORE);
      store.put(JSON.stringify(value), key);
      tx.oncomplete = () => resolve(true);
      tx.onerror = () => resolve(false);
    } catch {
      resolve(false);
    }
  });
}

export async function idbDeleteKey(key: string): Promise<boolean> {
  const db = await openLargeStoreDb();
  if (!db) return false;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      const store = tx.objectStore(IDB_STORE);
      store.delete(key);
      tx.oncomplete = () => resolve(true);
      tx.onerror = () => resolve(false);
    } catch {
      resolve(false);
    }
  });
}

export interface BrowserStorageHealth {
  localStorageUsedBytes: number;
  localStorageLimitBytes: number;
  localStoragePct: number;
  keyBreakdown: Array<{ key: string; bytes: number }>;
  indexedDbAvailable: boolean;
}

export function inspectBrowserStorageHealth(): BrowserStorageHealth {
  const keyBreakdown: Array<{ key: string; bytes: number }> = [];
  let totalBytes = 0;
  try {
    if (typeof window !== 'undefined' && typeof localStorage !== 'undefined') {
      for (let i = 0; i < localStorage.length; i += 1) {
        const k = localStorage.key(i) || '';
        if (!k.startsWith('gaadidispatch')) continue;
        const v = localStorage.getItem(k) || '';
        const bytes = (k.length + v.length) * 2;
        totalBytes += bytes;
        keyBreakdown.push({ key: k, bytes });
      }
    }
  } catch {
    // Ignore read failure
  }
  keyBreakdown.sort((a, b) => b.bytes - a.bytes);
  const limitBytes = 5 * 1024 * 1024;
  return {
    localStorageUsedBytes: totalBytes,
    localStorageLimitBytes: limitBytes,
    localStoragePct: Math.min(100, Math.round((totalBytes / limitBytes) * 100)),
    keyBreakdown: keyBreakdown.slice(0, 8),
    indexedDbAvailable: typeof indexedDB !== 'undefined',
  };
}
