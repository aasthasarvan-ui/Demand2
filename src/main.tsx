import { createRoot } from 'react-dom/client';
import App from './App.tsx';
import { SapVl01nDemoSandbox } from './components/SapVl01nDemoSandbox.tsx';
import { ErrorBoundary } from './components/ErrorBoundary.tsx';
import { idbSetJson } from './utils/localDbStorage';
import { installAndroidDownloadBridge } from './utils/androidDownloadBridge';
import './index.css';

installAndroidDownloadBridge();

const OFFLINE_SEED_APPLIED_KEY = 'gaadidispatch_offline_applied_seed_id';

function isAppSeedKey(key: string): boolean {
  if (!key || key === OFFLINE_SEED_APPLIED_KEY) return false;
  return (
    key.startsWith('gaadidispatch_') ||
    key.startsWith('gaadi_') ||
    key.startsWith('gd_')
  );
}

function hydrateOfflineSeedBeforeRender(): void {
  if (typeof document === 'undefined' || typeof window === 'undefined') return;
  try {
    const seedEl = document.getElementById('gd-offline-seed');
    if (!seedEl || !seedEl.textContent) return;
    const parsed = JSON.parse(seedEl.textContent) as {
      seedId?: string;
      includeData?: boolean;
      storage?: Record<string, string>;
      idb?: Record<string, unknown>;
    };
    if (!parsed || !parsed.includeData || !parsed.storage || typeof parsed.storage !== 'object') {
      return;
    }
    const seedId = String(parsed.seedId || '').trim();
    if (seedId) {
      const alreadyApplied = window.localStorage.getItem(OFFLINE_SEED_APPLIED_KEY);
      if (alreadyApplied === seedId) return;
    }
    Object.entries(parsed.storage).forEach(([key, value]) => {
      if (isAppSeedKey(key) && typeof value === 'string') {
        try {
          window.localStorage.setItem(key, value);
        } catch {
          // Never let a single large key quota error abort remaining settings hydration
        }
      }
    });
    if (parsed.idb && typeof parsed.idb === 'object') {
      Object.entries(parsed.idb).forEach(([idbKey, idbVal]) => {
        if (idbKey && idbVal !== undefined) {
          void idbSetJson(idbKey, idbVal);
        }
      });
    }
    if (seedId) {
      try {
        window.localStorage.setItem(OFFLINE_SEED_APPLIED_KEY, seedId);
      } catch {
        // Ignore quota error
      }
    }
  } catch {
    // Ignore malformed offline seed safely
  }
}

hydrateOfflineSeedBeforeRender();

if (import.meta.env.DEV && typeof window !== 'undefined' && 'serviceWorker' in navigator) {
  navigator.serviceWorker
    .getRegistrations()
    .then((regs) => {
      regs.forEach((reg) => {
        const scriptUrl = reg.active?.scriptURL || reg.waiting?.scriptURL || reg.installing?.scriptURL || '';
        if (scriptUrl.includes('dev-sw.js')) {
          void reg.unregister();
        }
      });
    })
    .catch(() => {});
  if ('caches' in window) {
    caches
      .keys()
      .then((keys) => Promise.all(keys.map((k) => caches.delete(k))))
      .catch(() => {});
  }
} else if (!import.meta.env.DEV && typeof window !== 'undefined' && 'serviceWorker' in navigator) {
  // When a newly published build activates its updated Service Worker, reload once so users
  // immediately see newly published features instead of staying on the old cached bundle.
  const hadControllerAtBoot = Boolean(navigator.serviceWorker.controller);
  let reloadingForSwUpdate = false;
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (!hadControllerAtBoot || reloadingForSwUpdate) return;
    try {
      const lastReload = Number(window.sessionStorage.getItem('gd_sw_auto_reloaded_at') || '0');
      if (Date.now() - lastReload < 15000) return;
      window.sessionStorage.setItem('gd_sw_auto_reloaded_at', String(Date.now()));
    } catch {
      // Ignore sessionStorage restrictions
    }
    reloadingForSwUpdate = true;
    window.location.reload();
  });
}

const isStandaloneSapVl01nDemo =
  typeof window !== 'undefined' &&
  new URLSearchParams(window.location.search).get('sap-vl01n-demo') === '1';

createRoot(document.getElementById('root')!).render(
  <ErrorBoundary>
    {isStandaloneSapVl01nDemo ? <SapVl01nDemoSandbox standalone /> : <App />}
  </ErrorBoundary>
);
