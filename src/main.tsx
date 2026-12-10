import { createRoot } from 'react-dom/client';
import App from './App.tsx';
import { ErrorBoundary } from './components/ErrorBoundary.tsx';
import './index.css';

const OFFLINE_SEED_APPLIED_KEY = 'gaadidispatch_offline_applied_seed_id';

function hydrateOfflineSeedBeforeRender(): void {
  if (typeof document === 'undefined' || typeof window === 'undefined') return;
  try {
    const seedEl = document.getElementById('gd-offline-seed');
    if (!seedEl || !seedEl.textContent) return;
    const parsed = JSON.parse(seedEl.textContent) as {
      seedId?: string;
      includeData?: boolean;
      storage?: Record<string, string>;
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
      if (
        (key.startsWith('gaadidispatch_') || key.startsWith('gaadi_')) &&
        typeof value === 'string'
      ) {
        window.localStorage.setItem(key, value);
      }
    });
    if (seedId) {
      window.localStorage.setItem(OFFLINE_SEED_APPLIED_KEY, seedId);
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
}

createRoot(document.getElementById('root')!).render(
  <ErrorBoundary>
    <App />
  </ErrorBoundary>
);
