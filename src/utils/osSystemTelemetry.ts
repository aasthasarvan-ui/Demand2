import { useEffect, useState } from 'react';

export interface OsBatterySnapshot {
  supported: boolean;
  level: number | null; // 0..100
  charging: boolean;
  source: 'android' | 'web' | 'none';
}

const DEFAULT_BATTERY: OsBatterySnapshot = {
  supported: false,
  level: null,
  charging: false,
  source: 'none',
};

interface BatteryManagerLike extends EventTarget {
  level: number;
  charging: boolean;
  addEventListener: (
    type: 'levelchange' | 'chargingchange',
    listener: EventListenerOrEventListenerObject
  ) => void;
  removeEventListener: (
    type: 'levelchange' | 'chargingchange',
    listener: EventListenerOrEventListenerObject
  ) => void;
}

function readAndroidBridgeBattery(): OsBatterySnapshot | null {
  if (typeof window === 'undefined') return null;
  const getter = window.GaadiAndroidBridge?.getBatteryStatusJson;
  if (typeof getter !== 'function') return null;
  try {
    const raw = getter.call(window.GaadiAndroidBridge);
    if (!raw || typeof raw !== 'string') return null;
    const parsed = JSON.parse(raw) as { level?: unknown; charging?: unknown };
    const lvl = Number(parsed?.level);
    if (!Number.isFinite(lvl) || lvl < 0 || lvl > 100) return null;
    return {
      supported: true,
      level: Math.round(lvl),
      charging: Boolean(parsed?.charging),
      source: 'android',
    };
  } catch {
    return null;
  }
}

/**
 * Real-time system clock aligned strictly to second boundaries so minutes/seconds
 * change exactly with the OS clock, and resyncs immediately on tab wake/focus/pageshow.
 */
export function useOsSystemClock(active = true): Date {
  const [now, setNow] = useState<Date>(() => new Date());

  useEffect(() => {
    if (!active || typeof window === 'undefined') return;

    let timerId: number | null = null;
    let disposed = false;

    const clearTimer = () => {
      if (timerId !== null) {
        window.clearTimeout(timerId);
        timerId = null;
      }
    };

    const syncAndSchedule = () => {
      if (disposed) return;
      const current = new Date();
      setNow(current);
      const msUntilNextSecond = Math.max(50, 1000 - (current.getTime() % 1000) + 15);
      clearTimer();
      timerId = window.setTimeout(syncAndSchedule, msUntilNextSecond);
    };

    syncAndSchedule();

    const handleWake = () => {
      if (document.visibilityState === 'hidden') return;
      syncAndSchedule();
    };

    document.addEventListener('visibilitychange', handleWake);
    window.addEventListener('focus', handleWake);
    window.addEventListener('pageshow', handleWake);
    window.addEventListener('online', handleWake);

    return () => {
      disposed = true;
      clearTimer();
      document.removeEventListener('visibilitychange', handleWake);
      window.removeEventListener('focus', handleWake);
      window.removeEventListener('pageshow', handleWake);
      window.removeEventListener('online', handleWake);
    };
  }, [active]);

  return now;
}

/**
 * Live battery reader supporting:
 * 1. Capacitor Android APK native BatteryManager bridge (`GaadiAndroidBridge.getBatteryStatusJson`)
 * 2. Web Battery Status API (`navigator.getBattery()`) with real-time level/charging events
 * Returns `supported: false` cleanly when unavailable instead of faking `100%`.
 */
export function useOsSystemBattery(active = true): OsBatterySnapshot {
  const [battery, setBattery] = useState<OsBatterySnapshot>(() => {
    const nativeSnap = readAndroidBridgeBattery();
    return nativeSnap ?? DEFAULT_BATTERY;
  });

  useEffect(() => {
    if (!active || typeof window === 'undefined') return;

    let disposed = false;
    let webBattery: BatteryManagerLike | null = null;
    let pollTimer: number | null = null;

    const applySnapshot = (next: OsBatterySnapshot) => {
      if (disposed) return;
      setBattery((prev) =>
        prev.supported === next.supported &&
        prev.level === next.level &&
        prev.charging === next.charging &&
        prev.source === next.source
          ? prev
          : next
      );
    };

    const refreshFromNative = (): boolean => {
      const snap = readAndroidBridgeBattery();
      if (snap) {
        applySnapshot(snap);
        return true;
      }
      return false;
    };

    const hasNative = refreshFromNative();
    if (hasNative) {
      pollTimer = window.setInterval(() => {
        if (document.visibilityState !== 'hidden') {
          refreshFromNative();
        }
      }, 15000);
    }

    const handleWebChange = () => {
      if (!webBattery) return;
      // Prefer native Android bridge whenever available so readings match system bar exactly
      if (refreshFromNative()) return;
      const lvl = Math.round(Math.max(0, Math.min(100, webBattery.level * 100)));
      applySnapshot({
        supported: Number.isFinite(lvl),
        level: Number.isFinite(lvl) ? lvl : null,
        charging: Boolean(webBattery.charging),
        source: 'web',
      });
    };

    const nav = navigator as Navigator & { getBattery?: () => Promise<BatteryManagerLike> };
    if (!hasNative && typeof nav.getBattery === 'function') {
      nav
        .getBattery()
        .then((bm) => {
          if (disposed || !bm) return;
          webBattery = bm;
          handleWebChange();
          bm.addEventListener('levelchange', handleWebChange);
          bm.addEventListener('chargingchange', handleWebChange);
        })
        .catch(() => {
          // Browser blocked Battery Status API — keep supported: false
        });
    }

    const handleWake = () => {
      if (document.visibilityState === 'hidden') return;
      if (!refreshFromNative() && webBattery) {
        handleWebChange();
      }
    };

    document.addEventListener('visibilitychange', handleWake);
    window.addEventListener('focus', handleWake);
    window.addEventListener('pageshow', handleWake);

    return () => {
      disposed = true;
      if (pollTimer !== null) window.clearInterval(pollTimer);
      if (webBattery) {
        webBattery.removeEventListener('levelchange', handleWebChange);
        webBattery.removeEventListener('chargingchange', handleWebChange);
      }
      document.removeEventListener('visibilitychange', handleWake);
      window.removeEventListener('focus', handleWake);
      window.removeEventListener('pageshow', handleWake);
    };
  }, [active]);

  return battery;
}

/**
 * Online/Offline network status synced immediately on browser connectivity events.
 */
export function useOsNetworkOnline(): boolean {
  const [isOnline, setIsOnline] = useState<boolean>(() =>
    typeof navigator !== 'undefined' ? navigator.onLine : true
  );

  useEffect(() => {
    if (typeof window === 'undefined') return;
    const sync = () => setIsOnline(navigator.onLine);
    window.addEventListener('online', sync);
    window.addEventListener('offline', sync);
    window.addEventListener('focus', sync);
    return () => {
      window.removeEventListener('online', sync);
      window.removeEventListener('offline', sync);
      window.removeEventListener('focus', sync);
    };
  }, []);

  return isOnline;
}
