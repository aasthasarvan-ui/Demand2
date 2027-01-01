import React, { useEffect, useState } from 'react';
import { Download, FileCode2, RefreshCw, WifiOff, X } from 'lucide-react';
import { useRegisterSW } from 'virtual:pwa-register/react';

interface BeforeInstallPromptEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: 'accepted' | 'dismissed'; platform: string }>;
}

export function usePWAInstall() {
  const [deferredPrompt, setDeferredPrompt] = useState<BeforeInstallPromptEvent | null>(null);
  const [isInstalled, setIsInstalled] = useState(false);
  const [isIOS, setIsIOS] = useState(false);

  useEffect(() => {
    const isStandalone =
      window.matchMedia('(display-mode: standalone)').matches ||
      (window.navigator as unknown as { standalone?: boolean }).standalone === true;
    setIsInstalled(isStandalone);

    const userAgent = window.navigator.userAgent.toLowerCase();
    setIsIOS(/iphone|ipad|ipod/.test(userAgent));

    const handleBeforeInstallPrompt = (e: Event) => {
      e.preventDefault();
      setDeferredPrompt(e as BeforeInstallPromptEvent);
    };

    const handleAppInstalled = () => {
      setIsInstalled(true);
      setDeferredPrompt(null);
    };

    window.addEventListener('beforeinstallprompt', handleBeforeInstallPrompt);
    window.addEventListener('appinstalled', handleAppInstalled);

    return () => {
      window.removeEventListener('beforeinstallprompt', handleBeforeInstallPrompt);
      window.removeEventListener('appinstalled', handleAppInstalled);
    };
  }, []);

  const install = async () => {
    if (!deferredPrompt) return false;
    await deferredPrompt.prompt();
    const { outcome } = await deferredPrompt.userChoice;
    if (outcome === 'accepted') {
      setIsInstalled(true);
      setDeferredPrompt(null);
      return true;
    }
    return false;
  };

  return {
    isInstallable: !!deferredPrompt,
    isInstalled,
    isIOS,
    install,
  };
}

export function useOnlineStatus() {
  const [isOnline, setIsOnline] = useState(
    typeof navigator !== 'undefined' ? navigator.onLine : true
  );

  useEffect(() => {
    const handleOnline = () => setIsOnline(true);
    const handleOffline = () => setIsOnline(false);

    window.addEventListener('online', handleOnline);
    window.addEventListener('offline', handleOffline);

    return () => {
      window.removeEventListener('online', handleOnline);
      window.removeEventListener('offline', handleOffline);
    };
  }, []);

  return isOnline;
}

export async function checkServiceWorkerUpdateNow(): Promise<'updated' | 'checked' | 'unsupported'> {
  if (typeof navigator === 'undefined' || !('serviceWorker' in navigator)) {
    return 'unsupported';
  }
  try {
    const reg = await navigator.serviceWorker.getRegistration();
    if (!reg) return 'unsupported';
    await reg.update();
    if (reg.waiting) {
      reg.waiting.postMessage({ type: 'SKIP_WAITING' });
      return 'updated';
    }
    return 'checked';
  } catch {
    return 'unsupported';
  }
}

interface PWAInstallButtonProps {
  brandName?: string;
  compactOs?: boolean;
  onDownloadOfflineHtml?: (includeData: boolean) => void;
  onDownloadWindowsPortableKit?: (includeData: boolean) => void;
  onDownloadExeBuilderKit?: (includeData: boolean) => void;
}

export const PWAInstallButton: React.FC<PWAInstallButtonProps> = ({
  brandName = 'GaadiDispatch',
  compactOs = false,
  onDownloadOfflineHtml,
  onDownloadWindowsPortableKit,
  onDownloadExeBuilderKit,
}) => {
  const { isInstallable, isInstalled, isIOS, install } = usePWAInstall();
  const [showIOSGuide, setShowIOSGuide] = useState(false);
  const [showBrowserGuide, setShowBrowserGuide] = useState(false);

  const {
    needRefresh: [needRefresh],
    updateServiceWorker,
  } = useRegisterSW({
    onRegisteredSW(_swUrl, registration) {
      if (!registration) return;
      const checkUpdate = () => {
        if (typeof navigator !== 'undefined' && navigator.onLine === false) return;
        void registration.update().catch(() => {});
      };
      checkUpdate();
      if (typeof document !== 'undefined') {
        document.addEventListener('visibilitychange', () => {
          if (document.visibilityState === 'visible') checkUpdate();
        });
      }
      window.setInterval(checkUpdate, 5 * 60 * 1000);
    },
    onRegisterError() {
      // Service worker registration handled gracefully when unsupported
    },
  });

  if (needRefresh) {
    return (
      <button
        type="button"
        onClick={() => void updateServiceWorker(true)}
        className={`gd-action-btn no-print inline-flex items-center gap-1 ${
          compactOs ? 'px-2 py-0.5 text-[11px] rounded-full' : 'px-2.5 py-1.5 text-xs rounded-md'
        } font-semibold text-white bg-emerald-600 hover:bg-emerald-700 whitespace-nowrap animate-pulse`}
        title="New app version downloaded — tap to update now"
      >
        <RefreshCw className="w-3 h-3" />
        <span>Update</span>
      </button>
    );
  }

  if (isInstalled) {
    return null;
  }

  if (isInstallable) {
    return (
      <button
        type="button"
        onClick={() => void install()}
        className={`gd-action-btn no-print inline-flex items-center gap-1 ${
          compactOs ? 'px-2 py-0.5 text-[11px] rounded-full' : 'px-2.5 py-1.5 text-xs rounded-md'
        } font-semibold text-white bg-blue-600 hover:bg-blue-700 shadow-sm transition-colors whitespace-nowrap`}
        title={`Install ${brandName} on Android / Desktop`}
      >
        <Download className="w-3 h-3" />
        <span>Install</span>
      </button>
    );
  }

  if (compactOs) {
    return null;
  }

  if (isIOS) {
    return (
      <>
        <button
          type="button"
          onClick={() => setShowIOSGuide(true)}
          className="gd-action-btn no-print inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
        >
          <Download className="w-3.5 h-3.5 text-blue-700" />
          Install iOS
        </button>

        {showIOSGuide && (
          <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/50 p-4">
            <div className="w-full max-w-sm rounded-xl bg-white border border-slate-200 p-5 shadow-xl">
              <div className="flex items-center justify-between">
                <h3 className="text-sm font-semibold text-slate-900">
                  Install on iPhone / iPad
                </h3>
                <button
                  type="button"
                  onClick={() => setShowIOSGuide(false)}
                  className="p-1 text-slate-400 hover:text-slate-700"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
              <p className="mt-2.5 text-xs text-slate-600 leading-relaxed">
                1. Safari toolbar mein <strong>Share</strong> button tap karein.
                <br />
                2. Neeche scroll karke <strong>Add to Home Screen</strong> par tap karein.
              </p>
              <button
                type="button"
                onClick={() => setShowIOSGuide(false)}
                className="mt-4 w-full rounded-md bg-slate-900 py-2 text-xs font-semibold text-white hover:bg-slate-800"
              >
                Close
              </button>
            </div>
          </div>
        )}
      </>
    );
  }

  return (
    <>
      <button
        type="button"
        onClick={() => setShowBrowserGuide(true)}
        className="gd-action-btn no-print hidden xl:inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
        title="Install on Windows PC / Android for offline use"
      >
        <Download className="w-3.5 h-3.5 text-blue-700" />
        Offline App
      </button>

      {showBrowserGuide && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/50 p-4">
          <div className="w-full max-w-md rounded-xl bg-white border border-slate-200 p-5 shadow-xl space-y-3.5">
            <div className="flex items-center justify-between">
              <h3 className="text-sm font-semibold text-slate-900">
                Windows / Desktop Offline App &amp; HTML Copy
              </h3>
              <button
                type="button"
                onClick={() => setShowBrowserGuide(false)}
                className="p-1 text-slate-400 hover:text-slate-700"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              <strong>Option 1 (PWA Desktop App):</strong> Chrome ya Edge ke address bar ke right
              side mein <strong>Install {brandName}</strong> icon par click karein (ya Menu →{' '}
              <strong>Cast, save, and share → Install page as app</strong>).
            </p>
            {onDownloadOfflineHtml && (
              <div className="p-3 rounded-lg bg-sky-50 border border-sky-200 space-y-2">
                <div className="text-xs font-semibold text-sky-950 flex items-center gap-1.5">
                  <FileCode2 className="w-3.5 h-3.5 text-sky-700 shrink-0" />
                  Option 2: Exact Offline HTML File (.html) · Ctrl+Alt+O
                </div>
                <p className="text-[11px] text-sky-900/85 leading-relaxed">
                  Yeh app khud apni exact single-file <strong className="font-mono-num">.html</strong>{' '}
                  copy download karke dega — double-click karke bina internet kisi bhi PC browser me
                  chalayein.
                </p>
                <div className="flex flex-wrap items-center gap-2 pt-0.5">
                  <button
                    type="button"
                    onClick={() => {
                      setShowBrowserGuide(false);
                      onDownloadOfflineHtml(true);
                    }}
                    className="flex-1 inline-flex items-center justify-center gap-1.5 rounded-md bg-sky-700 hover:bg-sky-800 px-3 py-2 text-xs font-semibold text-white whitespace-nowrap"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Offline HTML (+ Data)
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setShowBrowserGuide(false);
                      onDownloadOfflineHtml(false);
                    }}
                    className="inline-flex items-center justify-center gap-1.5 rounded-md bg-white border border-sky-300 hover:bg-sky-100 px-3 py-2 text-xs font-medium text-sky-900 whitespace-nowrap"
                  >
                    <FileCode2 className="w-3.5 h-3.5 text-sky-700" />
                    Blank App
                  </button>
                </div>
              </div>
            )}
            {(onDownloadWindowsPortableKit || onDownloadExeBuilderKit) && (
              <div className="p-3 rounded-lg bg-indigo-50 border border-indigo-200 space-y-2">
                <div className="text-xs font-semibold text-indigo-950">
                  Option 3 &amp; 4: Windows Portable Kit &amp; .exe Builder (.zip)
                </div>
                <p className="text-[11px] text-indigo-900/85 leading-relaxed">
                  Local PC folder storage (<strong className="font-mono-num">GaadiDispatch_Data</strong>) aur dedicated desktop window ke liye:
                </p>
                <div className="flex flex-wrap items-center gap-2">
                  {onDownloadWindowsPortableKit && (
                    <button
                      type="button"
                      onClick={() => {
                        setShowBrowserGuide(false);
                        onDownloadWindowsPortableKit(true);
                      }}
                      className="flex-1 inline-flex items-center justify-center gap-1.5 rounded-md bg-indigo-700 hover:bg-indigo-800 px-3 py-2 text-xs font-semibold text-white whitespace-nowrap"
                    >
                      <Download className="w-3.5 h-3.5" />
                      Win Portable (.zip)
                    </button>
                  )}
                  {onDownloadExeBuilderKit && (
                    <button
                      type="button"
                      onClick={() => {
                        setShowBrowserGuide(false);
                        onDownloadExeBuilderKit(true);
                      }}
                      className="flex-1 inline-flex items-center justify-center gap-1.5 rounded-md bg-amber-700 hover:bg-amber-800 px-3 py-2 text-xs font-semibold text-white whitespace-nowrap"
                    >
                      <Download className="w-3.5 h-3.5" />
                      .exe Builder (.zip)
                    </button>
                  )}
                </div>
              </div>
            )}
            <button
              type="button"
              onClick={() => setShowBrowserGuide(false)}
              className="w-full rounded-md bg-slate-900 py-2 text-xs font-semibold text-white hover:bg-slate-800"
            >
              Close
            </button>
          </div>
        </div>
      )}
    </>
  );
};

export const OfflineIndicator: React.FC = () => {
  const isOnline = useOnlineStatus();

  if (isOnline) return null;

  return (
    <div className="no-print gd-offline-banner fixed bottom-4 left-4 z-50 flex items-center gap-2 rounded-lg bg-amber-600 px-3 py-1.5 text-xs font-semibold text-white shadow-lg border border-amber-400">
      <WifiOff className="w-3.5 h-3.5 shrink-0" />
      <span>Offline Mode — Local workspace cache active</span>
    </div>
  );
};
