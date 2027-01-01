// Native Android WebView bridge for Demand PDF, Excel (.xlsx/.csv), JSON, Share, External Links, Back & Print
// Runs safely as a no-op on normal Desktop/Mobile browsers and activates inside Capacitor APK when window.GaadiAndroidBridge exists.

interface GaadiAndroidBridgeApi {
  saveBase64File?: (fileName: string, mimeType: string, base64Data: string) => string;
  shareBase64File?: (fileName: string, mimeType: string, base64Data: string, text?: string) => boolean;
  openLastSavedFile?: () => boolean;
  openExternalUrl?: (url: string) => boolean;
  requestCameraPermission?: () => void;
  printCurrentPage?: () => void;
  getBatteryStatusJson?: () => string;
}

declare global {
  interface Window {
    GaadiAndroidBridge?: GaadiAndroidBridgeApi;
    __GD_ANDROID_BRIDGE_INSTALLED__?: boolean;
    __gdHandleAndroidBack?: () => 'handled' | 'none';
    __gdHandleAppAndroidBack?: () => boolean;
    __gdHandleOsAndroidBack?: () => boolean;
    saveAs?: (data: Blob | string, filename?: string) => void;
  }
}

const MAX_TRACKED_BLOBS = 120;
const trackedBlobMap = new Map<string, Blob>();
let bridgeBannerTimer: number | null = null;

function inferMimeType(fileName: string, fallbackType?: string): string {
  if (fallbackType && fallbackType.trim() && fallbackType !== 'application/octet-stream') {
    return fallbackType;
  }
  const lower = String(fileName || '').toLowerCase();
  if (lower.endsWith('.pdf')) return 'application/pdf';
  if (lower.endsWith('.xlsx')) {
    return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  }
  if (lower.endsWith('.xls')) return 'application/vnd.ms-excel';
  if (lower.endsWith('.csv')) return 'text/csv';
  if (lower.endsWith('.json')) return 'application/json';
  if (lower.endsWith('.html') || lower.endsWith('.htm')) return 'text/html';
  if (lower.endsWith('.zip')) return 'application/zip';
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  return 'application/octet-stream';
}

function isExternalIntentUrl(url: string): boolean {
  const s = String(url || '').trim().toLowerCase();
  return (
    s.startsWith('https://wa.me/') ||
    s.startsWith('http://wa.me/') ||
    s.startsWith('whatsapp://') ||
    s.startsWith('tel:') ||
    s.startsWith('mailto:') ||
    s.startsWith('sms:')
  );
}

function showAndroidSavedBanner(savedLocation: string, isError = false): void {
  if (typeof document === 'undefined' || !document.body) return;
  try {
    const existing = document.getElementById('gd-android-save-banner');
    if (existing) existing.remove();
    if (bridgeBannerTimer !== null) {
      window.clearTimeout(bridgeBannerTimer);
      bridgeBannerTimer = null;
    }

    const wrap = document.createElement('div');
    wrap.id = 'gd-android-save-banner';
    wrap.style.position = 'fixed';
    wrap.style.left = '12px';
    wrap.style.right = '12px';
    wrap.style.bottom = '16px';
    wrap.style.zIndex = '999999';
    wrap.style.background = isError ? '#991b1b' : '#065f46';
    wrap.style.color = '#ffffff';
    wrap.style.padding = '10px 14px';
    wrap.style.borderRadius = '10px';
    wrap.style.boxShadow = '0 10px 25px rgba(0,0,0,0.28)';
    wrap.style.display = 'flex';
    wrap.style.alignItems = 'center';
    wrap.style.justifyContent = 'space-between';
    wrap.style.gap = '10px';
    wrap.style.fontSize = '12px';
    wrap.style.fontFamily = 'system-ui, -apple-system, sans-serif';

    const text = document.createElement('div');
    text.style.flex = '1';
    text.style.minWidth = '0';
    text.style.wordBreak = 'break-word';
    text.textContent = isError
      ? `Download error: ${savedLocation}`
      : `Saved in Phone: ${savedLocation}`;
    wrap.appendChild(text);

    if (!isError && window.GaadiAndroidBridge?.openLastSavedFile) {
      const openBtn = document.createElement('button');
      openBtn.type = 'button';
      openBtn.textContent = 'Open';
      openBtn.style.background = '#ffffff';
      openBtn.style.color = '#065f46';
      openBtn.style.border = 'none';
      openBtn.style.borderRadius = '6px';
      openBtn.style.padding = '6px 12px';
      openBtn.style.fontWeight = '700';
      openBtn.style.fontSize = '12px';
      openBtn.style.flexShrink = '0';
      openBtn.addEventListener('click', () => {
        try {
          window.GaadiAndroidBridge?.openLastSavedFile?.();
        } catch {
          // ignore
        }
      });
      wrap.appendChild(openBtn);
    }

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.textContent = '✕';
    closeBtn.style.background = 'transparent';
    closeBtn.style.color = '#ffffff';
    closeBtn.style.border = 'none';
    closeBtn.style.fontSize = '14px';
    closeBtn.style.padding = '2px 6px';
    closeBtn.style.flexShrink = '0';
    closeBtn.addEventListener('click', () => wrap.remove());
    wrap.appendChild(closeBtn);

    document.body.appendChild(wrap);
    bridgeBannerTimer = window.setTimeout(() => {
      wrap.remove();
    }, 6500);
  } catch {
    // ignore DOM banner errors
  }
}

function blobToBase64(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onloadend = () => {
      const res = typeof reader.result === 'string' ? reader.result : '';
      const commaIdx = res.indexOf(',');
      if (commaIdx >= 0) {
        resolve(res.slice(commaIdx + 1));
      } else {
        reject(new Error('Failed to encode file data.'));
      }
    };
    reader.onerror = () => reject(reader.error || new Error('FileReader error'));
    reader.readAsDataURL(blob);
  });
}

async function saveBlobDirectlyOnAndroid(
  blob: Blob,
  downloadName: string,
  autoOpen = false
): Promise<boolean> {
  const bridge = window.GaadiAndroidBridge;
  if (!bridge || typeof bridge.saveBase64File !== 'function') return false;
  const cleanName = String(downloadName || '').trim() || `GaadiDispatch_${Date.now()}.bin`;
  try {
    const mime = inferMimeType(cleanName, blob.type);
    const base64 = await blobToBase64(blob);
    const result = bridge.saveBase64File(cleanName, mime, base64);
    if (result && result.startsWith('ERROR:')) {
      showAndroidSavedBanner(result.slice(6), true);
    } else {
      showAndroidSavedBanner(result || `Download/GaadiDispatch/${cleanName}`);
      if (autoOpen && bridge.openLastSavedFile) {
        bridge.openLastSavedFile();
      }
    }
    return true;
  } catch (err) {
    showAndroidSavedBanner(err instanceof Error ? err.message : 'Unable to save file', true);
    return true;
  }
}

async function handleNativeAndroidDownload(
  href: string,
  downloadName: string,
  autoOpen = false
): Promise<boolean> {
  const bridge = window.GaadiAndroidBridge;
  if (!bridge || typeof bridge.saveBase64File !== 'function') return false;

  const cleanName = String(downloadName || '').trim() || `GaadiDispatch_${Date.now()}.pdf`;
  try {
    let base64 = '';
    let mime = inferMimeType(cleanName);

    if (href.startsWith('data:')) {
      const commaIdx = href.indexOf(',');
      if (commaIdx < 0) return false;
      const header = href.slice(5, commaIdx);
      const headerMime = header.split(';')[0];
      if (headerMime) mime = inferMimeType(cleanName, headerMime);
      const payload = href.slice(commaIdx + 1);
      if (header.includes(';base64')) {
        base64 = payload;
      } else {
        const decoded = decodeURIComponent(payload);
        base64 = await blobToBase64(new Blob([decoded], { type: mime }));
      }
    } else {
      let blob = trackedBlobMap.get(href);
      if (!blob) {
        const res = await fetch(href);
        blob = await res.blob();
      }
      mime = inferMimeType(cleanName, blob.type);
      base64 = await blobToBase64(blob);
    }

    const result = bridge.saveBase64File(cleanName, mime, base64);
    if (result && result.startsWith('ERROR:')) {
      showAndroidSavedBanner(result.slice(6), true);
    } else {
      showAndroidSavedBanner(result || `Download/GaadiDispatch/${cleanName}`);
      if (autoOpen && bridge.openLastSavedFile) {
        bridge.openLastSavedFile();
      }
    }
    return true;
  } catch (err) {
    showAndroidSavedBanner(err instanceof Error ? err.message : 'Unable to save file', true);
    return true;
  }
}

function tryInterceptAnchorElement(anchor: HTMLAnchorElement): boolean {
  const bridge = window.GaadiAndroidBridge;
  if (!bridge) return false;
  const href = anchor.getAttribute('href') || anchor.href || '';
  const downloadAttr = anchor.getAttribute('download') || anchor.download || '';
  if (bridge.saveBase64File && downloadAttr && (href.startsWith('blob:') || href.startsWith('data:'))) {
    void handleNativeAndroidDownload(href, downloadAttr);
    return true;
  }
  if (bridge.openExternalUrl && href && (isExternalIntentUrl(href) || anchor.target === '_blank')) {
    if (href.startsWith('blob:') || href.startsWith('data:')) {
      void handleNativeAndroidDownload(href, downloadAttr || `GaadiDispatch_${Date.now()}.pdf`, true);
      return true;
    }
    bridge.openExternalUrl(href);
    return true;
  }
  return false;
}

export function installAndroidDownloadBridge(): void {
  if (typeof window === 'undefined' || typeof document === 'undefined') return;
  if (window.__GD_ANDROID_BRIDGE_INSTALLED__) return;
  window.__GD_ANDROID_BRIDGE_INSTALLED__ = true;

  try {
    if (window.navigator?.storage && typeof window.navigator.storage.persist === 'function') {
      void window.navigator.storage.persist().catch(() => {});
    }
  } catch {
    // ignore storage persist unsupported
  }

  const origCreateObjectUrl = URL.createObjectURL.bind(URL);
  const origRevokeObjectUrl = URL.revokeObjectURL.bind(URL);

  URL.createObjectURL = (obj: Blob | MediaSource): string => {
    const url = origCreateObjectUrl(obj);
    if (obj instanceof Blob) {
      if (trackedBlobMap.size >= MAX_TRACKED_BLOBS) {
        const firstKey = trackedBlobMap.keys().next().value;
        if (firstKey) trackedBlobMap.delete(firstKey);
      }
      trackedBlobMap.set(url, obj);
    }
    return url;
  };

  URL.revokeObjectURL = (url: string): void => {
    window.setTimeout(() => {
      trackedBlobMap.delete(url);
      origRevokeObjectUrl(url);
    }, 8000);
  };

  // Hook window.saveAs (used first by jsPDF and SheetJS when defined)
  const origSaveAs = typeof window.saveAs === 'function' ? window.saveAs.bind(window) : null;
  window.saveAs = (data: Blob | string, filename?: string): void => {
    const bridge = window.GaadiAndroidBridge;
    if (bridge?.saveBase64File) {
      const name = String(filename || (data instanceof File ? data.name : '') || `GaadiDispatch_${Date.now()}.pdf`);
      if (data instanceof Blob) {
        void saveBlobDirectlyOnAndroid(data, name);
        return;
      }
      if (typeof data === 'string' && (data.startsWith('blob:') || data.startsWith('data:'))) {
        void handleNativeAndroidDownload(data, name);
        return;
      }
    }
    if (origSaveAs) {
      origSaveAs(data, filename);
      return;
    }
    if (data instanceof Blob) {
      const url = URL.createObjectURL(data);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename || 'download';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 5000);
    }
  };

  // Hook HTMLAnchorElement.prototype.click (used by ExcelJS, xlsx, offlineHtmlExporter, etc.)
  const origAnchorClick = HTMLAnchorElement.prototype.click;
  HTMLAnchorElement.prototype.click = function patchedAnchorClick(this: HTMLAnchorElement): void {
    if (tryInterceptAnchorElement(this)) return;
    origAnchorClick.call(this);
  };

  // Hook EventTarget.prototype.dispatchEvent (CRITICAL: jsPDF FileSaver calls a.dispatchEvent(new MouseEvent('click')) on detached <a> elements!)
  const origDispatchEvent = EventTarget.prototype.dispatchEvent;
  EventTarget.prototype.dispatchEvent = function patchedDispatchEvent(
    this: EventTarget,
    event: Event
  ): boolean {
    if (
      event &&
      event.type === 'click' &&
      typeof HTMLAnchorElement !== 'undefined' &&
      this instanceof HTMLAnchorElement &&
      tryInterceptAnchorElement(this)
    ) {
      return false;
    }
    return origDispatchEvent.call(this, event);
  };

  document.addEventListener(
    'click',
    (ev) => {
      if (!window.GaadiAndroidBridge) return;
      const target = ev.target as HTMLElement | null;
      const anchor = target?.closest?.('a') as HTMLAnchorElement | null;
      if (!anchor) return;
      if (tryInterceptAnchorElement(anchor)) {
        ev.preventDefault();
        ev.stopPropagation();
      }
    },
    true
  );

  // Intercept window.open inside APK (handles WhatsApp links, Demand PDF blob previews, and external URLs)
  const origWindowOpen = typeof window.open === 'function' ? window.open.bind(window) : null;
  window.open = function patchedWindowOpen(
    url?: string | URL,
    target?: string,
    features?: string
  ): Window | null {
    const urlStr = url ? String(url) : '';
    const bridge = window.GaadiAndroidBridge;
    if (bridge && urlStr) {
      if (urlStr.startsWith('blob:') || urlStr.startsWith('data:')) {
        void handleNativeAndroidDownload(urlStr, `GaadiDispatch_Preview_${Date.now()}.pdf`, true);
        return null;
      }
      if (bridge.openExternalUrl && !urlStr.startsWith('https://localhost')) {
        bridge.openExternalUrl(urlStr);
        return null;
      }
    }
    return origWindowOpen ? origWindowOpen(url, target, features) : null;
  };

  // Native Print fallback
  const origPrint = typeof window.print === 'function' ? window.print.bind(window) : null;
  window.print = () => {
    if (window.GaadiAndroidBridge?.printCurrentPage) {
      window.GaadiAndroidBridge.printCurrentPage();
      return;
    }
    if (origPrint) origPrint();
  };

  // Native File/Text Share fallback when Web Share API is unavailable inside Android WebView
  const nav = window.navigator as Navigator & {
    share?: (data: ShareData) => Promise<void>;
    canShare?: (data?: ShareData) => boolean;
  };
  const origShare = typeof nav.share === 'function' ? nav.share.bind(nav) : null;
  const origCanShare = typeof nav.canShare === 'function' ? nav.canShare.bind(nav) : null;

  nav.canShare = (data?: ShareData): boolean => {
    if (window.GaadiAndroidBridge?.shareBase64File && data) return true;
    return origCanShare ? origCanShare(data) : false;
  };

  nav.share = async (data: ShareData): Promise<void> => {
    const bridge = window.GaadiAndroidBridge;
    if (bridge?.shareBase64File) {
      const files = data.files;
      if (files && files.length > 0) {
        const file = files[0];
        const b64 = await blobToBase64(file);
        const mime = inferMimeType(file.name, file.type);
        const ok = bridge.shareBase64File(file.name, mime, b64, data.text || data.title || '');
        if (ok) return;
      } else if (data.text || data.url) {
        const msg = [data.title, data.text, data.url].filter(Boolean).join('\n');
        if (bridge.openExternalUrl) {
          bridge.openExternalUrl(`https://wa.me/?text=${encodeURIComponent(msg)}`);
          return;
        }
      }
    }
    if (origShare) return origShare(data);
    throw new Error('Share is not supported in this browser.');
  };

  // Ask Android runtime CAMERA permission cleanly before WebView getUserMedia prompt
  if (window.navigator?.mediaDevices?.getUserMedia) {
    const origGetUserMedia = window.navigator.mediaDevices.getUserMedia.bind(window.navigator.mediaDevices);
    window.navigator.mediaDevices.getUserMedia = async (constraints) => {
      let askedAndroidCamera = false;
      if (constraints && typeof constraints === 'object' && 'video' in constraints && constraints.video) {
        try {
          if (window.GaadiAndroidBridge?.requestCameraPermission) {
            window.GaadiAndroidBridge.requestCameraPermission();
            askedAndroidCamera = true;
          }
        } catch {
          // ignore
        }
      }
      try {
        return await origGetUserMedia(constraints);
      } catch (err) {
        const errName = err && typeof err === 'object' && 'name' in err ? String((err as { name?: string }).name || '') : '';
        if (askedAndroidCamera && /NotAllowedError|PermissionDismissedError|SecurityError/i.test(errName)) {
          await new Promise((resolve) => window.setTimeout(resolve, 1100));
          return origGetUserMedia(constraints);
        }
        throw err;
      }
    };
  }

  // Android Hardware Back Button handler: closes open modals, drawers & steps back through tab history before exiting
  window.__gdHandleAndroidBack = (): 'handled' | 'none' => {
    try {
      if (window.__gdHandleAppAndroidBack && window.__gdHandleAppAndroidBack()) {
        return 'handled';
      }
      const hadModal = Boolean(
        document.querySelector('[role="dialog"], .fixed.inset-0')
      );
      if (hadModal) {
        document.dispatchEvent(
          new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', bubbles: true, cancelable: true })
        );
        return 'handled';
      }
      if (window.__gdHandleOsAndroidBack && window.__gdHandleOsAndroidBack()) {
        return 'handled';
      }
    } catch {
      // ignore
    }
    return 'none';
  };
}
