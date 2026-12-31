import { createZipArchiveBlob } from './simpleZip';

/* =====================================================================
   GAADIDISPATCH — SAP FIORI MANAGE BILLING DOCUMENTS BULK PRINT BOT v3.4
   Edge & Chrome Extension (Manifest V3) — Zero external deps, Zero innerHTML

   v3.4 Highlights:
   - FIXED 60+ Bill Batch Back & Deselect: Preserves filter-safe Manage Billing hash (?sap-iapp-state) when exiting Multi-Bill Display history stack, fixes Back retry/timeout reset, and clears all 60+ selected rows across SAP "More [20/N]" pagination & Header Select-All.
   - Vehicle No Check (Veh Check: ON by Default): Blocks printing if SAP Manage Billing table or Display page shows Vehicle No blank / NA / - (safely skips if SAP layout hides column).
   - BOTH Auto-Go & Go Auto-Print OFF by Default (+ Auto-Migration).
   - Strict Print Verification: Iframe engine explicitly verifies PDF bytes (%PDF-) and cw.print() execution before marking any bill Printed — unverified/failed bills go straight to Failed list (Sequence Lock ON).
   - Fast Multi Mode + "Multi Fast" Preset, Same-Tab Filter Layout Safety & Created By User Guard preserved.
   ===================================================================== */

export function parseBillDocParts(raw: string | undefined): {
  raw: string;
  norm: string;
  prefix: string;
  numStr: string;
} | null {
  const s = String(raw || '')
    .trim()
    .toUpperCase()
    .replace(/\s+/g, '');
  if (!s) return null;
  const m = s.match(/^([A-Z]{0,6})(\d+)$/);
  if (!m) return { raw: s, norm: s, prefix: s, numStr: '' };
  const prefix = m[1] || '';
  const numStr = (m[2] || '').replace(/^0+/, '') || '0';
  return { raw: s, norm: prefix + numStr, prefix, numStr };
}

export function normalizeBillDocNo(raw: string | undefined): string {
  const p = parseBillDocParts(raw);
  return p ? p.norm : '';
}

export function compareBillDocNos(a: string | undefined, b: string | undefined): number {
  const pa = parseBillDocParts(a);
  const pb = parseBillDocParts(b);
  if (!pa && !pb) return 0;
  if (!pa) return -1;
  if (!pb) return 1;
  if (pa.prefix === pb.prefix && pa.numStr && pb.numStr) {
    try {
      const ba = BigInt(pa.numStr);
      const bb = BigInt(pb.numStr);
      return ba < bb ? -1 : ba > bb ? 1 : 0;
    } catch {
      const na = Number(pa.numStr);
      const nb = Number(pb.numStr);
      return na < nb ? -1 : na > nb ? 1 : 0;
    }
  }
  return pa.norm.localeCompare(pb.norm);
}

export function isBillNewAfterCutoff(
  billNo: string,
  lastPrintedBillNo: string | undefined,
  printedMap: Record<string, unknown> | undefined
): boolean {
  const p = parseBillDocParts(billNo);
  if (!p) return false;
  if (printedMap && (printedMap[p.norm] || printedMap[billNo] || printedMap[p.raw])) return false;

  const lp = parseBillDocParts(lastPrintedBillNo);
  if (!lp) return true;

  if (p.prefix === lp.prefix && p.numStr && lp.numStr) {
    return compareBillDocNos(p.norm, lp.norm) > 0;
  }
  return p.norm !== lp.norm;
}

const EXT_BILL_ICON_B64 = 'iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAQklEQVR4nO3XwQ0AEBREQR046kFxjtqnBhK+yGzy7nPdlEsdkaV3AL3dDQAAYAWwOwAAAAAAgH8ARwIAAHjvnAY1AVMmv1Fzj3tHAAAAAElFTkSuQmCC';

function base64ToUint8ArrayBill(b64: string): Uint8Array {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

const EXT_BILL_MANIFEST_JSON = JSON.stringify(
  {
    manifest_version: 3,
    name: 'GaadiDispatch SAP Fiori Bill Print Bot',
    version: '3.4.0',
    description:
      'Edge & Chrome SAP S/4HANA Cloud Manage Billing Documents Bulk Auto-Print Bot v3.4: 60+ Bill Back & Deselect Fix, Vehicle-No Guard, Auto-Go & Go Auto-Print OFF by Default, Fast Multi Mode, Strict %PDF- Print Verification, Double-Print Guard, Sequence Lock.',
    icons: {
      '32': 'icon.png',
      '48': 'icon.png',
      '128': 'icon.png',
    },
    permissions: ['storage', 'tabs', 'activeTab', 'scripting', 'notifications'],
    host_permissions: ['<all_urls>'],
    background: {
      service_worker: 'background.js',
    },
    action: {
      default_title: 'GaadiDispatch Bill Print Bot (Alt+Shift+P)',
      default_popup: 'popup.html',
    },
    commands: {
      'toggle-bill-hud': {
        suggested_key: {
          default: 'Alt+Shift+P',
          mac: 'Alt+Shift+P',
        },
        description: 'Open or close Billing Bulk Print Bot panel',
      },
      'next-bill': {
        suggested_key: {
          default: 'Alt+Shift+N',
          mac: 'Alt+Shift+N',
        },
        description: 'Mark current bill printed, switch back to Display tab & preview next bill',
      },
      'stop-bill-bot': {
        suggested_key: {
          default: 'Alt+Shift+X',
          mac: 'Alt+Shift+X',
        },
        description: 'Immediately stop Billing Auto-Print loop',
      },
    },
    content_scripts: [
      {
        matches: ['<all_urls>'],
        all_frames: true,
        run_at: 'document_idle',
        js: ['content.js'],
      },
    ],
  },
  null,
  2
);

const EXT_BILL_BACKGROUND_JS = `// GaadiDispatch SAP Fiori Manage Billing Documents Print Bot v3.4 — Service Worker
const KEY_LAST_BILL = 'gd_bill_last_printed';
const KEY_PRINTED = 'gd_bill_printed_history';
const KEY_SESSION = 'gd_bill_session';
const KEY_FAILED_BILLS = 'gd_bill_failed_bills';
const KEY_INTERRUPTED = 'gd_bill_interrupted_info';
const KEY_HUD_TABS = 'gd_bill_hud_tabs';
const KEY_CAL = 'gd_bill_calibration';
const KEY_SETTINGS = 'gd_bill_settings';

let autoAdvanceTimer = null;
let printRetryTimer = null;
let lastUserWindowId = null;
let trackedPrintWindowId = null;
let lastPopupBounceTs = 0;
let recoveryCheckedOnBoot = false;
let lastIframeDispatchKey = '';
let lastIframeDispatchTs = 0;
let lastCompletedBillKey = '';
let lastCompletedBillTs = 0;
const printedPdfTabs = {}; // { [tabId]: timestamp }

function rememberUserWindowSafe(winId) {
  if (!winId || winId === chrome.windows.WINDOW_ID_NONE) return;
  if (trackedPrintWindowId && winId === trackedPrintWindowId) return;
  lastUserWindowId = winId;
}

if (chrome.windows && chrome.windows.onFocusChanged) {
  chrome.windows.onFocusChanged.addListener((winId) => {
    if (!winId || winId === chrome.windows.WINDOW_ID_NONE) return;
    if (
      trackedPrintWindowId &&
      winId === trackedPrintWindowId &&
      Date.now() - lastPopupBounceTs < 4500 &&
      lastUserWindowId &&
      lastUserWindowId !== winId
    ) {
      chrome.windows.update(lastUserWindowId, { focused: true }).catch(() => {});
      return;
    }
    rememberUserWindowSafe(winId);
  });
}

function captureCurrentFocusedUserWindow(cb) {
  if (!chrome.windows || !chrome.windows.getLastFocused) {
    if (cb) cb(lastUserWindowId);
    return;
  }
  try {
    chrome.windows.getLastFocused({ windowTypes: ['normal'] }, (win) => {
      if (!chrome.runtime.lastError && win && win.id) {
        rememberUserWindowSafe(win.id);
      }
      if (cb) cb(lastUserWindowId);
    });
  } catch (e) {
    if (cb) cb(lastUserWindowId);
  }
}

function restoreUserWindowFocusIfBounced() {
  if (!lastUserWindowId || (trackedPrintWindowId && lastUserWindowId === trackedPrintWindowId)) return;
  if (Date.now() - lastPopupBounceTs > 4500) return;
  try {
    chrome.windows.get(lastUserWindowId, (w) => {
      if (chrome.runtime.lastError || !w) return;
      chrome.windows.update(lastUserWindowId, { focused: true }).catch(() => {});
    });
  } catch (e) {}
}

function injectedSetSilentPdfOpenGuard(active) {
  try {
    window.__gdBillSilentOpenActive = Boolean(active);
    if (window.__gdBillSilentOpenHooked) return 'already';
    window.__gdBillSilentOpenHooked = true;
    const origOpen = window.open;
    const isPdfLike = (u) => {
      const s = String(u || '');
      if (!s || /^about:blank/i.test(s)) return false;
      return /GetPdf|\\.pdf(\\?|#|$)|BillingDocument.*Pdf|OutputRequest|CA_OC_OUTPUT_REQUEST_SRV|\\/sap\\/opu\\/.*\\$value|application\\/pdf/i.test(s);
    };
    const emitPdfUrl = (u) => {
      try {
        const absUrl = new URL(String(u), window.location.href).href;
        window.postMessage({ source: 'gd-bill-bot-main', type: 'CAPTURED_PDF_URL', pdfUrl: absUrl }, window.location.origin);
      } catch (e) {}
    };
    window.open = function(url, target, features) {
      try {
        if (window.__gdBillSilentOpenActive && isPdfLike(url)) {
          emitPdfUrl(url);
          return null;
        }
      } catch (e) {}
      return origOpen.apply(this, arguments);
    };
    const origAnchorClick = HTMLAnchorElement.prototype.click;
    HTMLAnchorElement.prototype.click = function() {
      try {
        const href = this && (this.href || (this.getAttribute && this.getAttribute('href')));
        const tgt = this && (this.target || (this.getAttribute && this.getAttribute('target')) || '');
        if (window.__gdBillSilentOpenActive && href && isPdfLike(href) && (tgt === '_blank' || this.hasAttribute('download'))) {
          emitPdfUrl(href);
          return;
        }
      } catch (e) {}
      return origAnchorClick.apply(this, arguments);
    };
    document.addEventListener('click', (ev) => {
      try {
        if (!window.__gdBillSilentOpenActive || !ev || !ev.target || !ev.target.closest) return;
        const a = ev.target.closest('a[href]');
        if (!a) return;
        const href = a.href || a.getAttribute('href') || '';
        const tgt = a.target || a.getAttribute('target') || '';
        if (isPdfLike(href) && (tgt === '_blank' || a.hasAttribute('download'))) {
          ev.preventDefault();
          ev.stopPropagation();
          emitPdfUrl(href);
        }
      } catch (e) {}
    }, true);
    const origFormSubmit = HTMLFormElement.prototype.submit;
    HTMLFormElement.prototype.submit = function() {
      try {
        const act = this && (this.action || (this.getAttribute && this.getAttribute('action')) || '');
        const tgt = this && (this.target || '');
        if (window.__gdBillSilentOpenActive && tgt === '_blank' && isPdfLike(act)) {
          emitPdfUrl(act);
          return;
        }
      } catch (e) {}
      return origFormSubmit.apply(this, arguments);
    };
    return 'hooked';
  } catch (e) {
    return 'err';
  }
}

function syncSilentPdfOpenGuard(tabId, active) {
  if (!tabId || !chrome.scripting) return;
  chrome.scripting.executeScript({
    target: { tabId, allFrames: false },
    world: 'MAIN',
    func: injectedSetSilentPdfOpenGuard,
    args: [Boolean(active)],
  }).catch(() => {});
}

function defaultSession() {
  return {
    running: false,
    phase: 'IDLE', // IDLE | WAIT_LIST | SELECT_AND_DISPLAY | WAIT_DISPLAY | AT_DISPLAY | WAIT_PDF | AT_PDF | AT_INLINE_PDF | IFRAME_PRINT | RETURN_TO_LIST_NEXT | DESELECT_LIST | DONE
    runMode: 'from_go', // from_go | auto_go | from_list | from_display
    manageTabId: null,
    displayTabId: null,
    printWindowId: null,
    pdfTabId: null,
    pdfUrl: '',
    listRouteHash: '',
    printTriggered: false,
    queueBills: [],
    queueMeta: {},
    failedBills: [],
    currentCopy: 1,
    cursor: 0,
    goWaitMinTs: 0,
    statusMsg: 'Ready — Alt+Shift+P (Panel) · Auto-Go Print ON',
    ts: Date.now(),
  };
}

function defaultHudStyleBg() {
  return {
    theme: 'light',
    density: 'normal',
    opacity: 1,
    dock: 'right',
    collapsed: false,
    showCal: true,
    posLeft: null,
    posTop: null,
  };
}

function defaultSettings() {
  return {
    autoClosePdf: true,
    autoReturnSec: 2, // Auto-advance delay (seconds) for --kiosk-printing silent mode (both tab & iframe PDFium fallback); 0 = wait for manual Enter/afterprint
    printEngine: 'iframe', // 'iframe' (proven zero-tab print) | 'tab'
    loopMode: 'single', // 'single' (1-by-1 proven working) | 'multi' (master-detail sidebar)
    soundAlerts: true,
    autoPrintOnGo: false, // Default OFF: Clicking Go / pressing Enter does NOT trigger bot unless user enables Auto-Go
    autoStartPrintAfterGo: false, // Default OFF: Even when Auto-Go is ON, Go only selects all NEW bills & stops unless checked
    migratedGoOffV32: true,
    keepInOwnWindow: false, // Default OFF: keep active SAP Manage Billing tab & its Fiori filter variants intact!
    spoolCooldownMs: 1500, // Minimum gap between consecutive print spooler jobs (fast default; Safe 4.5s preset available)
    pauseOnPrintError: true, // Sequence Lock: pause on printer/PDF error instead of skipping ahead
    requireCreatedByFilter: true, // Block Auto-Go & scanning if SmartFilterBar "Created By" is empty/changed
    requireVehicleNo: true, // Block print if SAP Manage Billing table or Display page explicitly shows missing Vehicle No
    lockedCreatedBy: '', // Remembered Created By SAP ID (auto-captured on first filtered scan)
    copies: 1,
    rangeEnabled: false,
    rangeFrom: '',
    rangeTo: '',
    hudWidth: 344,
    hudStyle: defaultHudStyleBg(),
  };
}

function parseBillParts(raw) {
  const s = String(raw || '').trim().toUpperCase().replace(/\\s+/g, '');
  if (!s) return null;
  const m = s.match(/^([A-Z]{0,6})(\\d+)$/);
  if (!m) return { raw: s, norm: s, prefix: s, numStr: '' };
  const prefix = m[1] || '';
  const numStr = (m[2] || '').replace(/^0+/, '') || '0';
  return { raw: s, norm: prefix + numStr, prefix, numStr };
}

function normBill(raw) {
  const p = parseBillParts(raw);
  return p ? p.norm : '';
}

function compareBills(a, b) {
  const pa = parseBillParts(a);
  const pb = parseBillParts(b);
  if (!pa && !pb) return 0;
  if (!pa) return -1;
  if (!pb) return 1;
  if (pa.prefix === pb.prefix && pa.numStr && pb.numStr) {
    try {
      const ba = BigInt(pa.numStr);
      const bb = BigInt(pb.numStr);
      return ba < bb ? -1 : ba > bb ? 1 : 0;
    } catch (e) {
      const na = Number(pa.numStr);
      const nb = Number(pb.numStr);
      return na < nb ? -1 : na > nb ? 1 : 0;
    }
  }
  return pa.norm.localeCompare(pb.norm);
}

function isBillingPdfUrl(url) {
  const u = String(url || '');
  if (!u) return false;
  if (/^chrome:|^edge:|^about:/i.test(u)) return false;
  return (
    /CA_OC_OUTPUT_REQUEST_SRV/i.test(u) ||
    /ApplObjectType=['"]?BILLING_DOCUMENT/i.test(u) ||
    /\\.pdf(?:[?#]|$)/i.test(u) ||
    /GetPdf|PreviewDocument|OutputRequest/i.test(u)
  );
}

function extractBillFromUrl(url) {
  const u = String(url || '');
  const m1 = u.match(/ApplObjectId=['"]?([A-Z]{0,6}\\d{6,12})/i);
  if (m1) return m1[1].toUpperCase();
  const m2 = u.match(/detail\\/display\\/[^/]+\\/([A-Z]{0,6}\\d{6,12})/i);
  if (m2) return m2[1].toUpperCase();
  const m3 = u.match(/object\\/display\\/([A-Z]{0,6}\\d{6,12})/i);
  if (m3) return m3[1].toUpperCase();
  const m4 = u.match(/master\\/display\\/([A-Z]{0,6}\\d{6,12})(?:$|[/?&])/i);
  if (m4) return m4[1].toUpperCase();
  return '';
}

function broadcastAll(msg) {
  chrome.tabs.query({}, (tabs) => {
    if (!Array.isArray(tabs)) return;
    for (let i = 0; i < tabs.length; i++) {
      const t = tabs[i];
      if (!t || !t.id) continue;
      chrome.tabs.sendMessage(t.id, msg).catch(() => {});
    }
  });
}

function clearTimers() {
  if (autoAdvanceTimer) {
    clearTimeout(autoAdvanceTimer);
    autoAdvanceTimer = null;
  }
  if (printRetryTimer) {
    clearTimeout(printRetryTimer);
    printRetryTimer = null;
  }
}

function getFullState(cb, tabId) {
  chrome.storage.local.get(
    [KEY_LAST_BILL, KEY_PRINTED, KEY_SESSION, KEY_FAILED_BILLS, KEY_INTERRUPTED, KEY_HUD_TABS, KEY_CAL, KEY_SETTINGS],
    (res) => {
      const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
      const persistFails = Array.isArray(res[KEY_FAILED_BILLS])
        ? res[KEY_FAILED_BILLS]
        : (Array.isArray(sess.failedBills) ? sess.failedBills : []);
      sess.failedBills = persistFails;
      const hudTabs = (res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object') ? res[KEY_HUD_TABS] : {};
      const isActiveLoopTab = Boolean(
        sess.running && tabId && (tabId === sess.manageTabId || tabId === sess.displayTabId || tabId === sess.pdfTabId)
      );
      const hudOpen = tabId ? Boolean(hudTabs[tabId] || isActiveLoopTab) : Object.keys(hudTabs).length > 0;
      const rawSet = (res[KEY_SETTINGS] && typeof res[KEY_SETTINGS] === 'object') ? res[KEY_SETTINGS] : {};
      const effSet = Object.assign(defaultSettings(), rawSet);
      if (!rawSet.migratedGoOffV32) {
        effSet.autoPrintOnGo = false;
        effSet.autoStartPrintAfterGo = false;
        effSet.migratedGoOffV32 = true;
        chrome.storage.local.set({ [KEY_SETTINGS]: effSet });
      }
      chrome.tabs.query({}, (tabs) => {
        const hasBillingTab = (tabs || []).some((t) => t && t.id && /s4hana|sap\\.com|BillingDocument|manageBilling/i.test(String(t.url || '')));
        cb({
          lastPrintedBillNo: res[KEY_LAST_BILL] || '',
          printedHistory: Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [],
          failedBills: persistFails,
          interrupted: res[KEY_INTERRUPTED] || null,
          session: sess,
          hudOpen,
          hudTabs,
          tabId: tabId || null,
          calibration: res[KEY_CAL] || {},
          settings: effSet,
          sapTabOpen: hasBillingTab,
        });
      });
    }
  );
}

if (chrome.runtime && chrome.runtime.onInstalled) {
  chrome.runtime.onInstalled.addListener(() => {
    chrome.storage.local.get([KEY_SETTINGS], (res) => {
      const rawSet = (res && res[KEY_SETTINGS] && typeof res[KEY_SETTINGS] === 'object') ? res[KEY_SETTINGS] : {};
      const nextSet = Object.assign(defaultSettings(), rawSet, {
        autoPrintOnGo: false,
        autoStartPrintAfterGo: false,
        migratedGoOffV32: true,
      });
      chrome.storage.local.set({ [KEY_SETTINGS]: nextSet });
    });
  });
}

function saveSession(nextSession, cb) {
  nextSession.ts = Date.now();
  chrome.storage.local.set({ [KEY_SESSION]: nextSession }, () => {
    broadcastAll({ type: 'BILL_STATE_UPDATED', session: nextSession });
    if (cb) cb(nextSession);
  });
}

function isBillInHistoryList(hist, billNo) {
  const n = normBill(billNo);
  if (!n || !Array.isArray(hist)) return false;
  return hist.some((h) => h && (normBill(h.billNo) === n || h.norm === n));
}

function upsertPersistentFailedBills(newItems, cb) {
  chrome.storage.local.get([KEY_FAILED_BILLS, KEY_PRINTED], (res) => {
    const hist = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
    const cur = Array.isArray(res[KEY_FAILED_BILLS]) ? res[KEY_FAILED_BILLS].slice() : [];
    for (let i = 0; i < newItems.length; i++) {
      const it = newItems[i];
      if (!it || !it.billNo) continue;
      if (isBillInHistoryList(hist, it.billNo)) continue;
      const nb = normBill(it.billNo);
      const idx = cur.findIndex((f) => normBill(f.billNo) === nb);
      const entry = {
        billNo: String(it.billNo).trim().toUpperCase(),
        reason: String(it.reason || 'Error / Powercut').slice(0, 140),
        kind: String(it.kind || 'error'),
        at: it.at || new Date().toISOString(),
      };
      if (idx >= 0) cur[idx] = entry;
      else cur.push(entry);
    }
    const trimmed = cur.slice(-150);
    chrome.storage.local.set({ [KEY_FAILED_BILLS]: trimmed }, () => {
      if (cb) cb(trimmed);
    });
  });
}

function recoverInterruptedSessionIfAny(whyLabel, cb) {
  chrome.storage.local.get([KEY_SESSION, KEY_PRINTED, KEY_FAILED_BILLS], (res) => {
    const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
    if (!sess.running) {
      if (cb) cb(false);
      return;
    }
    const hist = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
    const queue = Array.isArray(sess.queueBills) ? sess.queueBills : [];
    const cursor = Math.max(0, Number(sess.cursor || 0));
    const curBill = String(queue[cursor] || '').trim().toUpperCase();
    const unprintedRem = queue.slice(cursor).filter((b) => b && !isBillInHistoryList(hist, b));
    const failEntries = unprintedRem.map((b, idx) => ({
      billNo: b,
      reason: idx === 0 && curBill && normBill(b) === normBill(curBill)
        ? (whyLabel || 'Powercut / Closed mid-print — Check Paper!')
        : 'Queued before interruption (Pending)',
      kind: idx === 0 ? 'powercut' : 'skipped',
      at: new Date().toISOString(),
    }));
    upsertPersistentFailedBills(failEntries, (mergedFails) => {
      const nextInterrupted = curBill && !isBillInHistoryList(hist, curBill)
        ? {
            billNo: curBill,
            remainingCount: unprintedRem.length,
            reason: whyLabel || 'Powercut / Crash recovery',
            at: new Date().toISOString(),
          }
        : null;
      const pausedSess = Object.assign({}, sess, {
        running: false,
        phase: 'PAUSED_POWERCUT',
        pdfTabId: null,
        printTriggered: false,
        failedBills: mergedFails,
        statusMsg: unprintedRem.length > 0
          ? ('⚠ ' + (whyLabel || 'Powercut') + ' Recovery: ' + unprintedRem.length + ' bill(s) saved. Check "' + (curBill || unprintedRem[0]) + '" paper!')
          : ('Paused safely (' + (whyLabel || 'Restart') + ').'),
      });
      chrome.storage.local.set(
        {
          [KEY_SESSION]: pausedSess,
          [KEY_INTERRUPTED]: nextInterrupted,
        },
        () => {
          broadcastAll({ type: 'BILL_STATE_UPDATED', session: pausedSess });
          if (cb) cb(true);
        }
      );
    });
  });
}

if (chrome.runtime && chrome.runtime.onStartup) {
  chrome.runtime.onStartup.addListener(() => {
    recoveryCheckedOnBoot = true;
    recoverInterruptedSessionIfAny('Powercut / Browser Restart');
  });
}

function recordPrintedBill(billNo, meta, cb) {
  const p = parseBillParts(billNo);
  if (!p) {
    if (cb) cb();
    return;
  }
  const m = (meta && typeof meta === 'object') ? meta : {};
  chrome.storage.local.get([KEY_LAST_BILL, KEY_PRINTED, KEY_FAILED_BILLS, KEY_INTERRUPTED], (res) => {
    const hist = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED].slice() : [];
    const idx = hist.findIndex((h) => normBill(h.billNo) === p.norm || h.norm === p.norm);
    const entry = {
      billNo: p.raw,
      norm: p.norm,
      obdNo: String(m.obdNo || (idx >= 0 ? hist[idx].obdNo : '') || ''),
      salesOrder: String(m.salesOrder || (idx >= 0 ? hist[idx].salesOrder : '') || ''),
      partyName: String(m.partyName || (idx >= 0 ? hist[idx].partyName : '') || ''),
      at: new Date().toISOString(),
    };
    if (idx >= 0) {
      hist[idx] = entry;
    } else {
      hist.push(entry);
    }
    const trimmed = hist.slice(-2000);
    const prevLast = res[KEY_LAST_BILL] || '';
    const pp = parseBillParts(prevLast);
    let nextLast = prevLast;
    if (!pp) {
      nextLast = p.raw;
    } else if (pp.prefix === p.prefix && pp.numStr && p.numStr) {
      if (compareBills(p.norm, pp.norm) >= 0) nextLast = p.raw;
    } else {
      nextLast = p.raw;
    }
    // Remove ONLY this newly confirmed bill from persistent failed list (keep all others safe!)
    const prevFails = Array.isArray(res[KEY_FAILED_BILLS]) ? res[KEY_FAILED_BILLS] : [];
    const nextFails = prevFails.filter((f) => f && normBill(f.billNo) !== p.norm);
    const prevIntr = res[KEY_INTERRUPTED] || null;
    const nextIntr = (prevIntr && normBill(prevIntr.billNo) === p.norm) ? null : prevIntr;
    chrome.storage.local.set(
      {
        [KEY_LAST_BILL]: nextLast,
        [KEY_PRINTED]: trimmed,
        [KEY_FAILED_BILLS]: nextFails,
        [KEY_INTERRUPTED]: nextIntr,
      },
      () => {
        broadcastAll({ type: 'BILL_PUSH_TO_APP', entries: trimmed.slice(-150), force: false });
        if (cb) cb(nextLast, trimmed, nextFails);
      }
    );
  });
}

function injectedPdfPrintMainWorld() {
  try {
    if (window.__gdBillPrintMainDone) return 'already';
    window.__gdBillPrintMainDone = true;
    const btns = document.querySelectorAll('button, [role="button"], a[title*="Print" i], [aria-label*="Print" i]');
    for (let i = 0; i < btns.length; i++) {
      const b = btns[i];
      const lbl = ((b.textContent || '') + ' ' + (b.getAttribute('title') || '') + ' ' + (b.getAttribute('aria-label') || '')).trim();
      if (/\\bprint\\b/i.test(lbl) && !/reprint|cancel|preview|print\\s*bot|printed\\s*→/i.test(lbl)) {
        b.click();
        return 'clicked-btn';
      }
    }
    window.print();
    return 'called-print';
  } catch (e) {
    return 'err:' + String(e && e.message ? e.message : e);
  }
}

function injectedAfterPrintListener() {
  try {
    if (window.__gdBillAfterPrintBound) return;
    window.__gdBillAfterPrintBound = true;
    window.addEventListener('afterprint', () => {
      try {
        chrome.runtime.sendMessage({ type: 'BILL_AFTERPRINT', reason: 'afterprint' });
      } catch (e) {}
    });
  } catch (e) {}
}

function startAutoReturnIfEnabled(settings, curBill, copyIdx, wantCopies) {
  if (autoAdvanceTimer) {
    clearTimeout(autoAdvanceTimer);
    autoAdvanceTimer = null;
  }
  // Never fire a blind countdown timer in iframe mode: wait strictly for real afterprint / spooler finish!
  if (!settings || settings.printEngine !== 'tab') return;
  const sec = Number(settings.autoReturnSec) || 0;
  if (sec > 0) {
    const waitMs = Math.max(4000, sec * 1000);
    const cLabel = wantCopies > 1 ? (' Copy ' + (copyIdx || 1) + '/' + wantCopies) : '';
    autoAdvanceTimer = setTimeout(() => {
      completeCurrentBillAndAdvance('Auto-returned after ' + sec + 's (' + (curBill || 'bill') + cLabel + ')', false);
    }, waitMs);
  }
}

// Activate a SAP print tab ONLY inside its own dedicated window — NEVER hijack tabs in the user's GaadiDispatch window!
function activateTabOnlyIfSafe(tabId, sess) {
  if (!tabId) return;
  try {
    chrome.tabs.get(tabId, (tab) => {
      if (chrome.runtime.lastError || !tab || !tab.windowId) return;
      if (sess && sess.printWindowId && tab.windowId === sess.printWindowId) {
        chrome.tabs.update(tabId, { active: true }).catch(() => {});
        return;
      }
      chrome.tabs.query({ windowId: tab.windowId }, (winTabs) => {
        if (chrome.runtime.lastError || !Array.isArray(winTabs)) return;
        if (winTabs.length <= 1) {
          chrome.tabs.update(tabId, { active: true }).catch(() => {});
        }
      });
    });
  } catch (e) {}
}

function maybePopOutTabToOwnWindow(tabId, cb) {
  if (!tabId || !chrome.windows || !chrome.windows.create) {
    if (cb) cb(null);
    return;
  }
  try {
    captureCurrentFocusedUserWindow((userWinId) => {
      chrome.tabs.get(tabId, (tab) => {
        if (chrome.runtime.lastError || !tab || !tab.windowId) {
          if (cb) cb(null);
          return;
        }
        chrome.tabs.query({ windowId: tab.windowId }, (winTabs) => {
          if (chrome.runtime.lastError || !Array.isArray(winTabs)) {
            if (cb) cb(tab.windowId);
            return;
          }
          // Already alone in its own window — nothing to move!
          if (winTabs.length <= 1) {
            if (cb) cb(tab.windowId);
            return;
          }
          lastPopupBounceTs = Date.now();
          // Move ONLY the SAP Manage Billing tab into its own UNFOCUSED window & keep user's active GaadiDispatch window on top!
          chrome.windows.create(
            { tabId, focused: false, type: 'normal', state: 'normal', width: 1220, height: 820 },
            (win) => {
              if (chrome.runtime.lastError || !win) {
                if (cb) cb(tab.windowId);
                return;
              }
              if (userWinId && win.id && userWinId !== win.id) {
                chrome.windows.update(userWinId, { focused: true }).catch(() => {});
              }
              if (cb) cb(win.id || tab.windowId);
            }
          );
        });
      });
    });
  } catch (e) {
    if (cb) cb(null);
  }
}

function triggerPrintForPdfTab(tabId, forceManual) {
  if (!tabId) return;
  if (!forceManual && printedPdfTabs[tabId] && Date.now() - printedPdfTabs[tabId] < 15000) return;
  printedPdfTabs[tabId] = Date.now();

  getFullState((st) => {
    const sess = st.session;
    const curBill = (sess.queueBills && sess.queueBills[sess.cursor]) || '';

    activateTabOnlyIfSafe(tabId, sess);

    chrome.scripting.executeScript({
      target: { tabId, allFrames: false },
      func: injectedAfterPrintListener,
    }).catch(() => {});

    const firePrint = () => {
      chrome.scripting.executeScript({
        target: { tabId, allFrames: false },
        world: 'MAIN',
        func: injectedPdfPrintMainWorld,
      }).then((res) => {
        const result = (res && res[0] && res[0].result) || '';
        getFullState((st2) => {
          if (!st2.session || !st2.session.running || st2.session.pdfTabId !== tabId) return;
          const wantCopies = (st2.settings && Number(st2.settings.copies) === 2) ? 2 : 1;
          const curCopy = Number(st2.session.currentCopy || 1);
          const sec = Number(st2.settings && st2.settings.autoReturnSec) || 0;
          const copyTag = wantCopies > 1 ? (' [Copy ' + curCopy + '/' + wantCopies + ']') : '';
          const msg = sec > 0
            ? ('Print fired (' + (curBill || 'PDF') + copyTag + ') · Auto-next in ' + sec + 's (--kiosk-printing)')
            : ('Print dialog open (' + (curBill || 'PDF') + copyTag + ') — Enter dabayein, tab khud switch hoga!');
          saveSession(Object.assign({}, st2.session, {
            phase: 'AT_PDF',
            printTriggered: true,
            statusMsg: result.indexOf('err:') === 0 ? 'Print auto-trigger blocked — "Print Now" ya Ctrl+P dabayein' : msg,
          }));
          startAutoReturnIfEnabled(st2.settings, curBill, curCopy, wantCopies);
        });
      }).catch(() => {
    chrome.scripting.executeScript({
      target: { tabId, allFrames: true },
      func: injectedPdfPrintMainWorld,
    }).catch(() => {});
    getFullState((st2) => {
      if (!st2.session || !st2.session.running || st2.session.pdfTabId !== tabId) return;
      const wantCopies = (st2.settings && Number(st2.settings.copies) === 2) ? 2 : 1;
      const curCopy = Number(st2.session.currentCopy || 1);
      saveSession(Object.assign({}, st2.session, {
        phase: 'AT_PDF',
        printTriggered: true,
        statusMsg: 'PDF ready — agar dialog na aaye to "Print Now" ya Ctrl+P dabayein.',
      }));
      startAutoReturnIfEnabled(st2.settings, curBill, curCopy, wantCopies);
    });
  });
};

    if (printRetryTimer) clearTimeout(printRetryTimer);
    printRetryTimer = setTimeout(firePrint, forceManual ? 80 : 1200);
  });
}

function attachPdfTab(tabId, pdfUrl, sourceLabel) {
  if (!tabId) return;
  getFullState((st) => {
    const sess = st.session;
    if (!sess || !sess.running) return;
    if (sess.phase !== 'WAIT_PDF' && sess.phase !== 'AT_DISPLAY' && sess.phase !== 'AT_PDF') return;

    const alreadySamePdf = sess.phase === 'AT_PDF' && sess.pdfTabId === tabId;
    const urlBill = extractBillFromUrl(pdfUrl);
    const curBill = (sess.queueBills && sess.queueBills[sess.cursor]) || urlBill || '';
    const wantCopies = (st.settings && Number(st.settings.copies) === 2) ? 2 : 1;
    const curCopy = Number(sess.currentCopy || 1);

    if (st.settings.printEngine === 'iframe' && pdfUrl && isBillingPdfUrl(pdfUrl) && sess.displayTabId && tabId !== sess.displayTabId) {
      const dispatchKey = String(sess.cursor) + '::' + curBill + '::' + curCopy + '::' + pdfUrl;
      if ((sess.phase === 'IFRAME_PRINT' && sess.pdfUrl === pdfUrl) || (lastIframeDispatchKey === dispatchKey && Date.now() - lastIframeDispatchTs < 12000)) {
        chrome.tabs.remove(tabId).catch(() => {});
        return;
      }
      lastIframeDispatchKey = dispatchKey;
      lastIframeDispatchTs = Date.now();
      clearTimers();
      lastPopupBounceTs = Date.now();
      chrome.tabs.remove(tabId).catch(() => {});
      restoreUserWindowFocusIfBounced();
      const nextSess = Object.assign({}, sess, {
        phase: 'IFRAME_PRINT',
        pdfTabId: null,
        pdfUrl,
        currentCopy: curCopy,
        printTriggered: false,
        statusMsg: 'PDF captured silently — printing via Iframe (' + curBill + (wantCopies > 1 ? ' Copy ' + curCopy + '/' + wantCopies : '') + ')...',
      });
      saveSession(nextSess);
      chrome.tabs.sendMessage(sess.displayTabId, {
        type: 'BILL_IFRAME_PRINT',
        pdfUrl,
        billNo: curBill,
        copyIndex: curCopy,
        wantCopies,
      }).catch(() => {});
      return;
    }

    if (!alreadySamePdf) {
      const nextSess = Object.assign({}, sess, {
        phase: 'AT_PDF',
        pdfTabId: tabId,
        pdfUrl: pdfUrl || sess.pdfUrl || '',
        printTriggered: false,
        statusMsg: 'PDF Tab detected (' + (curBill || sourceLabel) + ') — triggering Print...',
      });
      saveSession(nextSess);
    }

    if (sourceLabel === 'content' || sourceLabel === 'complete') {
      triggerPrintForPdfTab(tabId, false);
    }
  });
}

function advanceAfterBillHandled(sess, st, reasonMsg, nextLast) {
  const curBill = (sess.queueBills && sess.queueBills[sess.cursor]) || '';
  const pdfToClose = sess.pdfTabId;
  const displayId = sess.displayTabId || sess.manageTabId;
  if (pdfToClose) {
    delete printedPdfTabs[pdfToClose];
    if (st.settings.autoClosePdf) chrome.tabs.remove(pdfToClose).catch(() => {});
  }
  if (displayId) activateTabOnlyIfSafe(displayId, sess);

  const nextCursor = sess.cursor + 1;
  const doneAll = nextCursor >= (sess.queueBills ? sess.queueBills.length : 0);
  const failCount = Array.isArray(sess.failedBills) ? sess.failedBills.length : 0;

  if (doneAll) {
    const okCount = Math.max(0, nextCursor - failCount);
    const deselectSess = Object.assign({}, sess, {
      running: true,
      phase: 'DESELECT_LIST',
      pdfTabId: null,
      pdfUrl: '',
      currentCopy: 1,
      printTriggered: false,
      cursor: nextCursor,
      statusMsg: 'Printed ' + okCount + '/' + nextCursor + ' bill(s)' + (failCount > 0 ? ' · Failed: ' + failCount : '') + ' (Last: ' + (nextLast || st.lastPrintedBillNo || curBill) + ') — returning to list & deselecting...',
    });
    saveSession(deselectSess);
  } else {
    const nextBill = sess.queueBills[nextCursor];
    const useSingleLoop = ((st.settings && st.settings.loopMode) || 'single') === 'single';
    const nextSess = Object.assign({}, sess, {
      running: true,
      phase: useSingleLoop ? 'RETURN_TO_LIST_NEXT' : 'AT_DISPLAY',
      pdfTabId: null,
      pdfUrl: '',
      currentCopy: 1,
      printTriggered: false,
      cursor: nextCursor,
      statusMsg: (reasonMsg ? reasonMsg + ' · ' : '') +
        (useSingleLoop ? 'Returning to list for Next Bill (' : 'Next Bill (') +
        (nextCursor + 1) + '/' + sess.queueBills.length + '): ' + nextBill,
    });
    saveSession(nextSess);
  }
}

function completeCurrentBillAndAdvance(reasonMsg, isManualNext, printVerified) {
  clearTimers();
  getFullState((st) => {
    const sess = Object.assign(defaultSession(), st.session || {});
    if (!sess.running && sess.phase === 'IDLE') return;
    const curBill = (sess.queueBills && sess.queueBills[sess.cursor]) || '';
    const wantCopies = (st.settings && Number(st.settings.copies) === 2) ? 2 : 1;
    const curCopy = Number(sess.currentCopy || 1);
    const compKey = String(sess.cursor) + '::' + curBill + '::' + curCopy;
    if (!isManualNext && lastCompletedBillKey === compKey && Date.now() - lastCompletedBillTs < 2500) {
      return;
    }
    lastCompletedBillKey = compKey;
    lastCompletedBillTs = Date.now();

    // Strict Print Verification: on iframe engine, never mark a bill Printed unless PDF+cw.print() verified!
    if (!isManualNext && st.settings && st.settings.printEngine === 'iframe' && sess.phase === 'IFRAME_PRINT' && printVerified === false) {
      const failReason = 'Print not confirmed sent (' + (reasonMsg || 'unverified') + ')';
      const seqLockOn = !st.settings || st.settings.pauseOnPrintError !== false;
      upsertPersistentFailedBills(
        curBill ? [{ billNo: curBill, reason: failReason, kind: 'error', at: new Date().toISOString() }] : [],
        (mergedFails) => {
          sess.failedBills = mergedFails;
          if (seqLockOn) {
            if (sess.displayTabId) syncSilentPdfOpenGuard(sess.displayTabId, false);
            if (sess.manageTabId) syncSilentPdfOpenGuard(sess.manageTabId, false);
            saveSession(Object.assign({}, sess, {
              running: false,
              phase: 'ERROR_PAUSED',
              statusMsg: '⛔ Verify Failed on ' + (curBill || 'bill') + ' — Sequence Locked! Check printer & Retry.',
            }));
          } else {
            advanceAfterBillHandled(sess, st, '⚠ Failed ' + (curBill || ''), st.lastPrintedBillNo || '');
          }
        }
      );
      return;
    }

    if (!isManualNext && curCopy < wantCopies) {
      const nextCopy = curCopy + 1;
      if (st.settings.printEngine === 'iframe' && sess.phase === 'IFRAME_PRINT' && sess.pdfUrl && sess.displayTabId) {
        const nextSess = Object.assign({}, sess, {
          currentCopy: nextCopy,
          printTriggered: false,
          statusMsg: 'Printing Copy ' + nextCopy + '/' + wantCopies + ' (' + curBill + ')...',
        });
        saveSession(nextSess);
        chrome.tabs.sendMessage(sess.displayTabId, {
          type: 'BILL_IFRAME_PRINT',
          pdfUrl: sess.pdfUrl,
          billNo: curBill,
          copyIndex: nextCopy,
          wantCopies,
        }).catch(() => {});
        return;
      }
      if (sess.pdfTabId) {
        delete printedPdfTabs[sess.pdfTabId];
        const nextSess = Object.assign({}, sess, {
          currentCopy: nextCopy,
          printTriggered: false,
          statusMsg: 'Printing Copy ' + nextCopy + '/' + wantCopies + ' (' + curBill + ')...',
        });
        saveSession(nextSess, () => {
          triggerPrintForPdfTab(sess.pdfTabId, true);
        });
        return;
      }
    }

    const curMeta = (sess.queueMeta && (sess.queueMeta[curBill] || sess.queueMeta[normBill(curBill)])) || {};
    recordPrintedBill(curBill, curMeta, (nextLast, _hist, nextFails) => {
      if (Array.isArray(nextFails)) sess.failedBills = nextFails;
      advanceAfterBillHandled(sess, st, reasonMsg, nextLast);
    });
  });
}

chrome.tabs.onCreated.addListener((tab) => {
  if (!tab || !tab.id) return;
  getFullState((st) => {
    const sess = st.session;
    if (!sess || !sess.running) return;
    if (sess.phase !== 'WAIT_PDF' && sess.phase !== 'AT_DISPLAY') return;
    const isOpenerMatch = !sess.displayTabId || !tab.openerTabId || tab.openerTabId === sess.displayTabId;
    const isRecent = Date.now() - (sess.ts || 0) < 60000;
    const u = String(tab.pendingUrl || tab.url || '');
    if (isBillingPdfUrl(u) || (isOpenerMatch && isRecent && tab.id !== sess.displayTabId)) {
      if (st.settings && st.settings.printEngine === 'iframe') {
        lastPopupBounceTs = Date.now();
      }
      attachPdfTab(tab.id, u, 'created');
    }
  });
});

chrome.tabs.onUpdated.addListener((tabId, changeInfo, tab) => {
  const u = String((changeInfo && changeInfo.url) || (tab && tab.url) || '');
  const isPdf = isBillingPdfUrl(u);
  if (!isPdf && (!changeInfo || changeInfo.status !== 'complete')) return;

  getFullState((st) => {
    const sess = st.session;
    if (!sess || !sess.running) return;
    if (tabId === sess.displayTabId) return;

    if (isPdf && (sess.phase === 'WAIT_PDF' || sess.phase === 'AT_PDF' || sess.phase === 'AT_DISPLAY')) {
      attachPdfTab(tabId, u, changeInfo && changeInfo.status === 'complete' ? 'complete' : 'url');
      return;
    }
    if (changeInfo && changeInfo.status === 'complete' && sess.phase === 'AT_PDF' && sess.pdfTabId === tabId) {
      triggerPrintForPdfTab(tabId, false);
    }
  });
});

chrome.tabs.onRemoved.addListener((tabId) => {
  delete printedPdfTabs[tabId];
  chrome.storage.local.get([KEY_HUD_TABS], (res) => {
    const hudTabs = (res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object') ? Object.assign({}, res[KEY_HUD_TABS]) : {};
    if (hudTabs[tabId]) {
      delete hudTabs[tabId];
      chrome.storage.local.set({ [KEY_HUD_TABS]: hudTabs });
    }
  });
  getFullState((st) => {
    const sess = st.session;
    if (!sess || !sess.running) return;
    if (sess.pdfTabId && sess.pdfTabId === tabId && (sess.phase === 'AT_PDF' || sess.phase === 'WAIT_PDF')) {
      completeCurrentBillAndAdvance('PDF tab closed');
    }
  });
});

chrome.tabs.onActivated.addListener((activeInfo) => {
  if (!activeInfo || !activeInfo.tabId) return;
  getFullState((st) => {
    const sess = st.session;
    if (!sess || !sess.running || sess.phase !== 'AT_PDF') return;
    const displayId = sess.displayTabId || sess.manageTabId;
    if (displayId && activeInfo.tabId === displayId && sess.pdfTabId && Date.now() - (sess.ts || 0) > 2500 && sess.printTriggered) {
      completeCurrentBillAndAdvance('Switched back to Display');
    }
  });
});

function setTabHudState(tabId, open, closeAll, cb) {
  chrome.storage.local.get([KEY_HUD_TABS], (res) => {
    let hudTabs = (res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object') ? Object.assign({}, res[KEY_HUD_TABS]) : {};
    if (closeAll) {
      hudTabs = {};
      chrome.storage.local.set({ [KEY_HUD_TABS]: hudTabs }, () => {
        broadcastAll({ type: 'BILL_HUD_VISIBILITY', open: false, closeAll: true });
        if (cb) cb(false);
      });
      return;
    }
    if (tabId) {
      if (open) hudTabs[tabId] = true;
      else delete hudTabs[tabId];
      chrome.storage.local.set({ [KEY_HUD_TABS]: hudTabs }, () => {
        chrome.tabs.sendMessage(tabId, { type: 'BILL_HUD_VISIBILITY', open: Boolean(open), tabId }).catch(() => {});
        if (cb) cb(Boolean(open));
      });
    } else if (cb) {
      cb(false);
    }
  });
}

chrome.commands.onCommand.addListener((command) => {
  if (command === 'toggle-bill-hud') {
    chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
      const tid = (tabs && tabs[0] && tabs[0].id) ? tabs[0].id : null;
      if (!tid) return;
      chrome.storage.local.get([KEY_HUD_TABS], (res) => {
        const hudTabs = (res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object') ? res[KEY_HUD_TABS] : {};
        const next = !Boolean(hudTabs[tid]);
        setTabHudState(tid, next, false);
      });
    });
  } else if (command === 'next-bill') {
    completeCurrentBillAndAdvance('Next Bill shortcut');
  } else if (command === 'stop-bill-bot') {
    clearTimers();
    getFullState((st) => {
      const sess = Object.assign(defaultSession(), st.session || {}, {
        running: false,
        phase: 'IDLE',
        statusMsg: 'Stopped by Alt+Shift+X',
      });
      saveSession(sess);
    });
  }
});

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (!msg || !msg.type) return false;

  if (msg.type === 'BILL_GET_STATE') {
    const tid = (sender && sender.tab && sender.tab.id) ? sender.tab.id : (msg.tabId || null);
    if (!recoveryCheckedOnBoot) {
      recoveryCheckedOnBoot = true;
      chrome.storage.local.get([KEY_SESSION], (r) => {
        const s = r && r[KEY_SESSION];
        if (s && s.running && Date.now() - Number(s.ts || 0) > 120000) {
          recoverInterruptedSessionIfAny('Powercut / Stale Session', () => getFullState((st) => sendResponse(st), tid));
        } else {
          getFullState((st) => sendResponse(st), tid);
        }
      });
      return true;
    }
    getFullState((st) => sendResponse(st), tid);
    return true;
  }

  if (msg.type === 'BILL_TOGGLE_HUD') {
    const next = Boolean(msg.open);
    const closeAll = Boolean(msg.closeAll || (!next && msg.closeAll !== false));
    if (closeAll) {
      setTabHudState(null, false, true, (v) => sendResponse({ ok: true, open: v }));
      return true;
    }
    const senderTid = (sender && sender.tab && sender.tab.id) ? sender.tab.id : (msg.tabId || null);
    if (senderTid) {
      setTabHudState(senderTid, next, false, (v) => sendResponse({ ok: true, open: v }));
    } else {
      chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
        const activeTid = (tabs && tabs[0] && tabs[0].id) ? tabs[0].id : null;
        setTabHudState(activeTid, next, false, (v) => sendResponse({ ok: true, open: v }));
      });
    }
    return true;
  }

  if (msg.type === 'BILL_SET_LAST_PRINTED') {
    const val = String(msg.billNo || '').trim().toUpperCase();
    const lp = parseBillParts(val);
    chrome.storage.local.get([KEY_FAILED_BILLS, KEY_SESSION, KEY_INTERRUPTED], (res) => {
      const shouldDropByCutoff = (billNo) => {
        if (!lp) return false;
        const bp = parseBillParts(billNo);
        if (!bp) return false;
        if (bp.norm === lp.norm) return true;
        if (bp.prefix === lp.prefix && bp.numStr && lp.numStr) {
          return compareBills(bp.norm, lp.norm) <= 0;
        }
        return false;
      };
      const prevFails = Array.isArray(res[KEY_FAILED_BILLS]) ? res[KEY_FAILED_BILLS] : [];
      const nextFails = prevFails.filter((f) => f && f.billNo && !shouldDropByCutoff(f.billNo));
      const clearedFailed = Math.max(0, prevFails.length - nextFails.length);
      const prevSess = res[KEY_SESSION] && typeof res[KEY_SESSION] === 'object' ? Object.assign({}, res[KEY_SESSION]) : null;
      const update = {
        [KEY_LAST_BILL]: val,
        [KEY_FAILED_BILLS]: nextFails,
      };
      if (prevSess && Array.isArray(prevSess.failedBills)) {
        prevSess.failedBills = prevSess.failedBills.filter((f) => f && f.billNo && !shouldDropByCutoff(f.billNo));
        update[KEY_SESSION] = prevSess;
      }
      const prevIntr = res[KEY_INTERRUPTED] || null;
      if (prevIntr && prevIntr.billNo && shouldDropByCutoff(prevIntr.billNo)) {
        update[KEY_INTERRUPTED] = null;
      }
      chrome.storage.local.set(update, () => {
        broadcastAll({ type: 'BILL_STATE_UPDATED' });
        sendResponse({ ok: true, lastPrintedBillNo: val, clearedFailed });
      });
    });
    return true;
  }

  if (msg.type === 'BILL_RESET_HISTORY') {
    chrome.storage.local.set({ [KEY_LAST_BILL]: '', [KEY_PRINTED]: [] }, () => {
      broadcastAll({ type: 'BILL_STATE_UPDATED' });
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'BILL_RESTORE_BACKUP') {
    const bkp = (msg.backup && typeof msg.backup === 'object') ? msg.backup : {};
    chrome.storage.local.get([KEY_LAST_BILL, KEY_PRINTED, KEY_SETTINGS], (res) => {
      const update = {};
      let restored = false;
      const curLast = String(res[KEY_LAST_BILL] || '').trim().toUpperCase();
      const bkpLast = String(bkp.lastPrintedBillNo || '').trim().toUpperCase();
      const curHist = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
      const bkpHist = Array.isArray(bkp.printedHistory) ? bkp.printedHistory.filter((h) => h && h.billNo).slice(-1000) : [];

      // Merge printed history (never lose older printed bills after extension update / reload)
      if (bkpHist.length > 0 && !bkp.manualResetAt) {
        const seen = {};
        const merged = [];
        curHist.concat(bkpHist).forEach((h) => {
          if (!h || !h.billNo) return;
          const nb = normBill(h.billNo);
          if (!nb || seen[nb]) return;
          seen[nb] = true;
          merged.push(h);
        });
        if (merged.length > curHist.length) {
          update[KEY_PRINTED] = merged.slice(-2000);
          restored = true;
        }
      }

      // Restore higher cutoff (respecting intentional manual Reset / Set timestamps)
      if (bkpLast && (!curLast || (!bkp.manualCutoffAt && compareBills(bkpLast, curLast) > 0))) {
        update[KEY_LAST_BILL] = bkpLast;
        restored = true;
      }

      const prevSet = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {});
      const nextSet = Object.assign({}, prevSet);
      let settingsChanged = false;
      const curCb = String(prevSet.lockedCreatedBy || '').trim();
      const bkpCb = String(bkp.lockedCreatedBy || '').trim();
      if (!curCb && bkpCb) {
        nextSet.lockedCreatedBy = bkpCb;
        settingsChanged = true;
      }
      if (bkp.autoStartPrintAfterGoV31 === true && typeof bkp.autoStartPrintAfterGo === 'boolean' && prevSet.autoStartPrintAfterGo !== bkp.autoStartPrintAfterGo && curHist.length === 0 && !curLast) {
        nextSet.autoStartPrintAfterGo = bkp.autoStartPrintAfterGo;
        settingsChanged = true;
      }
      if (settingsChanged) {
        update[KEY_SETTINGS] = nextSet;
        restored = true;
      }

      if (!restored) {
        sendResponse({ ok: true, restored: false });
        return;
      }
      chrome.storage.local.set(update, () => {
        broadcastAll({ type: 'BILL_STATE_UPDATED' });
        sendResponse({ ok: true, restored: true });
      });
    });
    return true;
  }

  if (msg.type === 'BILL_UPDATE_SETTINGS') {
    chrome.storage.local.get([KEY_SETTINGS], (res) => {
      const prevSet = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {});
      const incoming = msg.settings || {};
      const nextStyle = incoming.hudStyle
        ? Object.assign(defaultHudStyleBg(), prevSet.hudStyle || {}, incoming.hudStyle)
        : (prevSet.hudStyle || defaultHudStyleBg());
      const merged = Object.assign(prevSet, incoming, { hudStyle: nextStyle });
      chrome.storage.local.set({ [KEY_SETTINGS]: merged }, () => {
        broadcastAll({ type: 'BILL_STATE_UPDATED' });
        sendResponse({ ok: true, settings: merged });
      });
    });
    return true;
  }

  if (msg.type === 'BILL_PUSH_NOW') {
    chrome.storage.local.get([KEY_PRINTED], (res) => {
      const hist = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
      broadcastAll({ type: 'BILL_PUSH_TO_APP', entries: hist.slice(-300), force: true });
      sendResponse({ ok: true, count: hist.length });
    });
    return true;
  }

  if (msg.type === 'BILL_SAVE_CAL') {
    chrome.storage.local.get([KEY_CAL], (res) => {
      const cal = res[KEY_CAL] || {};
      const host = msg.host || 'default';
      cal[host] = Object.assign({}, cal[host] || {}, msg.fields || {});
      chrome.storage.local.set({ [KEY_CAL]: cal }, () => {
        broadcastAll({ type: 'BILL_STATE_UPDATED' });
        sendResponse({ ok: true, calibration: cal });
      });
    });
    return true;
  }

  if (msg.type === 'BILL_RESET_CAL') {
    chrome.storage.local.get([KEY_CAL], (res) => {
      const cal = res[KEY_CAL] || {};
      if (msg.host) delete cal[msg.host];
      chrome.storage.local.set({ [KEY_CAL]: cal }, () => {
        broadcastAll({ type: 'BILL_STATE_UPDATED' });
        sendResponse({ ok: true });
      });
    });
    return true;
  }

  if (msg.type === 'BILL_IMPORT_BACKUP') {
    const b = (msg.backup && typeof msg.backup === 'object') ? msg.backup : {};
    chrome.storage.local.get([KEY_SETTINGS, KEY_CAL], (res) => {
      const nextCal = (b.calibration && typeof b.calibration === 'object') ? b.calibration : (res[KEY_CAL] || {});
      const nextSet = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {}, (b.settings && typeof b.settings === 'object') ? b.settings : {});
      chrome.storage.local.set({ [KEY_CAL]: nextCal, [KEY_SETTINGS]: nextSet }, () => {
        broadcastAll({ type: 'BILL_STATE_UPDATED' });
        sendResponse({ ok: true });
      });
    });
    return true;
  }

  if (msg.type === 'BILL_POP_OUT_WINDOW') {
    const tid = (sender && sender.tab && sender.tab.id) ? sender.tab.id : (msg.tabId || null);
    if (!tid) {
      sendResponse({ ok: false });
      return false;
    }
    maybePopOutTabToOwnWindow(tid, (winId) => {
      if (winId) {
        trackedPrintWindowId = winId;
        getFullState((st) => {
          const cur = Object.assign(defaultSession(), st.session || {}, { printWindowId: winId });
          saveSession(cur, () => sendResponse({ ok: true, windowId: winId }));
        });
      } else {
        sendResponse({ ok: false });
      }
    });
    return true;
  }

  if (msg.type === 'BILL_REMOTE_ACTION') {
    const cmd = String(msg.cmd || '');
    const extra = (msg.extra && typeof msg.extra === 'object') ? msg.extra : {};
    const wantFocus = extra.focusTab !== false;
    if (cmd === 'sync_app') {
      chrome.storage.local.get([KEY_PRINTED], (res) => {
        const hist = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
        broadcastAll({ type: 'BILL_PUSH_TO_APP', entries: hist.slice(-300), force: true });
        sendResponse({ ok: true, count: hist.length });
      });
      return true;
    }
    chrome.tabs.query({}, (tabs) => {
      const list = (tabs || []).filter((t) => t && t.id && /s4hana|sap\\.com|BillingDocument|manageBilling/i.test(String(t.url || '')));
      const listTab = list.find((t) => !/BillingDocument-display/i.test(String(t.url || ''))) || list[0] || null;
      if (!listTab || !listTab.id) {
        if (cmd === 'go_scan' || cmd === 'auto_print' || cmd === 'open_tab') {
          const anySap = (tabs || []).find((t) => t && t.url && /s4hana|sap\\.com/i.test(String(t.url)));
          const base = anySap && /^https?:/i.test(String(anySap.url))
            ? String(anySap.url).split('#')[0]
            : 'https://my423196.s4hana.cloud.sap/ui';
          chrome.tabs.create({ url: base + '#BillingDocument-manage', active: wantFocus }, () => {
            void chrome.runtime.lastError;
            sendResponse({ ok: true, openedNew: true });
          });
          return;
        }
        sendResponse({ ok: false, error: 'Manage Billing SAP tab open nahi mila.' });
        return;
      }
      if (cmd === 'pop_out') {
        maybePopOutTabToOwnWindow(listTab.id, (winId) => {
          if (winId) {
            trackedPrintWindowId = winId;
            getFullState((st) => {
              const cur = Object.assign(defaultSession(), st.session || {}, { printWindowId: winId });
              saveSession(cur, () => sendResponse({ ok: true, windowId: winId }));
            });
          } else {
            sendResponse({ ok: false });
          }
        });
        return;
      }
      if (wantFocus && (cmd === 'go_scan' || cmd === 'auto_print' || cmd === 'retry_failed' || cmd === 'open_tab')) {
        try { chrome.tabs.update(listTab.id, { active: true }); } catch (e) {}
        try { if (listTab.windowId) chrome.windows.update(listTab.windowId, { focused: true }); } catch (e) {}
      }
      if (cmd !== 'open_tab') {
        chrome.tabs.sendMessage(listTab.id, { type: 'BILL_EXEC_REMOTE_ACTION', cmd, extra }).catch(() => {});
      }
      sendResponse({ ok: true, tabId: listTab.id });
    });
    return true;
  }

  if (msg.type === 'BILL_CAPTURED_PDF_URL') {
    const pdfUrl = String(msg.pdfUrl || '').trim();
    if (!pdfUrl) {
      sendResponse({ ok: false });
      return false;
    }
    getFullState((st) => {
      const sess = st.session;
      if (!sess || !sess.running) {
        sendResponse({ ok: false });
        return;
      }
      if (sess.phase !== 'WAIT_PDF' && sess.phase !== 'AT_DISPLAY') {
        sendResponse({ ok: false });
        return;
      }
      const displayId = sess.displayTabId || (sender && sender.tab && sender.tab.id) || null;
      if (!displayId) {
        sendResponse({ ok: false });
        return;
      }
      clearTimers();
      const curBill = (sess.queueBills && sess.queueBills[sess.cursor]) || extractBillFromUrl(pdfUrl) || '';
      const wantCopies = (st.settings && Number(st.settings.copies) === 2) ? 2 : 1;
      const curCopy = Number(sess.currentCopy || 1);
      const dispatchKey = String(sess.cursor) + '::' + curBill + '::' + curCopy + '::' + pdfUrl;
      if ((sess.phase === 'IFRAME_PRINT' && sess.pdfUrl === pdfUrl) || (lastIframeDispatchKey === dispatchKey && Date.now() - lastIframeDispatchTs < 12000)) {
        sendResponse({ ok: true, deduped: true });
        return;
      }
      lastIframeDispatchKey = dispatchKey;
      lastIframeDispatchTs = Date.now();
      const nextSess = Object.assign({}, sess, {
        phase: 'IFRAME_PRINT',
        pdfTabId: null,
        pdfUrl,
        currentCopy: curCopy,
        printTriggered: false,
        statusMsg: 'PDF silent capture — printing (' + curBill + (wantCopies > 1 ? ' Copy ' + curCopy + '/' + wantCopies : '') + ')...',
      });
      saveSession(nextSess, () => {
        chrome.tabs.sendMessage(displayId, {
          type: 'BILL_IFRAME_PRINT',
          pdfUrl,
          billNo: curBill,
          copyIndex: curCopy,
          wantCopies,
        }).catch(() => {});
        sendResponse({ ok: true });
      });
    });
    return true;
  }

  if (msg.type === 'BILL_START_SESSION') {
    clearTimers();
    lastIframeDispatchKey = '';
    lastIframeDispatchTs = 0;
    lastCompletedBillKey = '';
    lastCompletedBillTs = 0;
    const tabId = (sender && sender.tab && sender.tab.id) ? sender.tab.id : null;
    getFullState((st) => {
      const hist = Array.isArray(st.printedHistory) ? st.printedHistory : [];
      const failsList = Array.isArray(st.failedBills) ? st.failedBills : [];
      const cutoffParts = parseBillParts(st.lastPrintedBillNo);
      const isAtOrBelowCutoff = (billNo) => {
        if (!cutoffParts) return false;
        const bp = parseBillParts(billNo);
        if (!bp) return false;
        if (failsList.some((f) => f && normBill(f.billNo) === bp.norm)) return false;
        if (bp.prefix === cutoffParts.prefix && bp.numStr && cutoffParts.numStr) {
          return compareBills(bp.norm, cutoffParts.norm) <= 0;
        }
        return bp.norm === cutoffParts.norm;
      };
      const reprintNorms = (msg.reprintNorms && typeof msg.reprintNorms === 'object') ? msg.reprintNorms : {};
      const allowReprintAll = Boolean(msg.allowReprint);
      const rawQueue = Array.isArray(msg.queueBills) ? msg.queueBills : [];
      // Anti-double-print filter: strip bills already printed OR at/below Last Printed cutoff unless explicitly opted for reprint!
      const filteredQueue = rawQueue.filter((b) => {
        const nb = normBill(b);
        if (!nb) return false;
        if (allowReprintAll || reprintNorms[nb]) return true;
        if (isBillInHistoryList(hist, b)) return false;
        if (isAtOrBelowCutoff(b)) return false;
        return true;
      });
      if (rawQueue.length > 0 && filteredQueue.length === 0) {
        const nextSess = Object.assign(defaultSession(), st.session || {}, {
          running: false,
          phase: 'IDLE',
          statusMsg: '⚠ Selected bills pehle hi print ho chuke hain — Double-Print blocked!',
        });
        saveSession(nextSess, (saved) => sendResponse({ ok: false, blockedDoublePrint: true, session: saved }));
        return;
      }
      // Keep persistent failed list intact until each bill completes printing inside recordPrintedBill!
      const keepFailed = Array.isArray(st.failedBills) ? st.failedBills : [];
      const wantOwnWin = Boolean(st.settings && st.settings.keepInOwnWindow === true);
      const useSilentIframe = !st.settings || st.settings.printEngine === 'iframe';
      const startWithWin = (winId) => {
        trackedPrintWindowId = winId || null;
        if (tabId) syncSilentPdfOpenGuard(tabId, useSilentIframe);
        const nextSess = Object.assign(defaultSession(), {
          running: true,
          phase: msg.phase || 'WAIT_LIST',
          runMode: msg.runMode || 'from_go',
          manageTabId: msg.manageTabId || tabId,
          displayTabId: msg.displayTabId || tabId,
          printWindowId: winId || null,
          pdfTabId: null,
          pdfUrl: '',
          listRouteHash: String(msg.listRouteHash || '').trim(),
          printTriggered: false,
          currentCopy: 1,
          queueBills: filteredQueue,
          reprintNorms,
          queueMeta: (msg.queueMeta && typeof msg.queueMeta === 'object') ? msg.queueMeta : {},
          failedBills: keepFailed,
          cursor: 0,
          goWaitMinTs: Number(msg.goWaitMinTs || 0),
          statusMsg: msg.statusMsg || 'Starting Billing Print loop...',
        });
        saveSession(nextSess, (saved) => sendResponse({ ok: true, session: saved }));
      };
      if (wantOwnWin && msg.autoPopOut === true && tabId) {
        maybePopOutTabToOwnWindow(tabId, (winId) => startWithWin(winId));
      } else {
        startWithWin(wantOwnWin && st.session && st.session.printWindowId ? st.session.printWindowId : null);
      }
    });
    return true;
  }

  if (msg.type === 'BILL_PATCH_SESSION') {
    getFullState((st) => {
      const cur = Object.assign(defaultSession(), st.session || {});
      const tabId = (sender && sender.tab && sender.tab.id) ? sender.tab.id : null;
      const patched = Object.assign(cur, msg.patch || {});
      if (msg.bindDisplayTab && tabId) patched.displayTabId = tabId;
      if (msg.listRouteHash) patched.listRouteHash = String(msg.listRouteHash).trim();
      if (patched.printWindowId) trackedPrintWindowId = patched.printWindowId;
      if (patched.phase === 'WAIT_PDF' && st.settings && st.settings.printEngine === 'iframe') {
        captureCurrentFocusedUserWindow();
        if (patched.displayTabId) syncSilentPdfOpenGuard(patched.displayTabId, true);
      }
      saveSession(patched, (saved) => sendResponse({ ok: true, session: saved }));
    });
    return true;
  }

  if (msg.type === 'BILL_STOP_SESSION') {
    clearTimers();
    getFullState((st) => {
      if (st.session && st.session.displayTabId) syncSilentPdfOpenGuard(st.session.displayTabId, false);
      if (st.session && st.session.manageTabId) syncSilentPdfOpenGuard(st.session.manageTabId, false);
      const reasonText = String(msg.reason || 'Stopped.');
      const curIdx = Number((st.session && st.session.cursor) || 0);
      const curQueue = (st.session && Array.isArray(st.session.queueBills)) ? st.session.queueBills : [];
      const hist = Array.isArray(st.printedHistory) ? st.printedHistory : [];
      // If user stops mid-queue (e.g. paper empty / manual pause), preserve unprinted bills into KEY_FAILED_BILLS!
      const isIncompleteStop = Boolean(st.session && st.session.running && msg.phase !== 'DONE' && curIdx < curQueue.length);
      const finalizeStop = (latestFails) => {
        const nextSess = Object.assign(defaultSession(), st.session || {}, {
          running: false,
          phase: msg.phase || 'IDLE',
          pdfTabId: null,
          printTriggered: false,
          failedBills: Array.isArray(latestFails) ? latestFails : (st.failedBills || []),
          statusMsg: reasonText,
        });
        const alertsOn = !st.settings || st.settings.soundAlerts !== false;
        const isManual = /Stopped by user|Stopped by Esc|Stopped by Alt|Auto-Print OFF/i.test(reasonText);
        if (alertsOn && !isManual && msg.reason && msg.phase !== 'SELECT_DONE') {
          const isDone = msg.phase === 'DONE' || /^DONE!/i.test(reasonText);
          const kind = isDone ? 'done' : 'warn';
          const title = isDone ? '🖨️ Bill Print Bot Complete' : '⚠️ Bill Print Bot Paused';
          try {
            if (chrome.notifications && chrome.notifications.create) {
              chrome.notifications.create('gd_bill_' + Date.now(), {
                type: 'basic',
                iconUrl: chrome.runtime.getURL('icon.png'),
                title,
                message: reasonText.slice(0, 220),
                priority: isDone ? 1 : 2,
              }, () => { void chrome.runtime.lastError; });
            }
          } catch (e) {}
          const targetTid = (st.session && (st.session.displayTabId || st.session.manageTabId)) || null;
          if (targetTid) {
            chrome.tabs.sendMessage(targetTid, { type: 'BILL_PLAY_ALERT', kind }).catch(() => {});
          } else {
            broadcastAll({ type: 'BILL_PLAY_ALERT', kind });
          }
        }
        saveSession(nextSess, (saved) => sendResponse({ ok: true, session: saved }));
      };
      if (isIncompleteStop) {
        const unprinted = curQueue.slice(curIdx).filter((b) => b && !isBillInHistoryList(hist, b));
        if (unprinted.length > 0) {
          const entries = unprinted.map((b, i) => ({
            billNo: b,
            reason: i === 0 ? ('Paused mid-print: ' + reasonText) : 'Pending when paused/stopped',
            kind: 'skipped',
            at: new Date().toISOString(),
          }));
          upsertPersistentFailedBills(entries, finalizeStop);
          return;
        }
      }
      finalizeStop(st.failedBills || []);
    });
    return true;
  }

  if (msg.type === 'BILL_PDF_TAB_READY') {
    const tabId = (sender && sender.tab && sender.tab.id) ? sender.tab.id : null;
    if (tabId) {
      attachPdfTab(tabId, msg.url || (sender && sender.tab && sender.tab.url) || '', 'content');
    }
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'BILL_PRINT_NOW') {
    const tabId = (sender && sender.tab && sender.tab.id) ? sender.tab.id : null;
    if (tabId) triggerPrintForPdfTab(tabId, true);
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'BILL_AFTERPRINT' || msg.type === 'BILL_MARK_DONE_NEXT') {
    completeCurrentBillAndAdvance(msg.reason || 'Printed', msg.type === 'BILL_MARK_DONE_NEXT', msg.printVerified);
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'BILL_REPORT_FAILURE') {
    clearTimers();
    getFullState((st) => {
      const sess = Object.assign(defaultSession(), st.session || {});
      if (!sess.running) {
        sendResponse({ ok: false });
        return;
      }
      const curBill = String(msg.billNo || (sess.queueBills && sess.queueBills[sess.cursor]) || '').trim().toUpperCase();
      const reason = String(msg.reason || 'PDF print failed').slice(0, 120);
      const seqLockOn = !st.settings || st.settings.pauseOnPrintError !== false;
      upsertPersistentFailedBills(
        curBill ? [{ billNo: curBill, reason, kind: 'error', at: new Date().toISOString() }] : [],
        (mergedFails) => {
          sess.failedBills = mergedFails;
          if (seqLockOn) {
            if (sess.displayTabId) syncSilentPdfOpenGuard(sess.displayTabId, false);
            if (sess.manageTabId) syncSilentPdfOpenGuard(sess.manageTabId, false);
            const pauseMsg = '⏸ Sequence Lock: Bill ' + (curBill || 'bill') + ' par error (' + reason + ') — aage skip nahi kiya. Printer/paper check karke Retry Unprinted dabayein.';
            const pausedSess = Object.assign({}, sess, {
              running: false,
              phase: 'IDLE',
              pdfTabId: null,
              pdfUrl: '',
              printTriggered: false,
              failedBills: mergedFails,
              statusMsg: pauseMsg,
            });
            try {
              if (chrome.notifications && chrome.notifications.create) {
                chrome.notifications.create('gd_bill_err_' + Date.now(), {
                  type: 'basic',
                  iconUrl: chrome.runtime.getURL('icon.png'),
                  title: '⏸ Bill Print Sequence Lock',
                  message: pauseMsg.slice(0, 220),
                  priority: 2,
                }, () => { void chrome.runtime.lastError; });
              }
            } catch (e) {}
            const targetTid = sess.displayTabId || sess.manageTabId || null;
            if (targetTid) chrome.tabs.sendMessage(targetTid, { type: 'BILL_PLAY_ALERT', kind: 'warn' }).catch(() => {});
            saveSession(pausedSess, () => sendResponse({ ok: true, pausedBySequenceLock: true }));
          } else {
            advanceAfterBillHandled(sess, st, 'Skipped ' + (curBill || 'bill') + ' (' + reason + ')', st.lastPrintedBillNo);
            sendResponse({ ok: true });
          }
        }
      );
    });
    return true;
  }

  if (msg.type === 'BILL_MARK_FAILED_PRINTED') {
    const bNo = String(msg.billNo || '').trim().toUpperCase();
    if (!bNo) {
      sendResponse({ ok: false });
      return false;
    }
    recordPrintedBill(bNo, msg.meta || {}, (_nextLast, _hist, nextFails) => {
      getFullState((st) => {
        const sess = Object.assign(defaultSession(), st.session || {}, {
          failedBills: Array.isArray(nextFails) ? nextFails : (st.failedBills || []),
          statusMsg: bNo + ' marked PRINTED (double-print blocked).',
        });
        saveSession(sess, () => sendResponse({ ok: true }));
      });
    });
    return true;
  }

  if (msg.type === 'BILL_CLEAR_FAILED') {
    chrome.storage.local.set({ [KEY_FAILED_BILLS]: [], [KEY_INTERRUPTED]: null }, () => {
      getFullState((st) => {
        const sess = Object.assign(defaultSession(), st.session || {});
        sess.failedBills = [];
        saveSession(sess, () => sendResponse({ ok: true }));
      });
    });
    return true;
  }

  if (msg.type === 'BILL_BUSY_PING') {
    chrome.storage.local.get([KEY_SESSION], (res) => {
      const cur = Object.assign(defaultSession(), res[KEY_SESSION] || {});
      if (!cur.running) {
        sendResponse({ ok: false });
        return;
      }
      cur.ts = Date.now();
      if (msg.statusMsg) cur.statusMsg = msg.statusMsg;
      chrome.storage.local.set({ [KEY_SESSION]: cur }, () => {
        sendResponse({ ok: true });
      });
    });
    return true;
  }

  return false;
});
`;

const EXT_BILL_POPUP_HTML = `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <title>GaadiDispatch Bill Print Bot</title>
  <link rel="stylesheet" href="popup.css" />
</head>
<body>
  <div class="wrap">
    <div class="hdr">
      <div>
        <div class="title">GD · Billing Print Bot v3.4</div>
        <div class="sub">Sequence Lock · Same-Tab Safe · Created-By Guard</div>
      </div>
      <span id="badge" class="badge">Idle</span>
    </div>

    <div class="card">
      <div class="lbl">Last Printed Memory</div>
      <div id="lastInfo" class="summary">Last Printed: None</div>
      <div class="row gap">
        <button id="btnShowHud" class="btn primary">Open Bot Panel (Alt+Shift+P)</button>
        <button id="btnResetMem" class="btn danger">Reset</button>
      </div>
    </div>

    <div class="card">
      <div class="lbl">100% Zero-Click Print Tip (--kiosk-printing)</div>
      <div class="tip">
        Chrome/Edge shortcut target me <b>--kiosk-printing</b> jodne se Print dialog bina Enter dabaye sidha default printer par print hota hai &amp; tab auto-switch ho jata hai.
      </div>
      <button id="btnResetCal" class="btn">Reset Button Calibration</button>
    </div>

    <div id="msg" class="msg"></div>
  </div>
  <script src="popup.js"></script>
</body>
</html>
`;

const EXT_BILL_POPUP_CSS = `body {
  margin: 0;
  font-family: "Segoe UI", system-ui, sans-serif;
  background: #f8fafc;
  color: #0f172a;
  width: 320px;
  font-size: 12px;
}
.wrap { padding: 10px; display: flex; flex-direction: column; gap: 8px; }
.hdr {
  background: #0f172a;
  color: #fff;
  padding: 9px 11px;
  border-radius: 8px;
  display: flex;
  align-items: center;
  justify-content: space-between;
}
.title { font-weight: 700; font-size: 13px; }
.sub { font-size: 10px; color: #94a3b8; }
.badge { font-size: 10px; font-weight: 700; padding: 2px 7px; border-radius: 99px; background: #334155; color: #fff; }
.badge.run { background: #059669; }
.card { background: #fff; border: 1px solid #cbd5e1; border-radius: 8px; padding: 8px 10px; display: flex; flex-direction: column; gap: 6px; }
.lbl { font-size: 11px; font-weight: 700; color: #334155; }
.summary { background: #eff6ff; border: 1px solid #bfdbfe; border-radius: 6px; padding: 6px; font-size: 11px; line-height: 1.4; white-space: pre-line; }
.tip { font-size: 10.5px; color: #475569; line-height: 1.4; }
.row.gap { display: flex; gap: 6px; }
.btn { flex: 1; padding: 6px 8px; border: 1px solid #cbd5e1; border-radius: 6px; background: #f8fafc; color: #0f172a; font-size: 11px; font-weight: 600; cursor: pointer; }
.btn.primary { background: #1d4ed8; color: #fff; border-color: #1e40af; }
.btn.danger { flex: 0 0 auto; background: #fef2f2; color: #b91c1c; border-color: #fecaca; }
.msg { font-size: 11px; font-weight: 600; color: #047857; min-height: 14px; }
`;

const EXT_BILL_POPUP_JS = `function send(msg) {
  return new Promise((resolve) => chrome.runtime.sendMessage(msg, resolve));
}

async function render() {
  const st = await send({ type: 'BILL_GET_STATE' });
  const badge = document.getElementById('badge');
  const lastInfo = document.getElementById('lastInfo');
  const sess = (st && st.session) || {};
  badge.textContent = sess.running ? 'Running' : 'Idle';
  badge.className = sess.running ? 'badge run' : 'badge';

  const count = (st && Array.isArray(st.printedHistory)) ? st.printedHistory.length : 0;
  lastInfo.textContent =
    'Last Printed Bill: ' + ((st && st.lastPrintedBillNo) ? st.lastPrintedBillNo : 'None') +
    '\\nTotal Printed History: ' + count +
    (sess.running ? ('\\nQueue: ' + ((sess.cursor || 0) + 1) + '/' + (sess.queueBills ? sess.queueBills.length : 0)) : '');
}

document.getElementById('btnShowHud').addEventListener('click', async () => {
  await send({ type: 'BILL_TOGGLE_HUD', open: true });
  window.close();
});

document.getElementById('btnResetMem').addEventListener('click', async () => {
  await send({ type: 'BILL_RESET_HISTORY' });
  document.getElementById('msg').textContent = 'Printed memory cleared.';
  render();
});

document.getElementById('btnResetCal').addEventListener('click', () => {
  chrome.tabs.query({ active: true, currentWindow: true }, async (tabs) => {
    let host = 'default';
    try { if (tabs[0] && tabs[0].url) host = new URL(tabs[0].url).host; } catch (e) {}
    await send({ type: 'BILL_RESET_CAL', host });
    document.getElementById('msg').textContent = 'Calibration reset for ' + host;
  });
});

render();
`;

const EXT_BILL_CONTENT_JS = `// GaadiDispatch SAP Fiori Manage Billing Documents Bulk Print Bot v3.4
(function () {
  if (window.__GD_BILL_PRINT_BOT_V2_6__) return;
  window.__GD_BILL_PRINT_BOT_V2_6__ = true;

  const IS_TOP = window.self === window.top;
  const HOST_KEY = (() => {
    try { return window.location.host || 'default'; } catch (e) { return 'default'; }
  })();
  const IS_SAP_PAGE = (() => {
    try {
      const u = String(window.location.href || '');
      return /s4hana|sap\\.com|sap\\.corp|fiori|webgui|billingdocument/i.test(u);
    } catch (e) { return false; }
  })();
  const CAN_BRIDGE_APP = !IS_SAP_PAGE && (
    IS_TOP ||
    /run\\.app|localhost|127\\.0\\.0\\.1|gaadidispatch|firebaseapp\\.com|web\\.app|pages\\.dev|vercel\\.app/i.test(HOST_KEY) ||
    /GaadiDispatch/i.test(String(document.title || ''))
  );

  let reprintApprovedMap = {};
  let state = {
    lastPrintedBillNo: '',
    printedHistory: [],
    failedBills: [],
    interrupted: null,
    session: { running: false, phase: 'IDLE', queueBills: [], queueMeta: {}, failedBills: [], currentCopy: 1, cursor: 0, statusMsg: 'Ready' },
    hudOpen: false,
    calibration: {},
    settings: {
      autoClosePdf: true,
      autoReturnSec: 2,
      printEngine: 'iframe',
      loopMode: 'single',
      soundAlerts: true,
      autoPrintOnGo: false,
      autoStartPrintAfterGo: false,
      migratedGoOffV32: true,
      keepInOwnWindow: false,
      spoolCooldownMs: 1500,
      pauseOnPrintError: true,
      requireCreatedByFilter: true,
      requireVehicleNo: true,
      lockedCreatedBy: '',
      copies: 1,
      rangeEnabled: false,
      rangeFrom: '',
      rangeTo: '',
      hudWidth: 344,
      hudStyle: { theme: 'light', density: 'normal', opacity: 1, dock: 'right', collapsed: false, showCal: true, posLeft: null, posTop: null },
    },
  };
  let billAudioCtx = null;
  let designDrawerOpen = false;
  let lastAppPushSig = '';

  function playBillAlertSound(kind) {
    if (state.settings && state.settings.soundAlerts === false) return;
    try {
      const Ctor = window.AudioContext || window.webkitAudioContext;
      if (!Ctor) return;
      if (!billAudioCtx || billAudioCtx.state === 'closed') billAudioCtx = new Ctor();
      if (billAudioCtx.state === 'suspended') void billAudioCtx.resume().catch(() => {});
      const ctx = billAudioCtx;
      const now = ctx.currentTime;
      const steps = kind === 'done'
        ? [{ f: 523.25, d: 0.11, o: 0 }, { f: 659.25, d: 0.11, o: 0.11 }, { f: 783.99, d: 0.18, o: 0.22 }]
        : [{ f: 440, d: 0.14, o: 0 }, { f: 349.23, d: 0.2, o: 0.15 }];
      for (let i = 0; i < steps.length; i++) {
        const st = steps[i];
        const osc = ctx.createOscillator();
        const gain = ctx.createGain();
        osc.type = 'sine';
        osc.frequency.setValueAtTime(st.f, now + st.o);
        gain.gain.setValueAtTime(0.001, now + st.o);
        gain.gain.exponentialRampToValueAtTime(0.14, now + st.o + 0.02);
        gain.gain.exponentialRampToValueAtTime(0.001, now + st.o + st.d);
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start(now + st.o);
        osc.stop(now + st.o + st.d + 0.02);
      }
    } catch (e) {}
  }

  let scannedRows = []; // [{ billNo, norm, isNew, rowEl, chkEl }]
  let selectedMap = {}; // { [norm]: boolean }
  let pickMode = null;
  let hudEl = null;
  let ui = null;
  let loopTimer = null;
  let tickBusy = false;
  let lastActionTs = 0;
  let sidebarClickTs = 0;
  let sidebarClickedFor = '';
  let backAttempted = false;
  let backAttemptCount = 0;
  let historyBackTried = false;
  let savedManageListHash = '';
  let leftDisplayTs = 0;
  let backStartHash = '';
  let botClickingGo = false;
  let autoGoTriggerTimer = null;
  let localStatus = 'Ready — Auto-Go ON · Alt+Shift+P (Panel) · Esc (Stop)';
  let pdfReported = false;
  let lastIframeJobSig = '';
  let lastIframeJobTs = 0;
  let lastBusyPingTs = 0;

  let sidebarMissCount = 0;

  const BTN_SEL = 'button, [role="button"], [ct="B"], [class*="sapMBtn"], [class*="lsButton"], [class*="urBtn"]';

  function send(msg) {
    return new Promise((resolve) => {
      let done = false;
      const finish = (v) => {
        if (done) return;
        done = true;
        resolve(v);
      };
      const timer = setTimeout(() => finish(null), 7000);
      try {
        chrome.runtime.sendMessage(msg, (r) => {
          clearTimeout(timer);
          void chrome.runtime.lastError;
          finish(r);
        });
      } catch (e) {
        clearTimeout(timer);
        finish(null);
      }
    });
  }

  function delay(ms) {
    return new Promise((r) => setTimeout(r, ms));
  }

  function parseBillParts(raw) {
    const s = String(raw || '').trim().toUpperCase().replace(/\\s+/g, '');
    if (!s) return null;
    const m = s.match(/^([A-Z]{0,6})(\\d+)$/);
    if (!m) return { raw: s, norm: s, prefix: s, numStr: '' };
    const prefix = m[1] || '';
    const numStr = (m[2] || '').replace(/^0+/, '') || '0';
    return { raw: s, norm: prefix + numStr, prefix, numStr };
  }

  function normBill(raw) {
    const p = parseBillParts(raw);
    return p ? p.norm : '';
  }

  function compareBills(a, b) {
    const pa = parseBillParts(a);
    const pb = parseBillParts(b);
    if (!pa && !pb) return 0;
    if (!pa) return -1;
    if (!pb) return 1;
    if (pa.prefix === pb.prefix && pa.numStr && pb.numStr) {
      try {
        const ba = BigInt(pa.numStr);
        const bb = BigInt(pb.numStr);
        return ba < bb ? -1 : ba > bb ? 1 : 0;
      } catch (e) {
        const na = Number(pa.numStr);
        const nb = Number(pb.numStr);
        return na < nb ? -1 : na > nb ? 1 : 0;
      }
    }
    return pa.norm.localeCompare(pb.norm);
  }

  function isBillingPdfPage() {
    try {
      const u = String(window.location.href || '');
      if (document.contentType === 'application/pdf') return true;
      if (/CA_OC_OUTPUT_REQUEST_SRV/i.test(u)) return true;
      if (/ApplObjectType=['"]?BILLING_DOCUMENT/i.test(u)) return true;
      if (/\\.pdf(?:[?#]|$)/i.test(u)) return true;
      if (document.querySelector('embed[type="application/pdf"]')) return true;
    } catch (e) {}
    return false;
  }

  function isOnDetailDisplayRoute() {
    try {
      // SAP S/4HANA Cloud F0797 uses /master/display/, /detail/display/, and /object/display/
      const h = String(window.location.hash || window.location.href || '');
      if (/\\/(?:master|detail|object)\\/display(?:\\/|$|\\?)/i.test(h)) return true;
      if (/BillingDocument-display/i.test(h)) return true;
      if (!/billingdocument[-_]?manage/i.test(h) && Boolean(findPreviewBtn())) return true;
    } catch (e) {}
    return false;
  }

  function isOnManageBillingListRoute() {
    try {
      const u = String(window.location.hash || window.location.href || '');
      return /billingdocument[-_]?manage/i.test(u) && !isOnDetailDisplayRoute();
    } catch (e) { return false; }
  }

  function captureManageListHash() {
    try {
      const h = String(window.location.hash || '');
      if (h && /billingdocument[-_]?manage/i.test(h) && !/\\/(?:master|detail|object)\\/display/i.test(h)) {
        savedManageListHash = h;
      }
    } catch (e) {}
    return savedManageListHash;
  }

  function buildFilterSafeManageListHash(sess) {
    try {
      const checkSafe = (h) => {
        const s = String(h || '').trim();
        if (!s || !/billingdocument[-_]?manage/i.test(s)) return '';
        if (/\\/(?:master|detail|object)\\/display/i.test(s)) return '';
        return s.charAt(0) === '#' ? s : ('#' + s);
      };
      const curHash = String(window.location.hash || '');
      if (/billingdocument[-_]?manage/i.test(curHash) && /&?\\/(?:master|detail|object)\\/display/i.test(curHash)) {
        const stripped = curHash.replace(/&?\\/(?:master|detail|object)\\/display.*$/i, '');
        const safeFromCur = checkSafe(stripped);
        if (safeFromCur) return safeFromCur;
      }
      const fromMem = checkSafe(savedManageListHash);
      if (fromMem) return fromMem;
      const fromSess = checkSafe(sess && sess.listRouteHash);
      if (fromSess) return fromSess;
    } catch (e) {}
    return '';
  }

  function isInsideFilterBar(node) {
    if (!node || !node.closest) return false;
    return Boolean(node.closest('.sapUiCompFilterBar, [id*="FilterBar"], [id*="filterBar"], [id*="smartFilterBar"], .sapFDynamicPageHeader'));
  }

  function normalizeUserTokenText(v) {
    return String(v || '').replace(/\\s+/g, ' ').trim();
  }

  function extractTokenUserId(raw) {
    const t = normalizeUserTokenText(raw);
    if (!t) return '';
    const eq = t.replace(/^=\\s*/, '').trim();
    const paren = eq.match(/\\(([^()]+)\\)\\s*$/);
    if (paren && paren[1]) return paren[1].trim().toUpperCase();
    return eq.toUpperCase();
  }

  function readCreatedByFilterFromSap() {
    try {
      const fb = document.querySelector('.sapUiCompFilterBar, [id*="smartFilterBar"], [id*="FilterBar"]');
      if (!fb || !isVisible(fb)) return { filterBarPresent: false, found: false, values: [], raw: '' };
      const labels = fb.querySelectorAll('label, .sapMLabel');
      for (let i = 0; i < labels.length; i++) {
        const lbl = labels[i];
        const ltxt = cleanText(lbl.textContent).replace(/\\*+$/, '').trim();
        if (!/^created\\s*by\\s*:?$/i.test(ltxt)) continue;
        const container = lbl.closest('.sapUiCompFilterBarItem, .sapUiCompFilterGroupItem, .sapMFlexItem, td, [class*="FilterBarItem"]') || lbl.parentElement;
        if (!container) continue;
        const vals = [];
        const tokens = container.querySelectorAll('.sapMTokenText, .sapMToken .sapMTokenText');
        for (let t = 0; t < tokens.length; t++) {
          const tv = normalizeUserTokenText(tokens[t].textContent);
          if (tv && vals.indexOf(tv) === -1) vals.push(tv);
        }
        const inputs = container.querySelectorAll('input[type="text"], input:not([type="hidden"]):not([type="checkbox"])');
        for (let ip = 0; ip < inputs.length; ip++) {
          const iv = normalizeUserTokenText(inputs[ip].value);
          if (iv && vals.indexOf(iv) === -1) vals.push(iv);
        }
        return { filterBarPresent: true, found: true, values: vals, raw: vals.join(', ') };
      }
      return { filterBarPresent: true, found: false, values: [], raw: '' };
    } catch (e) {
      return { filterBarPresent: false, found: false, values: [], raw: '' };
    }
  }

  function findCreatedByFilterContainer() {
    try {
      const fb = document.querySelector('.sapUiCompFilterBar, [id*="smartFilterBar"], [id*="FilterBar"]');
      if (!fb || !isVisible(fb)) return null;
      const labels = fb.querySelectorAll('label, .sapMLabel');
      for (let i = 0; i < labels.length; i++) {
        const lbl = labels[i];
        const ltxt = cleanText(lbl.textContent).replace(/\\*+$/, '').trim();
        if (!/^created\\s*by\\s*:?$/i.test(ltxt)) continue;
        return lbl.closest('.sapUiCompFilterBarItem, .sapUiCompFilterGroupItem, .sapMFlexItem, td, [class*="FilterBarItem"]') || lbl.parentElement;
      }
      return null;
    } catch (e) {
      return null;
    }
  }

  let autoRestoreBusy = false;
  let autoRestoreDoneForLoad = false;
  let autoRestoreAttempts = 0;

  async function autoRestoreCreatedByFilterInSap(lockedRaw) {
    if (autoRestoreBusy) return false;
    const locked = normalizeUserTokenText(lockedRaw || (state.settings && state.settings.lockedCreatedBy) || '');
    if (!locked) return false;
    if (!isOnManageBillingListRoute()) return false;
    const cbBefore = readCreatedByFilterFromSap();
    if (!cbBefore.filterBarPresent || !cbBefore.found) return false;
    if (cbBefore.values.length > 0) return true;

    const container = findCreatedByFilterContainer();
    if (!container) return false;
    const inp = container.querySelector('input[type="text"], input:not([type="hidden"]):not([type="checkbox"])');
    if (!inp || !isVisible(inp) || inp.disabled || inp.readOnly) return false;

    const ids = locked.split(',').map((s) => extractTokenUserId(s)).filter(Boolean);
    if (ids.length === 0) return false;

    autoRestoreBusy = true;
    try {
      const nativeSetter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value');
      for (let i = 0; i < ids.length; i++) {
        const uid = ids[i];
        try { inp.focus(); } catch (e) {}
        if (nativeSetter && typeof nativeSetter.set === 'function') {
          nativeSetter.set.call(inp, uid);
        } else {
          inp.value = uid;
        }
        try {
          inp.dispatchEvent(new InputEvent('input', { bubbles: true, cancelable: true, data: uid, inputType: 'insertText' }));
        } catch (e) {
          inp.dispatchEvent(new Event('input', { bubbles: true }));
        }
        inp.dispatchEvent(new Event('change', { bubbles: true }));
        await delay(320);

        // If SAP UI5 opened a suggestion popup row for this user ID, click the exact match
        const suggRows = document.querySelectorAll('.sapMSuggestionsPopover .sapMLIB, .sapMPopover .sapMListTblRow, .sapMSelectListItem');
        let clickedSugg = false;
        for (let s = 0; s < suggRows.length; s++) {
          const row = suggRows[s];
          if (!isVisible(row)) continue;
          const rtxt = cleanText(row.textContent).toUpperCase();
          if (rtxt === uid || rtxt.indexOf(uid) !== -1) {
            sapClick(row);
            clickedSugg = true;
            await delay(280);
            break;
          }
        }
        if (!clickedSugg) {
          const enterOpts = { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true, cancelable: true };
          inp.dispatchEvent(new KeyboardEvent('keydown', enterOpts));
          inp.dispatchEvent(new KeyboardEvent('keypress', enterOpts));
          inp.dispatchEvent(new KeyboardEvent('keyup', enterOpts));
          await delay(320);
        }
      }
      try { inp.blur(); } catch (e) {}
      await delay(250);
      const cbAfter = readCreatedByFilterFromSap();
      if (cbAfter.values.length > 0) {
        const curList = cbAfter.values.map((s) => extractTokenUserId(s)).filter(Boolean);
        const okMatch = curList.some((c) => ids.some((a) => c === a || c.indexOf(a) !== -1 || a.indexOf(c) !== -1));
        if (okMatch) {
          autoRestoreDoneForLoad = true;
          localStatus = '✅ Reload ke baad Created By auto-restore hua: ' + cbAfter.raw;
          syncHud();
          return true;
        }
      }
      return false;
    } catch (e) {
      return false;
    } finally {
      autoRestoreBusy = false;
    }
  }

  let autoRestorePollTimer = null;
  function scheduleCreatedByAutoRestoreOnLoad() {
    if (!IS_TOP || !IS_SAP_PAGE || autoRestoreDoneForLoad || autoRestorePollTimer) return;
    if (!state.settings || state.settings.requireCreatedByFilter === false) return;
    const locked = normalizeUserTokenText(state.settings.lockedCreatedBy || '');
    if (!locked) return;
    if (!isOnManageBillingListRoute()) return;
    if (autoRestoreAttempts >= 14) return;
    autoRestorePollTimer = setTimeout(async () => {
      autoRestorePollTimer = null;
      if (autoRestoreDoneForLoad || !isOnManageBillingListRoute()) return;
      const cb = readCreatedByFilterFromSap();
      if (!cb.filterBarPresent || !cb.found) {
        autoRestoreAttempts += 1;
        scheduleCreatedByAutoRestoreOnLoad();
        return;
      }
      if (cb.values.length > 0) {
        autoRestoreDoneForLoad = true;
        return;
      }
      autoRestoreAttempts += 1;
      const ok = await autoRestoreCreatedByFilterInSap(locked);
      if (!ok && autoRestoreAttempts < 6) {
        scheduleCreatedByAutoRestoreOnLoad();
      }
    }, 1500);
  }

  async function verifyCreatedByGuardOrStop(fromLoop) {
    if (!state.settings || state.settings.requireCreatedByFilter === false) return true;
    if (!isOnManageBillingListRoute()) return true;
    let cb = readCreatedByFilterFromSap();
    if (!cb.filterBarPresent || !cb.found) return true;
    const locked = normalizeUserTokenText(state.settings.lockedCreatedBy || '');
    if (cb.values.length === 0 && locked) {
      const restored = await autoRestoreCreatedByFilterInSap(locked);
      if (restored) {
        await delay(350);
        cb = readCreatedByFilterFromSap();
      }
    }
    if (cb.values.length === 0) {
      const msg = locked
        ? '⛔ Created By Filter EMPTY tha (auto-restore "' + locked + '" fail hua). Pehle "Created By" filter lagakar Go dabayein.'
        : '⛔ Created By Filter EMPTY hai! Dusre user ke bills print hone se rokne ke liye bot ruka — pehle "Created By" filter lagakar Go dabayein.';
      localStatus = msg;
      syncHud();
      if (fromLoop && state.session && state.session.running) {
        await send({ type: 'BILL_STOP_SESSION', reason: msg });
      }
      return false;
    }
    if (locked) {
      const allowedList = locked.split(',').map((s) => extractTokenUserId(s)).filter(Boolean);
      const curList = cb.values.map((s) => extractTokenUserId(s)).filter(Boolean);
      const okMatch = curList.some((c) => allowedList.some((a) => c === a || c.indexOf(a) !== -1 || a.indexOf(c) !== -1));
      if (!okMatch) {
        const msg = '⛔ Created By Filter badal gaya hai ("' + cb.raw + '" vs Locked "' + locked + '")! Galat user ka bill rokne ke liye bot ruka (user badalna ho to HUD me "CB Guard" click karke lock reset karein).';
        localStatus = msg;
        syncHud();
        if (fromLoop && state.session && state.session.running) {
          await send({ type: 'BILL_STOP_SESSION', reason: msg });
        }
        return false;
      }
    } else if (cb.raw) {
      state.settings.lockedCreatedBy = cb.raw;
      void send({ type: 'BILL_UPDATE_SETTINGS', settings: { lockedCreatedBy: cb.raw } });
    }
    return true;
  }

  function getActiveBillFromUrl() {
    try {
      const h = String(window.location.hash || window.location.href || '');
      // Master-detail multi-bill URL with selected bill: #BillingDocument-manage&/detail/display/PB474,PB473,PB472/PB472
      const m1 = h.match(/\\/detail\\/display\\/[^/]+\\/([A-Z]{0,6}\\d{6,12})/i);
      if (m1) return m1[1].toUpperCase();
      // Single-bill URL: #BillingDocument-manage&/object/display/PB474
      const m2 = h.match(/\\/object\\/display\\/([A-Z]{0,6}\\d{6,12})/i);
      if (m2) return m2[1].toUpperCase();
      // Single-bill master URL (no comma list): #BillingDocument-manage&/master/display/PB474
      const m4 = h.match(/\\/master\\/display\\/([A-Z]{0,6}\\d{6,12})(?:$|[/?&])/i);
      if (m4) return m4[1].toUpperCase();
      const m3 = h.match(/ApplObjectId=['"]?([A-Z]{0,6}\\d{6,12})/i);
      if (m3) return m3[1].toUpperCase();
    } catch (e) {}
    return '';
  }

  function extractBillFromUrl(url) {
    try {
      const u = String(url || '');
      const m1 = u.match(/ApplObjectId=['"]?([A-Z]{0,6}\\d{6,12})/i);
      if (m1) return m1[1].toUpperCase();
      const m2 = u.match(/\\/detail\\/display\\/[^/]+\\/([A-Z]{0,6}\\d{6,12})/i);
      if (m2) return m2[1].toUpperCase();
      const m3 = u.match(/\\/object\\/display\\/([A-Z]{0,6}\\d{6,12})/i);
      if (m3) return m3[1].toUpperCase();
      const m4 = u.match(/\\/master\\/display\\/([A-Z]{0,6}\\d{6,12})(?:$|[/?&])/i);
      if (m4) return m4[1].toUpperCase();
    } catch (e) {}
    return '';
  }

  function cleanText(s) {
    return String(s || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
  }

  function isVisible(el) {
    if (!el || !el.getBoundingClientRect) return false;
    const r = el.getBoundingClientRect();
    if (r.width <= 0 || r.height <= 0) return false;
    const st = window.getComputedStyle(el);
    return st.visibility !== 'hidden' && st.display !== 'none' && st.opacity !== '0';
  }

  function isBtnDisabled(el) {
    if (!el) return true;
    const root = closestBtn(el) || el;
    if (root.disabled || root.getAttribute('aria-disabled') === 'true') return true;
    return /sapMBtnDisabled|lsButton--disabled|urBtnDsbl|disabled/i.test(String(root.className || ''));
  }

  function closestBtn(el) {
    if (!el || !el.closest) return el;
    return el.closest('button, [role="button"], [ct="B"], [class*="sapMBtnBase"], [class*="lsButton"]') || el;
  }

  function getElLabel(el) {
    if (!el) return '';
    return cleanText([
      el.getAttribute ? (el.getAttribute('title') || '') : '',
      el.getAttribute ? (el.getAttribute('aria-label') || '') : '',
      el.textContent || '',
    ].join(' '));
  }

  function sapClick(el) {
    if (!el) return;
    const t = closestBtn(el);
    const r = t.getBoundingClientRect();
    const opts = { bubbles: true, cancelable: true, view: window, clientX: r.left + r.width / 2, clientY: r.top + r.height / 2, button: 0, buttons: 1 };
    try {
      t.dispatchEvent(new PointerEvent('pointerdown', opts));
      t.dispatchEvent(new MouseEvent('mousedown', opts));
      t.dispatchEvent(new PointerEvent('pointerup', Object.assign({}, opts, { buttons: 0 })));
      t.dispatchEvent(new MouseEvent('mouseup', Object.assign({}, opts, { buttons: 0 })));
    } catch (e) {}
    try { t.click(); } catch (e) {}
  }

  function flashEl(el, color) {
    if (!el) return;
    el.style.outline = '2px solid ' + (color || '#059669');
  }

  function getCal() {
    return (state.calibration && state.calibration[HOST_KEY]) || {};
  }

  function getCalEl(key) {
    const sel = getCal()[key];
    if (!sel) return null;
    try {
      const hit = document.querySelector(sel);
      if (hit && isVisible(hit)) return hit;
    } catch (e) {}
    return null;
  }

  function buildSel(el) {
    if (!el || !el.tagName) return '';
    if (el.id) return '#' + CSS.escape(el.id);
    const parts = [];
    let cur = el;
    while (cur && cur.nodeType === 1 && parts.length < 5) {
      let seg = cur.tagName.toLowerCase();
      if (cur.id) { seg = '#' + CSS.escape(cur.id); parts.unshift(seg); break; }
      const sibs = cur.parentElement ? Array.from(cur.parentElement.children).filter((c) => c.tagName === cur.tagName) : [];
      if (sibs.length > 1) seg += ':nth-of-type(' + (sibs.indexOf(cur) + 1) + ')';
      parts.unshift(seg);
      cur = cur.parentElement;
    }
    return parts.join(' > ');
  }

  /* ---- SAP FIORI BUTTON FINDERS ---- */
  function findButtonByRule(calKey, exactRe, fallbackRe, rejectRe) {
    const cal = getCalEl(calKey);
    if (cal && !isBtnDisabled(cal)) return closestBtn(cal);
    const btns = document.querySelectorAll(BTN_SEL);
    let fallback = null;
    for (let i = 0; i < btns.length; i++) {
      const b = closestBtn(btns[i]);
      if (!b || (hudEl && hudEl.contains(b)) || !isVisible(b) || isBtnDisabled(b)) continue;
      const lbl = getElLabel(b);
      if (!lbl || lbl.length > 48) continue;
      if (rejectRe && rejectRe.test(lbl)) continue;
      if (exactRe.test(lbl)) return b;
      if (!fallback && fallbackRe && fallbackRe.test(lbl)) fallback = b;
    }
    return fallback;
  }

  function findGoBtn() {
    const cal = getCalEl('goBtn');
    if (cal) return closestBtn(cal);
    const byId = document.querySelector('[id$="-btnBasicSearch"], [id$="btnGo"], [id*="FilterBar"][id*="go" i]');
    if (byId && isVisible(byId) && !isBtnDisabled(byId)) return closestBtn(byId);
    return findButtonByRule('goBtn', /^go$/i, /^go\\b/i, /logo|goto|good|issue/i);
  }

  function findDisplayBtn() {
    return findButtonByRule(
      'displayBtn',
      /^display(?:\\s*billing\\s*documents?)?$/i,
      /^display\\b/i,
      /preview|pdf|currency|variant|filter|settings|output\\s*history|split/i
    );
  }

  function findPreviewBtn() {
    return findButtonByRule(
      'previewBtn',
      /^preview$/i,
      /^(?:print\\s*preview|display\\s*pdf|preview\\s*document)$/i,
      /cancel|close|variant/i
    );
  }

  function findFioriBackBtn() {
    const selectors = [
      '#backBtn',
      '[id$="-backBtn"]',
      '[id*="backBtn" i]',
      '[data-help-id="shellBackButton"]',
      '[id$="-navButton"]',
      'a[title="Back"]',
      'button[title="Back"]',
      '[title*="Navigate Back" i]',
      '[aria-label="Back"]',
      '[aria-label*="Navigate Back" i]',
    ];
    for (let s = 0; s < selectors.length; s++) {
      let nodes = [];
      try { nodes = document.querySelectorAll(selectors[s]); } catch (e) {}
      for (let i = 0; i < nodes.length; i++) {
        const b = nodes[i];
        if (!b || (hudEl && hudEl.contains(b))) continue;
        if (!isVisible(b) || isBtnDisabled(b)) continue;
        return closestBtn(b);
      }
    }
    const allBtns = document.querySelectorAll(BTN_SEL);
    for (let i = 0; i < allBtns.length; i++) {
      const b = closestBtn(allBtns[i]);
      if (!b || (hudEl && hudEl.contains(b)) || !isVisible(b) || isBtnDisabled(b)) continue;
      const r = b.getBoundingClientRect();
      if (r.top > 150) continue;
      const lbl = getElLabel(b);
      if (/^(?:navigate\\s*back|back|exit\\s*full\\s*screen)$/i.test(lbl)) return b;
    }
    return null;
  }

  function isInExactPrintedHistory(billNo) {
    const p = parseBillParts(billNo);
    if (!p) return false;
    const hist = Array.isArray(state.printedHistory) ? state.printedHistory : [];
    return hist.some((h) => h && (normBill(h.billNo) === p.norm || h.norm === p.norm));
  }

  function isInFailedLedger(billNo) {
    const p = parseBillParts(billNo);
    if (!p) return false;
    const failsA = Array.isArray(state.failedBills) ? state.failedBills : [];
    const failsB = (state.session && Array.isArray(state.session.failedBills)) ? state.session.failedBills : [];
    const check = (list) => list.some((f) => f && normBill(f.billNo) === p.norm);
    return check(failsA) || check(failsB);
  }

  function isPrintedBefore(billNo) {
    const p = parseBillParts(billNo);
    if (!p) return false;
    if (isInExactPrintedHistory(billNo)) return true;
    // Never let a higher Last Printed number mask a failed/skipped bill that never printed!
    if (isInFailedLedger(billNo)) return false;
    const lp = parseBillParts(state.lastPrintedBillNo);
    if (!lp) return false;
    if (p.prefix === lp.prefix && p.numStr && lp.numStr) {
      return compareBills(p.norm, lp.norm) <= 0;
    }
    return p.norm === lp.norm;
  }

  function isBillToken(txt) {
    return /^\\d{7,12}$/.test(txt) || /^[A-Z]{1,4}\\d{6,12}$/.test(txt);
  }

  function isMissingVehicleToken(raw) {
    const s = String(raw || '').trim().toUpperCase().replace(/\\s+/g, '');
    if (!s) return true;
    if (/^[-–—_.\\/]+$/.test(s)) return true;
    if (/^(?:NA|N\\/A|NONE|NULL|NIL|TBA|PENDING|UNKNOWN|NOTASSIGNED|UNASSIGNED|TRUCK|0+)$/.test(s)) return true;
    const alnum = s.replace(/[^A-Z0-9]/g, '');
    if (alnum.length < 3) return true;
    return false;
  }

  function readVehicleFieldValue(elNode) {
    if (!elNode) return '';
    if (typeof elNode.value === 'string') return cleanText(elNode.value);
    const inp = elNode.querySelector ? elNode.querySelector('input, textarea') : null;
    if (inp && typeof inp.value === 'string') return cleanText(inp.value);
    return cleanText(elNode.textContent);
  }

  function detectMissingVehicleOnDisplayPane() {
    try {
      const minRightX = findLeftMasterSidebarRightEdge();
      const lblRe = /^(?:vehicle\\s*(?:no\\.?|num(?:ber)?|id)?(?:\\s*out)?|veh\\.?\\s*(?:no\\.?|num(?:ber)?)|registration\\s*(?:no\\.?|number)?|truck\\s*(?:no\\.?|number)?|lorry\\s*(?:no\\.?|number)?|trailer(?:\\s*(?:no\\.?|id))?|means\\s*of\\s*trans(?:port)?\\.?\\s*id)\\s*:?$/i;
      const lblEls = document.querySelectorAll('label, .sapMLabel, th, td, span, bdi');
      for (let i = 0; i < lblEls.length; i++) {
        const lbl = lblEls[i];
        if (hudEl && hudEl.contains(lbl)) continue;
        if (lbl.children && lbl.children.length > 2) continue;
        if (!isVisible(lbl)) continue;
        const lr = lbl.getBoundingClientRect();
        if (lr.left < minRightX || lr.width < 16 || lr.height < 8) continue;
        const lblTxt = cleanText(lbl.textContent);
        if (!lblTxt || lblTxt.length > 42 || !lblRe.test(lblTxt)) continue;

        let pairedFound = false;
        let pairedVal = '';
        const forId = lbl.getAttribute ? (lbl.getAttribute('for') || '') : '';
        if (forId) {
          const target = document.getElementById(forId);
          if (target && !hudEl?.contains(target)) {
            pairedFound = true;
            pairedVal = readVehicleFieldValue(target);
          }
        }
        if (!pairedFound && lbl.closest) {
          const formLbl = lbl.closest('.sapUiFormElementLbl');
          const formRow = lbl.closest('.sapUiFormCLElement, .sapUiFormElement, .sapUiFormResGridCont');
          if (formLbl && formLbl.nextElementSibling) {
            pairedFound = true;
            pairedVal = readVehicleFieldValue(formLbl.nextElementSibling);
          } else if (formRow) {
            const fieldsBox = formRow.querySelector('.sapUiFormElementFields');
            if (fieldsBox && !fieldsBox.contains(lbl)) {
              pairedFound = true;
              pairedVal = readVehicleFieldValue(fieldsBox);
            }
          }
        }
        if (!pairedFound && lbl.closest) {
          const cell = lbl.closest('td, th');
          const row = cell ? cell.closest('tr') : null;
          if (cell && row && cell.nextElementSibling) {
            pairedFound = true;
            pairedVal = readVehicleFieldValue(cell.nextElementSibling);
          }
        }
        if (!pairedFound && lbl.parentElement && lbl.parentElement.children && lbl.parentElement.children.length >= 2 && lbl.parentElement.children.length <= 3) {
          const nxt = lbl.nextElementSibling;
          if (nxt && !lblRe.test(cleanText(nxt.textContent))) {
            pairedFound = true;
            pairedVal = readVehicleFieldValue(nxt);
          }
        }
        if (!pairedFound) continue;
        if (!isMissingVehicleToken(pairedVal)) {
          return { checked: true, missing: false, label: lblTxt, vehicleNo: pairedVal };
        }
        // Geometric nearby check so non-standard SAP wrappers never cause false-positives
        let nearbyValid = '';
        const cands = document.querySelectorAll('input, span, bdi, a');
        for (let c = 0; c < cands.length; c++) {
          const ce = cands[c];
          if (hudEl && hudEl.contains(ce)) continue;
          if (ce === lbl || ce.contains(lbl) || lbl.contains(ce)) continue;
          if (ce.children && ce.children.length > 1) continue;
          if (!isVisible(ce)) continue;
          const cr = ce.getBoundingClientRect();
          if (cr.left < minRightX) continue;
          const sameRowRight = Math.abs((cr.top + cr.height / 2) - (lr.top + lr.height / 2)) <= 14 && cr.left >= lr.right - 4 && cr.left <= lr.right + 260;
          const directlyBelow = cr.left >= lr.left - 12 && cr.left <= lr.right + 60 && cr.top >= lr.bottom - 2 && cr.top <= lr.bottom + 34;
          if (!sameRowRight && !directlyBelow) continue;
          const txt = readVehicleFieldValue(ce);
          if (txt && !lblRe.test(txt) && !isMissingVehicleToken(txt)) {
            nearbyValid = txt;
            break;
          }
        }
        if (nearbyValid) {
          return { checked: true, missing: false, label: lblTxt, vehicleNo: nearbyValid };
        }
        return { checked: true, missing: true, label: lblTxt.replace(/:+$/, ''), vehicleNo: pairedVal };
      }
    } catch (e) {}
    return { checked: false, missing: false, label: '', vehicleNo: '' };
  }

  function isRowChecked(chkEl, rowEl) {
    if (chkEl) {
      if (chkEl.tagName === 'INPUT' && chkEl.type === 'checkbox') return Boolean(chkEl.checked);
      const ac = chkEl.getAttribute && chkEl.getAttribute('aria-checked');
      if (ac === 'true') return true;
      if (ac === 'false') return false;
      const inner = chkEl.querySelector ? chkEl.querySelector('input[type="checkbox"], [aria-checked]') : null;
      if (inner) {
        if (inner.tagName === 'INPUT') return Boolean(inner.checked);
        if (inner.getAttribute('aria-checked') === 'true') return true;
        if (inner.getAttribute('aria-checked') === 'false') return false;
      }
      if (/sapMCbMarkChecked|checked/i.test(String(chkEl.className || ''))) return true;
    }
    if (rowEl && rowEl.getAttribute) {
      if (rowEl.getAttribute('aria-selected') === 'true') return true;
      if (/sapMLIBSelected|sapUiTableRowSel/i.test(String(rowEl.className || ''))) return true;
    }
    return false;
  }

  async function setRowChecked(rowObj, shouldCheck) {
    if (!rowObj || !rowObj.chkEl) return false;
    if (isRowChecked(rowObj.chkEl, rowObj.rowEl) === shouldCheck) return true;
    if (rowObj.rowEl && rowObj.rowEl.scrollIntoView) {
      try { rowObj.rowEl.scrollIntoView({ block: 'center', behavior: 'instant' }); } catch (e) {}
      await delay(30);
    }
    const candidates = [rowObj.chkEl];
    if (rowObj.chkEl.querySelector) {
      const inner = rowObj.chkEl.querySelector('input, [role="checkbox"], .sapMCbBg');
      if (inner) candidates.push(inner);
    }
    if (rowObj.rowEl && rowObj.rowEl.querySelector) {
      const selCell = rowObj.rowEl.querySelector('td.sapMListTblSelCol, [role="rowheader"]');
      if (selCell && candidates.indexOf(selCell) === -1) candidates.push(selCell);
    }
    for (let c = 0; c < candidates.length; c++) {
      sapClick(candidates[c]);
      for (let w = 0; w < 4; w++) {
        await delay(35);
        if (isRowChecked(rowObj.chkEl, rowObj.rowEl) === shouldCheck) return true;
      }
    }
    return isRowChecked(rowObj.chkEl, rowObj.rowEl) === shouldCheck;
  }

  function findClearSelectionBtn() {
    const cands = document.querySelectorAll('button, [role="button"], [id$="-clearSelection"], [aria-label*="Deselect" i], [title*="Deselect" i], [aria-label*="Clear Selection" i], [title*="Clear Selection" i]');
    for (let i = 0; i < cands.length; i++) {
      const b = closestBtn(cands[i]);
      if (!b || (hudEl && hudEl.contains(b)) || !isVisible(b) || isBtnDisabled(b)) continue;
      const lbl = getElLabel(b);
      if (/deselect\\s*all|clear\\s*selection/i.test(lbl)) return b;
    }
    return null;
  }

  function findHeaderSelectAllCheckboxes() {
    const out = [];
    const hdrChks = document.querySelectorAll('th input[type="checkbox"], th [role="checkbox"], [role="columnheader"] [role="checkbox"], [id$="-sa"]');
    for (let i = 0; i < hdrChks.length; i++) {
      const c = hdrChks[i];
      if (!c || (hudEl && hudEl.contains(c)) || !isVisible(c)) continue;
      if (out.indexOf(c) === -1) out.push(c);
    }
    return out;
  }

  // Uncheck EVERY selected row + header select-all checkbox (including offscreen >20 rows after SAP Back reset!)
  async function deselectAllTableRows(opts) {
    let uncheckedCount = 0;
    const preRows = scanBillingTable();
    const preCheckedCount = preRows.filter((r) => r.chkEl && isRowChecked(r.chkEl, r.rowEl)).length;

    // 1. If SAP has an explicit "Deselect All" / "Clear Selection" button or checked Select-All header box, click it FIRST (clears all 60+ rows at once!)
    const clearBtn = findClearSelectionBtn();
    if (clearBtn && (preCheckedCount > 0 || findDisplayBtn())) {
      sapClick(clearBtn);
      await delay(200);
    }
    const hdrChks = findHeaderSelectAllCheckboxes();
    for (let i = 0; i < hdrChks.length; i++) {
      const c = hdrChks[i];
      if (isRowChecked(c, null)) {
        sapClick(c);
        await delay(200);
      }
    }

    // 2. Uncheck any individually checked visible rows
    const rows = scanBillingTable();
    for (let i = 0; i < rows.length; i++) {
      if (rows[i].chkEl && isRowChecked(rows[i].chkEl, rows[i].rowEl)) {
        const ok = await setRowChecked(rows[i], false);
        if (ok) uncheckedCount++;
      }
    }

    // 3. Re-check any header Select-All checkbox (in case it stayed checked/mixed)
    const hdrAfter = findHeaderSelectAllCheckboxes();
    for (let i = 0; i < hdrAfter.length; i++) {
      const c = hdrAfter[i];
      if (isRowChecked(c, null)) {
        sapClick(c);
        await delay(180);
        const anyLeft = scanBillingTable().some((r) => r.chkEl && isRowChecked(r.chkEl, r.rowEl));
        if (anyLeft) {
          sapClick(c);
          await delay(180);
        }
      }
    }

    // 4. CRITICAL FOR 60+ BILLS: If Display button is STILL enabled (meaning rows > 20 behind "More" are still selected!), clear them too!
    if (findDisplayBtn()) {
      for (let i = 0; i < hdrAfter.length; i++) {
        const c = hdrAfter[i];
        // Toggle Select-All ON then OFF to wipe SAP UI5 hidden-page selection model
        sapClick(c);
        await delay(220);
        sapClick(c);
        await delay(240);
        if (!findDisplayBtn()) break;
      }
    }
    if (findDisplayBtn() && findMoreButton()) {
      const allRows = await expandAllMoreRows({ maxClicks: 40 });
      for (let i = 0; i < allRows.length; i++) {
        if (allRows[i].chkEl && isRowChecked(allRows[i].chkEl, allRows[i].rowEl)) {
          const ok = await setRowChecked(allRows[i], false);
          if (ok) uncheckedCount++;
        }
      }
    }

    const remainingChecked = scanBillingTable().filter((r) => r.chkEl && isRowChecked(r.chkEl, r.rowEl)).length;
    if (remainingChecked === 0 && uncheckedCount === 0 && preCheckedCount > 0) {
      uncheckedCount = preCheckedCount;
    } else if (remainingChecked === 0 && !findDisplayBtn() && opts && Number(opts.expectedCount) > uncheckedCount) {
      uncheckedCount = Number(opts.expectedCount);
    }
    selectedMap = {};
    return uncheckedCount;
  }

  function isBusyOverlayVisible() {
    const busyEls = document.querySelectorAll('.sapMBusyDialog, .sapUiLocalBusyIndicatorAnimation, .sapUiBusy, #sap-ui-blocklayer-popup, .sapMDialogBlockLayer, [aria-busy="true"]');
    for (let i = 0; i < busyEls.length; i++) {
      const b = busyEls[i];
      if (hudEl && hudEl.contains(b)) continue;
      if (!isVisible(b)) continue;
      if (b.classList && (b.classList.contains('sapMBusyDialog') || b.classList.contains('sapMDialogBlockLayer'))) return true;
      const r = b.getBoundingClientRect();
      if (r.width >= 28 || r.height >= 28) return true;
    }
    return false;
  }

  function pingBusyKeepAlive(sess, note) {
    const now = Date.now();
    if (sess) sess.ts = now;
    if (note) {
      localStatus = note;
      if (ui && ui.statusBar) ui.statusBar.textContent = note;
    }
    if (now - lastBusyPingTs > 1500) {
      lastBusyPingTs = now;
      void send({ type: 'BILL_BUSY_PING', statusMsg: note || '' });
    }
  }

  function getExpectedBillingCount() {
    try {
      const els = document.querySelectorAll('h1, h2, h3, h4, .sapMTitle, [role="heading"], span');
      for (let i = 0; i < els.length; i++) {
        const e = els[i];
        if (hudEl && hudEl.contains(e)) continue;
        if (e.children && e.children.length > 2) continue;
        const txt = cleanText(e.textContent);
        const m = txt.match(/^billing\\s*documents?\\s*\\(\\s*(\\d+)\\s*\\)$/i);
        if (m) return Number(m[1]) || 0;
      }
    } catch (e) {}
    return 0;
  }

  function findTableScrollContainer() {
    const firstRow = document.querySelector('tbody tr, [role="row"]');
    let cur = firstRow ? firstRow.parentElement : null;
    while (cur && cur !== document.body) {
      try {
        const st = window.getComputedStyle(cur);
        const oy = st && st.overflowY;
        if ((oy === 'auto' || oy === 'scroll') && cur.scrollHeight > cur.clientHeight + 20) {
          return cur;
        }
      } catch (e) {}
      cur = cur.parentElement;
    }
    return null;
  }

  /* ---- SCAN MANAGE BILLING DOCUMENTS TABLE (SUPPORTS TRUNCATED "Billing Doc...", STICKY HEADERS & >20 BILLS) ---- */
  function scanBillingTable() {
    if (isOnDetailDisplayRoute()) return [];
    const hdrCandidates = document.querySelectorAll('th, [role="columnheader"], span, div, bdi');
    let billHdrRect = null;
    let billColIdx = -1;
    let createdByHdrRect = null;
    let createdByColIdx = -1;
    let vehHdrRect = null;
    let vehColIdx = -1;
    for (let i = 0; i < hdrCandidates.length; i++) {
      const h = hdrCandidates[i];
      if (hudEl && hudEl.contains(h)) continue;
      if (h.children.length > 3 || !isVisible(h)) continue;
      const t = cleanText(h.textContent);
      if (/billing\\s*doc|document\\s*no\\.?|bill\\s*no\\.?/i.test(t) && t.length <= 28) {
        const r = h.getBoundingClientRect();
        if (r.height > 8 && r.height < 72 && (!billHdrRect || r.width < billHdrRect.width)) {
          const td = h.closest('th, [role="columnheader"]');
          billHdrRect = (td && isVisible(td)) ? td.getBoundingClientRect() : r;
          if (td && td.parentElement) {
            const sibs = Array.from(td.parentElement.querySelectorAll('th, [role="columnheader"]'));
            billColIdx = sibs.indexOf(td);
          }
        }
      } else if (/^created\\s*by$/i.test(t) && t.length <= 20) {
        const r = h.getBoundingClientRect();
        if (r.height > 8 && r.height < 72) {
          const td = h.closest('th, [role="columnheader"]');
          createdByHdrRect = (td && isVisible(td)) ? td.getBoundingClientRect() : r;
          if (td && td.parentElement) {
            const sibs = Array.from(td.parentElement.querySelectorAll('th, [role="columnheader"]'));
            createdByColIdx = sibs.indexOf(td);
          }
        }
      } else if (/^(?:veh(?:icle)?\\s*(?:no\\.?|num(?:ber)?|id)?|veh\\.?\\s*no\\.?|registration\\s*(?:no\\.?|number)?|truck\\s*(?:no\\.?|number)?|lorry\\s*(?:no\\.?|number)?|trailer(?:\\s*(?:no\\.?|id))?|means\\s*of\\s*trans(?:port)?\\.?\\s*id)$/i.test(t) && t.length <= 28) {
        const r = h.getBoundingClientRect();
        if (r.height > 8 && r.height < 72) {
          const td = h.closest('th, [role="columnheader"]');
          vehHdrRect = (td && isVisible(td)) ? td.getBoundingClientRect() : r;
          if (td && td.parentElement) {
            const sibs = Array.from(td.parentElement.querySelectorAll('th, [role="columnheader"]'));
            vehColIdx = sibs.indexOf(td);
          }
        }
      }
    }

    const rowEls = document.querySelectorAll('tbody tr, tr, [role="row"]');
    const found = [];
    const seenNorm = {};
    for (let i = 0; i < rowEls.length; i++) {
      const tr = rowEls[i];
      if (hudEl && hudEl.contains(tr)) continue;
      // Skip genuine header rows ONLY — never skip data rows scrolled behind sticky headers!
      if (tr.closest && tr.closest('thead')) continue;
      if (tr.querySelector && tr.querySelector('th, [role="columnheader"]')) continue;
      if (!isVisible(tr)) continue;
      const rRect = tr.getBoundingClientRect();
      if (rRect.height < 18 || rRect.height > 120) continue;

      const chkEl = tr.querySelector('input[type="checkbox"], [role="checkbox"], .sapMCb, .sapUiTableRowSelectionCell') ||
                    tr.querySelector('td.sapMListTblSelCol, [role="rowheader"]');
      if (!chkEl) continue;
      const cStyle = window.getComputedStyle(chkEl);
      if (cStyle && (cStyle.display === 'none' || cStyle.visibility === 'hidden')) continue;

      let billNo = '';
      // Prefer exact column-index cell first (immune to sticky header scroll & horizontal scroll)
      if (billColIdx >= 0) {
        const rowCells = tr.querySelectorAll('td, [role="gridcell"]');
        const targetCell = rowCells[billColIdx];
        if (targetCell) {
          const parts = targetCell.querySelectorAll('a, span, bdi');
          for (let p = 0; p < parts.length; p++) {
            const txt = cleanText(parts[p].textContent).toUpperCase().replace(/\\s+/g, '');
            if (isBillToken(txt)) { billNo = txt; break; }
          }
          if (!billNo) {
            const txt = cleanText(targetCell.textContent).toUpperCase().replace(/\\s+/g, '');
            if (isBillToken(txt)) billNo = txt;
          }
        }
      }
      if (!billNo) {
        const cells = tr.querySelectorAll('a, td, [role="gridcell"], span, bdi');
        for (let c = 0; c < cells.length; c++) {
          const ce = cells[c];
          if (ce.children && ce.children.length > 2) continue;
          const cr = ce.getBoundingClientRect();
          if (billHdrRect) {
            const cx = cr.left + cr.width / 2;
            if (cx < billHdrRect.left - 32 || cx > billHdrRect.right + 48) continue;
          } else if (cr.left > window.innerWidth * 0.45) {
            continue;
          }
          const txt = cleanText(ce.textContent).toUpperCase().replace(/\\s+/g, '');
          if (isBillToken(txt)) {
            billNo = txt;
            break;
          }
        }
      }
      if (!billNo) continue;
      const norm = normBill(billNo);
      if (seenNorm[norm]) continue;
      seenNorm[norm] = true;

      // Extract optional OBD / SO / Party / Created By / Vehicle metadata from sibling row cells
      let rowObdNo = '';
      let rowSoNo = '';
      let rowPartyName = '';
      let rowCreatedBy = '';
      let rowVehicleNo = '';
      const hasVehicleCol = Boolean(vehColIdx >= 0 || vehHdrRect);
      try {
        const allCells = tr.querySelectorAll('td, [role="gridcell"]');
        for (let cc = 0; cc < allCells.length; cc++) {
          const cellEl = allCells[cc];
          const rawC = cleanText(cellEl.textContent);
          if (hasVehicleCol && !rowVehicleNo) {
            if (vehColIdx >= 0 && cc === vehColIdx) {
              rowVehicleNo = rawC;
              continue;
            } else if (vehHdrRect) {
              const vRect = cellEl.getBoundingClientRect();
              const vcx = vRect.left + vRect.width / 2;
              if (vcx >= vehHdrRect.left - 18 && vcx <= vehHdrRect.right + 18) {
                rowVehicleNo = rawC;
                continue;
              }
            }
          }
          if (!rawC) continue;
          if (!rowCreatedBy && (createdByColIdx >= 0 || createdByHdrRect)) {
            if (createdByColIdx >= 0 && cc === createdByColIdx) {
              rowCreatedBy = rawC;
            } else if (createdByHdrRect) {
              const cRect = cellEl.getBoundingClientRect();
              const ccx = cRect.left + cRect.width / 2;
              if (ccx >= createdByHdrRect.left - 18 && ccx <= createdByHdrRect.right + 18) {
                rowCreatedBy = rawC;
              }
            }
          }
          const compactC = rawC.toUpperCase().replace(/\\s+/g, '');
          if (compactC === billNo || normBill(compactC) === norm) continue;
          const obdHit = rawC.match(/\\b(8\\d{7,9})\\b/);
          if (obdHit && !rowObdNo && normBill(obdHit[1]) !== norm) {
            rowObdNo = obdHit[1];
          }
          const numHit = rawC.match(/\\b(\\d{7,10})\\b/);
          if (numHit && numHit[1] !== rowObdNo && normBill(numHit[1]) !== norm) {
            if (!rowSoNo) rowSoNo = numHit[1];
          }
          if (!rowPartyName && /[A-Za-z]{3,}/.test(rawC) && rawC.length >= 4 && rawC.length <= 64) {
            if (!/^(?:completed|posted|not\\s*started|open|canceled|cancelled|error|inr|usd|f2|zf2|billing|document|invoice)$/i.test(rawC) && !/^\\d{1,2}[./-]\\d{1,2}[./-]\\d{2,4}$/.test(rawC)) {
              rowPartyName = rawC;
            }
          }
        }
      } catch (e) {}

      const alreadyPrinted = isPrintedBefore(billNo);
      let isNew = !alreadyPrinted;
      if (state.settings && state.settings.rangeEnabled) {
        const rf = parseBillParts(state.settings.rangeFrom);
        const rt = parseBillParts(state.settings.rangeTo);
        const lo = (rf && rt && compareBills(rf.norm, rt.norm) > 0) ? rt : rf;
        const hi = (rf && rt && compareBills(rf.norm, rt.norm) > 0) ? rf : rt;
        const okFrom = !lo || compareBills(norm, lo.norm) >= 0;
        const okTo = !hi || compareBills(norm, hi.norm) <= 0;
        isNew = Boolean((lo || hi) && okFrom && okTo);
      }

      found.push({
        billNo,
        norm,
        obdNo: rowObdNo,
        salesOrder: rowSoNo,
        partyName: rowPartyName,
        createdBy: rowCreatedBy,
        vehicleNo: rowVehicleNo,
        hasVehicleCol,
        isNew,
        alreadyPrinted,
        rowEl: tr,
        chkEl,
        top: rRect.top,
      });
    }
    return found;
  }

  /* ---- AUTO-EXPAND SAP FIORI "MORE [20 / N]" PAGINATION (>20 BILLS) ---- */
  function parseMoreProgress(elNode) {
    const raw = cleanText(elNode ? elNode.textContent : '');
    const m = raw.match(/(\\d+)\\s*\\/\\s*(\\d+)/);
    if (m) return { loaded: Number(m[1]) || 0, total: Number(m[2]) || 0, text: raw };
    return { loaded: 0, total: 0, text: raw };
  }

  function findMoreButton() {
    if (isOnDetailDisplayRoute()) return null;
    const directSelectors = [
      '.sapMGrowingListTrigger',
      '.sapMListTblSubRow .sapMGrowingListTrigger',
      '[id$="-triggerList"]',
      '[id$="-trigger"]',
      '.sapMListGrowing',
      '[id$="-triggerInfo"]',
    ];
    for (let s = 0; s < directSelectors.length; s++) {
      const nodes = document.querySelectorAll(directSelectors[s]);
      for (let i = 0; i < nodes.length; i++) {
        const n = nodes[i];
        if (hudEl && hudEl.contains(n)) continue;
        if (!isVisible(n)) continue;
        const txt = cleanText((n.textContent || '') + ' ' + (n.getAttribute && n.getAttribute('aria-label') || ''));
        if (!/\\bmore\\b|\\bload\\s*more\\b|\\[\\s*\\d+\\s*\\/\\s*\\d+\\s*\\]/i.test(txt)) continue;
        if (/show\\s+more\\s+filter|more\\s+option|adapt\\s+filter|more\\s+info/i.test(txt)) continue;
        if (n.getAttribute('aria-disabled') === 'true' || n.disabled) continue;
        return n;
      }
    }
    const candidates = document.querySelectorAll('button, [role="button"], li.sapMGrowingListTrigger, div.sapMGrowingListTrigger, .sapMSLI, a');
    for (let i = 0; i < candidates.length; i++) {
      const c = candidates[i];
      if (hudEl && hudEl.contains(c)) continue;
      if (!isVisible(c) || isBtnDisabled(c)) continue;
      const txt = cleanText((c.textContent || '') + ' ' + (c.getAttribute && c.getAttribute('aria-label') || ''));
      if (!txt || txt.length > 56) continue;
      if (/^more(?:\\s*\\[?\\s*\\d+\\s*\\/\\s*\\d+\\s*\\]?)?$/i.test(txt) || /^load\\s*more\\b/i.test(txt)) {
        return c;
      }
    }
    return null;
  }

  let expandMoreInProgress = false;
  async function expandAllMoreRows(opts) {
    if (expandMoreInProgress) return scanBillingTable();
    expandMoreInProgress = true;
    const maxClicks = (opts && Number(opts.maxClicks)) || 40;
    const targetNorm = (opts && opts.targetNorm) ? String(opts.targetNorm) : '';
    const keepAliveSess = (opts && opts.sess) || null;
    try {
      let rows = scanBillingTable();
      if (targetNorm && rows.some((r) => r.norm === targetNorm)) return rows;
      let stalledAttempts = 0;
      const scrollBox = findTableScrollContainer();
      for (let clickNo = 0; clickNo < maxClicks; clickNo++) {
        if (keepAliveSess && (!state.session || !state.session.running)) break;
        if (isBusyOverlayVisible()) {
          pingBusyKeepAlive(keepAliveSess, '[SAP More] Loading more bills...');
          await delay(450);
          clickNo--;
          continue;
        }
        const expectedTotal = getExpectedBillingCount();
        const moreBtn = findMoreButton();
        if (!moreBtn) {
          // Support growingScrollToLoad tables (no More button visible, more rows load when scrolled to bottom)
          if (expectedTotal > 0 && rows.length < expectedTotal && scrollBox && stalledAttempts < 2) {
            const beforeCnt = rows.length;
            try { scrollBox.scrollTop = scrollBox.scrollHeight; } catch (e) {}
            await delay(1100);
            const nextRows = scanBillingTable();
            if (nextRows.length > beforeCnt) {
              rows = nextRows;
              stalledAttempts = 0;
              if (targetNorm && rows.some((r) => r.norm === targetNorm)) break;
              continue;
            }
            stalledAttempts += 1;
            continue;
          }
          break;
        }
        const beforeCount = rows.length;
        const prog = parseMoreProgress(moreBtn);
        const progStr = prog.total > 0 ? (prog.loaded + '/' + prog.total) : (expectedTotal > 0 ? (beforeCount + '/' + expectedTotal) : (beforeCount + '+'));
        const msg = '[SAP More] Expanding all bills (' + progStr + ' loaded)...';
        localStatus = msg;
        if (ui && ui.statusBar) ui.statusBar.textContent = msg;
        if (keepAliveSess) pingBusyKeepAlive(keepAliveSess, msg);
        try { moreBtn.scrollIntoView({ block: 'center', behavior: 'instant' }); } catch (e) {
          try { moreBtn.scrollIntoView(false); } catch (e2) {}
        }
        flashEl(moreBtn, '#0284c7');
        sapClick(moreBtn);
        // Also tap inner title/text node if SAP binds growing trigger inside wrapper
        const innerTrig = moreBtn.querySelector ? moreBtn.querySelector('.sapMGrowingListTriggerText, .sapMSLITitleOnly, button, [role="button"]') : null;
        if (innerTrig && innerTrig !== moreBtn) {
          try { innerTrig.click(); } catch (e) {}
        }
        // Wait for SAP to fetch & render the next batch of rows (up to 7s)
        const waitStart = Date.now();
        let grew = false;
        while (Date.now() - waitStart < 7000) {
          await delay(350);
          if (isBusyOverlayVisible()) {
            if (keepAliveSess) pingBusyKeepAlive(keepAliveSess, msg);
            continue;
          }
          const nextRows = scanBillingTable();
          if (nextRows.length > beforeCount) {
            rows = nextRows;
            grew = true;
            await delay(250);
            break;
          }
          if (!findMoreButton() && Date.now() - waitStart > 1000) {
            rows = nextRows;
            grew = true;
            break;
          }
        }
        if (targetNorm && rows.some((r) => r.norm === targetNorm)) break;
        if (!grew) {
          stalledAttempts += 1;
          rows = scanBillingTable();
          if (stalledAttempts >= 2) break;
        } else {
          stalledAttempts = 0;
        }
      }
      if (scrollBox) {
        try { scrollBox.scrollTop = 0; } catch (e) {}
      }
      return scanBillingTable();
    } finally {
      expandMoreInProgress = false;
    }
  }

  /* ---- MASTER-DETAIL DISPLAY SCREEN: SWITCH BILL IN LEFT "Billing Documents (N)" LIST ---- */
  function clickBillInDisplaySidebar(targetBillNo) {
    const targetNorm = normBill(targetBillNo);
    if (!targetNorm) return false;
    const maxLeftX = Math.max(360, window.innerWidth * 0.38);
    let clicked = false;

    // 1. Try clicking exact matching bill title / span / link in left sidebar
    const titleNodes = document.querySelectorAll('.sapMObjectIdentifierTitle, .sapMObjLTitle, .sapMLIB span, .sapMLIB a, .sapMLIB div, [role="listitem"] span, [role="option"] span, li span');
    for (let i = 0; i < titleNodes.length; i++) {
      const n = titleNodes[i];
      if (hudEl && hudEl.contains(n)) continue;
      if (!isVisible(n) || (n.children && n.children.length > 1)) continue;
      const r = n.getBoundingClientRect();
      if (r.left > maxLeftX || r.width > maxLeftX + 120 || r.height < 10 || r.height > 60) continue;
      const txt = cleanText(n.textContent).toUpperCase().replace(/\\s+/g, '');
      if (isBillToken(txt) && normBill(txt) === targetNorm) {
        const card = n.closest('.sapMLIB, [role="listitem"], [role="option"], .sapMObjectListItem, li') || n;
        flashEl(card, '#1d4ed8');
        sapClick(n);
        if (card !== n) sapClick(card);
        clicked = true;
        break;
      }
    }

    // 2. Fallback ONLY for multi-bill comma-separated lists (NEVER rewrite single-bill URLs!)
    try {
      const curHash = String(window.location.hash || '');
      const m = curHash.match(/(#?[^/]*\\/(?:detail|master)\\/display\\/([^/]+))/i);
      if (m && m[2] && m[2].indexOf(',') !== -1) {
        const listPart = m[2];
        const prefix = curHash.split(/\\/(?:detail|master)\\/display\\//i)[0] || '#BillingDocument-manage&';
        const nextHash = prefix + '/detail/display/' + listPart + '/' + encodeURIComponent(String(targetBillNo).toUpperCase());
        if (curHash !== nextHash) {
          setTimeout(() => {
            try {
              if (normBill(getActiveBillFromUrl()) !== targetNorm) {
                window.location.hash = nextHash;
              }
            } catch (e) {}
          }, clicked ? 220 : 30);
          return true;
        }
      }
    } catch (e) {}

    return clicked;
  }

  function findLeftMasterSidebarRightEdge() {
    const h = String(window.location.hash || window.location.href || '');
    // Single-bill /object/display/ view has NO left sidebar at all
    if (/\\/object\\/display\\//i.test(h)) return 0;
    const lists = document.querySelectorAll('.sapMSplitContainerMaster, .sapMFlexibleColumnLayoutMidColumn, .sapMList, [role="listbox"], aside');
    let bestRight = 0;
    for (let i = 0; i < lists.length; i++) {
      const elNode = lists[i];
      if (hudEl && hudEl.contains(elNode)) continue;
      if (!isVisible(elNode)) continue;
      const r = elNode.getBoundingClientRect();
      if (r.left > 40 || r.width < 120 || r.width > window.innerWidth * 0.42 || r.height < 120) continue;
      if (elNode.classList && elNode.classList.contains('sapMSplitContainerMaster')) return Math.max(0, r.right - 8);
      const txt = cleanText(elNode.textContent);
      if (/billing\\s*documents?\\s*\\(/i.test(txt) || (txt.match(/[A-Z]{0,4}\\d{7,12}/g) || []).length >= 2) {
        if (r.right > bestRight) bestRight = r.right;
      }
    }
    return bestRight > 0 ? Math.max(0, bestRight - 8) : 0;
  }

  function isRightPaneHeaderTextShowing(billNo) {
    const targetNorm = normBill(billNo);
    if (!targetNorm) return false;
    const minRightX = findLeftMasterSidebarRightEdge();
    // Pass 1: semantic Fiori object page header elements (fast, exact)
    const primaryHdrs = document.querySelectorAll('.sapUxAPObjectPageHeaderIdentifierTitle, .sapFDynamicPageTitleMain, .sapFDynamicPageTitleHeading, .sapUxAPObjectPageHeaderContent, .sapFDynamicPageHeader, h1, h2, h3');
    for (let i = 0; i < primaryHdrs.length; i++) {
      const h = primaryHdrs[i];
      if (hudEl && hudEl.contains(h)) continue;
      if (!isVisible(h)) continue;
      const r = h.getBoundingClientRect();
      if (r.left < minRightX || r.top > 340) continue;
      const t = cleanText(h.textContent).toUpperCase().replace(/\\s+/g, '');
      if (t === targetNorm || (t.length <= 120 && t.indexOf(targetNorm) !== -1)) return true;
    }
    // Pass 2: scan all visible header-band leaf spans/bdi/divs without broken 120-node cap!
    const leafHdrs = document.querySelectorAll('span, bdi, div');
    for (let i = 0; i < leafHdrs.length; i++) {
      const h = leafHdrs[i];
      if (hudEl && hudEl.contains(h)) continue;
      if (h.children && h.children.length > 2) continue;
      const t = cleanText(h.textContent).toUpperCase().replace(/\\s+/g, '');
      if (!t || t.length > 40 || t.indexOf(targetNorm) === -1) continue;
      if (!isVisible(h)) continue;
      const r = h.getBoundingClientRect();
      if (r.left < minRightX || r.top < 36 || r.top > 340) continue;
      return true;
    }
    return false;
  }

  function isRightPaneShowingBill(billNo) {
    const targetNorm = normBill(billNo);
    if (!targetNorm) return false;
    // TRUST URL directly when SAP explicitly puts the active bill in the route
    // (covers /object/display/PB..., /master/display/PB..., and /detail/display/PB1,PB2/PB2!)
    const urlBill = getActiveBillFromUrl();
    if (urlBill) return normBill(urlBill) === targetNorm;
    return isRightPaneHeaderTextShowing(billNo);
  }

  function findInlinePdfDialog() {
    const dlgs = document.querySelectorAll('[role="dialog"], .sapMDialog, .sapMPDFViewer');
    for (let i = 0; i < dlgs.length; i++) {
      const d = dlgs[i];
      if (hudEl && hudEl.contains(d)) continue;
      if (!isVisible(d)) continue;
      const hasFrame = Boolean(d.querySelector('iframe, embed, object, [class*="sapMPDFViewer"]'));
      const txt = cleanText(d.textContent);
      if (hasFrame || /preview|billing\\s*document.*pdf/i.test(txt)) return d;
    }
    return null;
  }

  function triggerInlinePdfPrint(dlg) {
    const btns = dlg.querySelectorAll(BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const b = closestBtn(btns[i]);
      if (!b || !isVisible(b) || isBtnDisabled(b)) continue;
      const lbl = getElLabel(b);
      if (/^print$/i.test(lbl) || (/\\bprint\\b/i.test(lbl) && !/preview|cancel/i.test(lbl))) {
        flashEl(b, '#059669');
        sapClick(b);
        return true;
      }
    }
    const iframe = dlg.querySelector('iframe');
    if (iframe && iframe.contentWindow) {
      try {
        iframe.contentWindow.print();
        return true;
      } catch (e) {}
    }
    return false;
  }

  function closeInlinePdfDialog(dlg) {
    const btns = dlg.querySelectorAll(BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const b = closestBtn(btns[i]);
      if (!b || !isVisible(b)) continue;
      if (/^(close|ok|cancel)$/i.test(getElLabel(b))) {
        sapClick(b);
        return true;
      }
    }
    return false;
  }

  /* ---- HARDENED BACKGROUND-SAFE IFRAME PRINT (FULL OFFSCREEN A4 + CONFIGURABLE SPOOLER SPACING + DEDUPE + 25s RETENTION) ---- */
  let lastIframePrintTs = 0;
  async function printPdfViaSameOriginIframe(pdfUrl, billNo) {
    try {
      const jobSig = String(billNo || '') + '::' + String(pdfUrl || '');
      if (lastIframeJobSig === jobSig && Date.now() - lastIframeJobTs < 8000) {
        return;
      }
      lastIframeJobSig = jobSig;
      lastIframeJobTs = Date.now();

      const minGap = Math.max(800, Number((state.settings && state.settings.spoolCooldownMs) || 1500));
      const sinceLast = Date.now() - lastIframePrintTs;
      if (lastIframePrintTs > 0 && sinceLast < minGap) {
        const waitMore = minGap - sinceLast;
        localStatus = '[Spooler Wait] Printer buffer clear hone me ' + (waitMore / 1000).toFixed(1) + 's...';
        syncHud();
        await delay(waitMore);
      }
      const urlBillCheck = extractBillFromUrl(pdfUrl);
      if (billNo && urlBillCheck && normBill(billNo) !== normBill(urlBillCheck)) {
        throw new Error('PDF MISMATCH! Expected ' + billNo + ' but got ' + urlBillCheck + ' — Print blocked');
      }
      // NEVER destroy previous iframe synchronously — let slow spoolers finish reading!
      localStatus = '[Pre-Verify] Downloading & checking PDF (' + (billNo || 'bill') + ')...';
      syncHud();
      let blob = null;
      let lastErr = '';
      for (let attempt = 1; attempt <= 3; attempt++) {
        try {
          const resp = await fetch(pdfUrl, { credentials: 'include', cache: 'no-store' });
          if (!resp.ok) throw new Error('HTTP ' + resp.status);
          const b = await resp.blob();
          if (!b || b.size < 1500 || /text\\/html/i.test(String(b.type || ''))) {
            throw new Error('Blank or HTML PDF (' + (b ? b.size : 0) + 'b) — print blocked');
          }
          const pdfHead = await b.slice(0, 16).text();
          if (!/^%PDF-/i.test(String(pdfHead || '').trim())) {
            throw new Error('Invalid PDF signature (not %PDF-) — print blocked');
          }
          blob = b;
          break;
        } catch (fetchErr) {
          lastErr = String(fetchErr && fetchErr.message ? fetchErr.message : fetchErr);
          if (attempt < 3) {
            localStatus = '[Retry ' + attempt + '/2] PDF fetch retry (' + (billNo || 'bill') + ')...';
            syncHud();
            await delay(attempt * 1100);
          }
        }
      }
      if (!blob) throw new Error(lastErr || 'PDF download failed');
      const blobUrl = URL.createObjectURL(blob);
      const iframe = document.createElement('iframe');
      // Full offscreen A4 dimensions prevent Chromium background-tab PDFium throttling & Print Failed errors
      iframe.style.cssText = 'position:fixed;left:-14000px;top:0;width:794px;height:1123px;border:0;opacity:1;pointer-events:none;z-index:-1;';
      iframe.src = blobUrl;

      let finished = false;
      let loadWatchTimer = null;
      let postPrintFallbackTimer = null;
      const clearPrintTimers = () => {
        if (loadWatchTimer) {
          clearTimeout(loadWatchTimer);
          loadWatchTimer = null;
        }
        if (postPrintFallbackTimer) {
          clearTimeout(postPrintFallbackTimer);
          postPrintFallbackTimer = null;
        }
      };
      const cleanupIsolatedIframeLater = () => {
        setTimeout(() => {
          try { URL.revokeObjectURL(blobUrl); } catch (e) {}
          if (iframe.parentNode) iframe.parentNode.removeChild(iframe);
        }, 25000);
      };
      const finishOnce = (why, verifiedFlag) => {
        if (finished) return;
        finished = true;
        clearPrintTimers();
        lastIframePrintTs = Date.now();
        try { window.removeEventListener('afterprint', onWinAfterPrint); } catch (e) {}
        cleanupIsolatedIframeLater();
        void send({ type: 'BILL_AFTERPRINT', reason: why || ('Iframe printed ' + billNo), printVerified: Boolean(verifiedFlag) });
      };
      const onWinAfterPrint = () => finishOnce('Iframe printed ' + billNo, true);
      window.addEventListener('afterprint', onWinAfterPrint);

      const attemptIframeCwPrint = (cw, tryNum) => {
        try {
          if (!cw || typeof cw.print !== 'function') {
            throw new Error('Iframe print API unavailable');
          }
          const tStart = Date.now();
          cw.print();
          if (!finished && Date.now() - tStart >= 800) {
            finishOnce('Iframe dialog closed ' + billNo, true);
            return;
          }
          // In Chrome --kiosk-printing silent mode, cw.print() returns in <50ms and PDFium inside blob: iframes often skips afterprint.
          const autoSec = Number((state.settings && state.settings.autoReturnSec) || 0);
          if (!finished && autoSec > 0 && !postPrintFallbackTimer) {
            const waitMs = Math.max(800, Math.round(autoSec * 1000));
            postPrintFallbackTimer = setTimeout(() => {
              finishOnce('Silent kiosk print sent ' + billNo, true);
            }, waitMs);
          }
        } catch (printErr) {
          if (tryNum < 3) {
            setTimeout(() => attemptIframeCwPrint(cw, tryNum + 1), 1100);
            return;
          }
          clearPrintTimers();
          try { window.removeEventListener('afterprint', onWinAfterPrint); } catch (e2) {}
          cleanupIsolatedIframeLater();
          localStatus = 'Iframe print error (' + (billNo || 'bill') + ') — sequence locked!';
          syncHud();
          if (state.session && state.session.running) {
            void send({ type: 'BILL_REPORT_FAILURE', billNo: billNo || '', reason: 'Printer spool / iframe error' });
          }
        }
      };

      loadWatchTimer = setTimeout(() => {
        if (finished) return;
        clearPrintTimers();
        try { window.removeEventListener('afterprint', onWinAfterPrint); } catch (e2) {}
        cleanupIsolatedIframeLater();
        localStatus = 'PDF viewer slow timeout (25s) — sequence locked!';
        syncHud();
        if (state.session && state.session.running) {
          void send({ type: 'BILL_REPORT_FAILURE', billNo: billNo || '', reason: 'PDF iframe viewer load timeout (25s)' });
        }
      }, 25000);

      iframe.onload = () => {
        if (loadWatchTimer) {
          clearTimeout(loadWatchTimer);
          loadWatchTimer = null;
        }
        // Use timer (not rAF) so unfocused background windows always fire PDFium print reliably
        setTimeout(() => {
          if (finished) return;
          try {
            const cw = iframe.contentWindow;
            if (!cw) throw new Error('No iframe contentWindow');
            try { cw.addEventListener('afterprint', () => finishOnce('Iframe printed ' + billNo)); } catch (e) {}
            attemptIframeCwPrint(cw, 1);
          } catch (e) {
            clearPrintTimers();
            try { window.removeEventListener('afterprint', onWinAfterPrint); } catch (e2) {}
            cleanupIsolatedIframeLater();
            localStatus = 'Iframe print blocked (' + (billNo || 'bill') + ') — sequence locked!';
            syncHud();
            if (state.session && state.session.running) {
              void send({ type: 'BILL_REPORT_FAILURE', billNo: billNo || '', reason: 'Iframe print blocked' });
            }
          }
        }, 450);
      };
      if (document.body) {
        document.body.appendChild(iframe);
      } else {
        throw new Error('Document body unavailable');
      }
    } catch (e) {
      const errTxt = String(e && e.message ? e.message : e);
      localStatus = 'Iframe fetch failed (' + errTxt + ') — sequence locked!';
      syncHud();
      if (state.session && state.session.running) {
        void send({ type: 'BILL_REPORT_FAILURE', billNo: billNo || '', reason: errTxt });
      }
    }
  }

  /* ---- LOOP EXECUTOR ---- */
  function ensureLoopTimer() {
    if (!IS_TOP || isBillingPdfPage()) return;
    if (loopTimer) return;
    loopTimer = setInterval(async () => {
      if (!state.session || !state.session.running) {
        clearInterval(loopTimer);
        loopTimer = null;
        return;
      }
      if (tickBusy) return;
      tickBusy = true;
      try {
        await runLoopTick();
      } finally {
        tickBusy = false;
      }
    }, 250);
  }

  async function runLoopTick() {
    const sess = state.session;
    if (!sess || !sess.running) return;
    if (isBillingPdfPage()) return;
    const now = Date.now();
    if (now - lastActionTs < 180) return;

    if (sess.phase === 'WAIT_LIST') {
      // If triggered by clicking Go, wait briefly so SAP starts refreshing & we don't scan stale pre-Go rows!
      if (sess.goWaitMinTs && now < Number(sess.goWaitMinTs)) {
        pingBusyKeepAlive(sess, '[SAP Wait] Go result load ho raha hai...');
        return;
      }
      if (isBusyOverlayVisible()) {
        pingBusyKeepAlive(sess, '[SAP Wait] Billing list load ho rahi hai...');
        return;
      }
      if (!backupRestoreAttempted) {
        await maybeRestoreBackupFromSapLocalStorage();
      }
      const cbOk = await verifyCreatedByGuardOrStop(true);
      if (!cbOk) return;
      let rows = scanBillingTable();
      if (rows.length > 0) {
        // CRITICAL v2.9 FIX: Expand ALL SAP "More [20/N]" pages (and scroll-to-load) FIRST before selecting or printing,
        // so ALL 10, 15, 20, 30, 40+ new bills are always picked up!
        const expTotal = getExpectedBillingCount();
        if (findMoreButton() || (expTotal > 0 && rows.length < expTotal)) {
          pingBusyKeepAlive(sess, '[SAP More] Loading all bills' + (expTotal > 0 ? (' (' + rows.length + '/' + expTotal + ')') : '') + '...');
          rows = await expandAllMoreRows({ sess, maxClicks: 40 });
          if (!state.session || !state.session.running) return;
        }
        const lockedCb = normalizeUserTokenText((state.settings && state.settings.lockedCreatedBy) || '');
        if (lockedCb) {
          const allowedList = lockedCb.split(',').map((s) => extractTokenUserId(s)).filter(Boolean);
          rows = rows.filter((r) => {
            if (!r.createdBy) return true;
            const rc = extractTokenUserId(r.createdBy);
            return !rc || allowedList.some((a) => rc === a || rc.indexOf(a) !== -1 || a.indexOf(rc) !== -1);
          });
        }
        scannedRows = rows;
        // Fresh Go scan: ALWAYS compute selection from current cutoff/history (never let stale selectedMap drop new bills or re-select old printed ones!)
        const nextSel = {};
        const rangeOn = Boolean(state.settings && state.settings.rangeEnabled);
        rows.forEach((r) => {
          const allowRp = Boolean(reprintApprovedMap[r.norm]);
          nextSel[r.norm] = rangeOn ? (r.isNew && (!r.alreadyPrinted || allowRp)) : (r.isNew && !r.alreadyPrinted);
        });
        selectedMap = nextSel;
        const chosenRows = rows.filter((r) => {
          if (r.alreadyPrinted && !reprintApprovedMap[r.norm]) return false;
          return Boolean(selectedMap[r.norm]);
        });
        const newBills = chosenRows.map((r) => r.billNo);
        newBills.sort(compareBills);
        const queueMeta = {};
        chosenRows.forEach((r) => {
          queueMeta[r.billNo] = {
            obdNo: r.obdNo || '',
            salesOrder: r.salesOrder || '',
            partyName: r.partyName || '',
            vehicleNo: r.vehicleNo || '',
            hasVehicleCol: Boolean(r.hasVehicleCol),
          };
          queueMeta[r.norm] = queueMeta[r.billNo];
        });
        if (newBills.length === 0) {
          await send({ type: 'BILL_STOP_SESSION', reason: 'Koi naya unprinted bill nahi mila (Last Printed: ' + (state.lastPrintedBillNo || 'None') + ')' });
          return;
        }
        // Optional Go Auto-Print checkbox: if unchecked, SELECT all NEW bills in SAP table & STOP cleanly for user review!
        const shouldAutoStart = Boolean(state.settings && state.settings.autoStartPrintAfterGo === true);
        if (!shouldAutoStart) {
          const wantSel = {};
          newBills.forEach((b) => { wantSel[normBill(b)] = true; });
          const freshRows = scanBillingTable();
          for (let i = 0; i < freshRows.length; i++) {
            await setRowChecked(freshRows[i], Boolean(wantSel[freshRows[i].norm]));
          }
          lastActionTs = now;
          const stopMsg = '⏸ Auto-Print OFF: ' + newBills.length + ' naya bill select ho gaya (Total ' + rows.length + ' scanned) — Check karke "Print Selected" dabayein.';
          localStatus = stopMsg;
          syncHud();
          await send({
            type: 'BILL_STOP_SESSION',
            phase: 'SELECT_DONE',
            reason: stopMsg,
          });
          return;
        }
        lastActionTs = now;
        const safeListHash = captureManageListHash();
        await send({
          type: 'BILL_PATCH_SESSION',
          bindDisplayTab: true,
          listRouteHash: safeListHash,
          patch: {
            phase: 'SELECT_AND_DISPLAY',
            queueBills: newBills,
            queueMeta,
            cursor: 0,
            statusMsg: 'Ticking ' + newBills.length + ' new bill(s) & clicking Display...',
          },
        });
      } else if (now - (sess.ts || 0) > 45000) {
        await send({ type: 'BILL_STOP_SESSION', reason: 'Paused: Go dabane ke baad billing table load nahi hui (45s timeout).' });
      }
      return;
    }

    if (sess.phase === 'SELECT_AND_DISPLAY') {
      if (isBusyOverlayVisible()) {
        pingBusyKeepAlive(sess, '[SAP Wait] Table settle ho rahi hai...');
        return;
      }
      captureManageListHash();
      let rows = scanBillingTable();
      if (rows.length === 0) {
        if (now - (sess.ts || 0) > 25000) {
          await send({ type: 'BILL_STOP_SESSION', reason: 'Paused: Manage Billing table rows nahi mile (25s) — "Go" dabakar Retry dabayein.' });
        }
        return;
      }
      const queue = Array.isArray(sess.queueBills) ? sess.queueBills : [];
      const curIdx = Math.max(0, Math.min(Number(sess.cursor || 0), Math.max(0, queue.length - 1)));
      const useSingleLoop = ((state.settings && state.settings.loopMode) || 'single') === 'single';
      // If SAP reset the list to 20 rows after Back navigation, auto-expand "More" until target bill appears!
      const targetForExpand = useSingleLoop && queue[curIdx] ? normBill(queue[curIdx]) : '';
      if (targetForExpand && !rows.some((r) => r.norm === targetForExpand) && findMoreButton()) {
        rows = await expandAllMoreRows({ sess, targetNorm: targetForExpand, maxClicks: 25 });
        if (!state.session || !state.session.running) return;
      } else if (!useSingleLoop && queue.some((b) => !rows.some((r) => r.norm === normBill(b))) && findMoreButton()) {
        rows = await expandAllMoreRows({ sess, maxClicks: 25 });
        if (!state.session || !state.session.running) return;
      }
      scannedRows = rows;
      const wantSet = {};
      if (useSingleLoop) {
        const oneBill = queue[curIdx];
        const allowRp = Boolean(sess.reprintNorms && oneBill && sess.reprintNorms[normBill(oneBill)]);
        if (oneBill && isInExactPrintedHistory(oneBill) && !allowRp) {
          lastActionTs = now;
          await send({ type: 'BILL_MARK_DONE_NEXT', reason: 'Already printed — double-print blocked (' + oneBill + ')' });
          return;
        }
        const targetRow = oneBill ? rows.find((r) => r.norm === normBill(oneBill)) : null;
        if (oneBill && !targetRow) {
          await send({ type: 'BILL_STOP_SESSION', reason: 'Paused: Target bill "' + oneBill + '" Manage Billing table me nahi mila — "Go" dabakar Retry dabayein.' });
          return;
        }
        if (state.settings && state.settings.requireVehicleNo !== false && targetRow && targetRow.hasVehicleCol && isMissingVehicleToken(targetRow.vehicleNo)) {
          lastActionTs = now;
          await send({
            type: 'BILL_REPORT_FAILURE',
            billNo: oneBill,
            reason: 'Vehicle No missing on Manage Billing table — Print blocked!',
          });
          return;
        }
        if (oneBill) wantSet[normBill(oneBill)] = true;
      } else {
        queue.forEach((b) => {
          const allowRp = Boolean(sess.reprintNorms && sess.reprintNorms[normBill(b)]);
          if (allowRp || !isInExactPrintedHistory(b)) wantSet[normBill(b)] = true;
        });
      }
      // Check ONLY target bill(s) and uncheck everything else (only re-query DOM if a toggle failed!)
      const liveRows = rows;
      const normsToProcess = rows.map((r) => r.norm);
      for (let i = 0; i < normsToProcess.length; i++) {
        const curNorm = normsToProcess[i];
        const wantChk = Boolean(wantSet[curNorm]);
        const liveRow = liveRows.find((r) => r.norm === curNorm);
        if (!liveRow) continue;
        if (isRowChecked(liveRow.chkEl, liveRow.rowEl) === wantChk) continue;
        const ok = await setRowChecked(liveRow, wantChk);
        if (!ok && !useSingleLoop) {
          const fresh = scanBillingTable().find((r) => r.norm === curNorm);
          if (fresh) await setRowChecked(fresh, wantChk);
        }
      }
      const verifyRows = scanBillingTable();
      const targetRows = verifyRows.filter((r) => Boolean(wantSet[r.norm]));
      for (let t = 0; t < targetRows.length; t++) {
        if (!isRowChecked(targetRows[t].chkEl, targetRows[t].rowEl)) {
          await delay(60);
          await setRowChecked(targetRows[t], true);
        }
      }
      if (targetRows.length > 0 && !targetRows.some((r) => isRowChecked(r.chkEl, r.rowEl))) {
        await send({ type: 'BILL_STOP_SESSION', reason: 'Bill checkbox select nahi ho paya (' + targetRows[0].billNo + ') — Row visible rakhkar Retry dabayein.' });
        return;
      }
      // Wait up to 3.6s for SAP UI5 async selection binding to enable Display button (fast 80ms polling!)
      let dispBtn = null;
      for (let poll = 0; poll < 45; poll++) {
        dispBtn = findDisplayBtn();
        if (dispBtn) break;
        await delay(80);
      }
      if (!dispBtn) {
        await send({ type: 'BILL_STOP_SESSION', reason: 'Display button enable nahi hua — "Pick Display" use karein ya checkbox check karein.' });
        return;
      }
      lastActionTs = Date.now();
      sidebarClickedFor = '';
      backAttempted = false;
      backAttemptCount = 0;
      historyBackTried = false;
      leftDisplayTs = 0;
      backStartHash = '';
      const preDisplayHash = captureManageListHash();
      flashEl(dispBtn, '#1d4ed8');
      sapClick(dispBtn);
      await send({
        type: 'BILL_PATCH_SESSION',
        bindDisplayTab: true,
        listRouteHash: preDisplayHash,
        patch: {
          phase: 'WAIT_DISPLAY',
          statusMsg: useSingleLoop
            ? ('Display clicked for Bill ' + (curIdx + 1) + '/' + queue.length + ': ' + (queue[curIdx] || '') + '...')
            : 'Display clicked — opening Billing Documents view...',
        },
      });
      return;
    }

    if (sess.phase === 'WAIT_DISPLAY') {
      if (isBusyOverlayVisible()) {
        pingBusyKeepAlive(sess, '[SAP Wait] Display page khul raha hai...');
        return;
      }
      const prevBtn = findPreviewBtn();
      if (prevBtn && isOnDetailDisplayRoute()) {
        lastActionTs = now;
        await send({
          type: 'BILL_PATCH_SESSION',
          bindDisplayTab: true,
          patch: { phase: 'AT_DISPLAY', statusMsg: 'Display ready! Starting bill preview loop...' },
        });
      } else if (now - (sess.ts || 0) > 35000) {
        await send({ type: 'BILL_STOP_SESSION', reason: 'Paused: Display screen par Preview button nahi mila.' });
      }
      return;
    }

    if (sess.phase === 'AT_DISPLAY') {
      const curBill = sess.queueBills && sess.queueBills[sess.cursor];
      if (!curBill) {
        await send({ type: 'BILL_PATCH_SESSION', patch: { phase: 'DESELECT_LIST', statusMsg: 'All bills done — returning to list to deselect...' } });
        return;
      }

      const staleDlg = findInlinePdfDialog();
      if (staleDlg) {
        closeInlinePdfDialog(staleDlg);
        await delay(350);
      }

      if (isBusyOverlayVisible()) {
        if (now - lastActionTs > 3500) {
          lastActionTs = now;
          await send({
            type: 'BILL_PATCH_SESSION',
            patch: { statusMsg: 'Waiting for SAP page to finish loading (' + curBill + ')...' },
          });
        }
        return;
      }

      // Step 1: Select curBill in the left "Billing Documents (N)" sidebar (skipped automatically when URL already matches curBill!)
      if (!isRightPaneShowingBill(curBill)) {
        if (sidebarClickedFor !== curBill) {
          sidebarClickedFor = curBill;
          sidebarMissCount = 0;
          sidebarClickTs = 0;
        }
        if (sidebarClickTs === 0 || now - sidebarClickTs > 1200) {
          sidebarClickTs = now;
          lastActionTs = now;
          const ok = clickBillInDisplaySidebar(curBill);
          if (ok) {
            sidebarMissCount = 0;
          } else {
            sidebarMissCount += 1;
            if (sidebarMissCount >= 3) {
              sidebarMissCount = 0;
              sidebarClickedFor = '';
              await send({
                type: 'BILL_PATCH_SESSION',
                bindDisplayTab: true,
                patch: {
                  phase: 'RETURN_TO_LIST_NEXT',
                  statusMsg: curBill + ' Display sidebar me nahi mila — List par wapas jakar select kar raha hai...',
                },
              });
              return;
            }
          }
          await send({
            type: 'BILL_PATCH_SESSION',
            bindDisplayTab: true,
            patch: {
              statusMsg: (ok ? 'Switching to ' : 'Selecting ') + curBill + ' (' + (sess.cursor + 1) + '/' + sess.queueBills.length + ')...',
            },
          });
        }
        return;
      }
      sidebarMissCount = 0;

      // Give UI5 right pane a brief settle moment after switching bills before clicking Preview
      if (sidebarClickedFor === curBill && now - sidebarClickTs < 220) {
        return;
      }

      // Step 1.5: Strict Vehicle No Check (if Manage Billing table or Display page explicitly shows Vehicle field blank)
      if (state.settings && state.settings.requireVehicleNo !== false) {
        const meta = (sess.queueMeta && (sess.queueMeta[curBill] || sess.queueMeta[normBill(curBill)])) || null;
        if (meta && meta.hasVehicleCol && isMissingVehicleToken(meta.vehicleNo)) {
          lastActionTs = Date.now();
          await send({
            type: 'BILL_REPORT_FAILURE',
            billNo: curBill,
            reason: 'Vehicle No missing on Manage Billing table — Print blocked!',
          });
          return;
        }
        const paneVeh = detectMissingVehicleOnDisplayPane();
        if (paneVeh && paneVeh.missing) {
          lastActionTs = Date.now();
          await send({
            type: 'BILL_REPORT_FAILURE',
            billNo: curBill,
            reason: 'Vehicle No missing on Billing Document (' + (paneVeh.label || 'Vehicle No') + ') — Print blocked!',
          });
          return;
        }
      }

      // Step 2: Confirm Preview button is visible & enabled
      const prevBtn = findPreviewBtn();
      if (!prevBtn) {
        if (now - lastActionTs > 2200) {
          lastActionTs = now;
          await send({
            type: 'BILL_PATCH_SESSION',
            patch: { statusMsg: 'Preview button dhund raha hai (' + curBill + ') — agar dikhe to "Pick Preview" dabayein.' },
          });
        }
        return;
      }

      lastActionTs = Date.now();
      sidebarClickedFor = '';

      // CRITICAL FIX: Set WAIT_PDF *BEFORE* clicking Preview so chrome.tabs.onCreated never races!
      await send({
        type: 'BILL_PATCH_SESSION',
        bindDisplayTab: true,
        patch: {
          phase: 'WAIT_PDF',
          pdfTabId: null,
          printTriggered: false,
          statusMsg: 'Preview clicked for ' + curBill + ' (' + (sess.cursor + 1) + '/' + sess.queueBills.length + ') — waiting for PDF...',
        },
      });
      await delay(40);
      flashEl(prevBtn, '#059669');
      sapClick(prevBtn);
      return;
    }

    if (sess.phase === 'WAIT_PDF') {
      const dlg = findInlinePdfDialog();
      if (dlg) {
        lastActionTs = Date.now();
        triggerInlinePdfPrint(dlg);
        await send({
          type: 'BILL_PATCH_SESSION',
          patch: { phase: 'AT_INLINE_PDF', statusMsg: 'Inline PDF open — Print ke baad Alt+Shift+N ya Close dabayein.' },
        });
        return;
      }
      if (isBusyOverlayVisible()) {
        pingBusyKeepAlive(sess, '[SAP Wait] PDF generate ho raha hai...');
      } else if (now - (sess.ts || 0) > 120000) {
        const curBill = (sess.queueBills && sess.queueBills[sess.cursor]) || '';
        await send({
          type: 'BILL_REPORT_FAILURE',
          billNo: curBill,
          reason: 'PDF load timeout (120s)',
        });
      }
      return;
    }

    if (sess.phase === 'AT_INLINE_PDF') {
      const dlg = findInlinePdfDialog();
      if (!dlg && now - (sess.ts || 0) > 1200) {
        await send({ type: 'BILL_MARK_DONE_NEXT', reason: 'Inline PDF closed' });
      }
      return;
    }

    if (sess.phase === 'IFRAME_PRINT') {
      if (now - (sess.ts || 0) > 120000) {
        const curBill = (sess.queueBills && sess.queueBills[sess.cursor]) || '';
        await send({
          type: 'BILL_REPORT_FAILURE',
          billNo: curBill,
          reason: 'Printer spooler watchdog timeout (120s)',
        });
      }
      return;
    }

    // Step 4b (1-by-1 Single Mode): Return to Manage Billing Documents list WITHOUT stripping My_View* / active filters!
    if (sess.phase === 'RETURN_TO_LIST_NEXT') {
      if (isOnDetailDisplayRoute()) {
        leftDisplayTs = 0;
        if (!backAttempted || now - lastActionTs > 2200) {
          const curHash = String(window.location.hash || '');
          const steppedWithinDisplay = Boolean(backAttempted && backStartHash && curHash !== backStartHash);
          backAttempted = true;
          backAttemptCount += 1;
          lastActionTs = now;
          pingBusyKeepAlive(sess, '[SAP Back] Returning to Manage Billing list...');
          const safeListHash = buildFilterSafeManageListHash(sess);
          if ((steppedWithinDisplay || backAttemptCount >= 3) && safeListHash) {
            try { window.location.hash = safeListHash; } catch (e) {}
            backStartHash = curHash;
            return;
          }
          backStartHash = curHash;
          const backBtn = findFioriBackBtn();
          if (backBtn) {
            sapClick(backBtn);
          } else if (safeListHash) {
            try { window.location.hash = safeListHash; } catch (e) {}
          } else if (!historyBackTried && backAttemptCount >= 2) {
            historyBackTried = true;
            try { window.history.back(); } catch (e) {}
          } else if (backAttemptCount >= 6) {
            backAttempted = false;
            backAttemptCount = 0;
            historyBackTried = false;
            leftDisplayTs = 0;
            backStartHash = '';
            await send({ type: 'BILL_STOP_SESSION', reason: 'Paused: Back button nahi mila. Filters safe rakhne ke liye auto-reload nahi kiya — Back dabakar Resume karein.' });
          }
        }
        return;
      }
      if (!leftDisplayTs) leftDisplayTs = now;
      if (isBusyOverlayVisible()) {
        pingBusyKeepAlive(sess, '[SAP Wait] List wapas load ho rahi hai...');
        return;
      }
      const rows = scanBillingTable();
      if (rows.length > 0) {
        backAttempted = false;
        backAttemptCount = 0;
        historyBackTried = false;
        leftDisplayTs = 0;
        backStartHash = '';
        lastActionTs = now;
        const nextBill = (sess.queueBills && sess.queueBills[sess.cursor]) || '';
        await send({
          type: 'BILL_PATCH_SESSION',
          bindDisplayTab: true,
          listRouteHash: captureManageListHash(),
          patch: {
            phase: 'SELECT_AND_DISPLAY',
            statusMsg: 'Ticking Next Bill (' + ((sess.cursor || 0) + 1) + '/' + (sess.queueBills ? sess.queueBills.length : 0) + '): ' + nextBill + '...',
          },
        });
      } else if (leftDisplayTs > 0 && now - leftDisplayTs > 30000) {
        backAttempted = false;
        backAttemptCount = 0;
        historyBackTried = false;
        leftDisplayTs = 0;
        backStartHash = '';
        await send({ type: 'BILL_STOP_SESSION', reason: 'Paused: Manage Billing list wapas load nahi hui (filters untouched).' });
      }
      return;
    }

    // Step 5: AFTER ALL PRINTED -> GO BACK TO LIST (FILTER-SAFE!) & DESELECT ALL CHECKBOXES (60+ SAFE)!
    if (sess.phase === 'DESELECT_LIST') {
      if (isOnDetailDisplayRoute()) {
        leftDisplayTs = 0;
        if (!backAttempted || now - lastActionTs > 2000) {
          const curHash = String(window.location.hash || '');
          const steppedWithinDisplay = Boolean(backAttempted && backStartHash && curHash !== backStartHash);
          backAttempted = true;
          backAttemptCount += 1;
          lastActionTs = now;
          pingBusyKeepAlive(sess, 'All bills printed — returning to Manage Billing list...');
          const safeListHash = buildFilterSafeManageListHash(sess);
          // In Multi mode (e.g. 60 bills), Fiori Back steps back 1 bill per click (B60->B59->B58); jump straight to saved filter-safe list hash!
          if ((steppedWithinDisplay || backAttemptCount >= 2) && safeListHash) {
            try { window.location.hash = safeListHash; } catch (e) {}
            backStartHash = curHash;
            return;
          }
          backStartHash = curHash;
          const backBtn = findFioriBackBtn();
          if (backBtn) {
            sapClick(backBtn);
          } else if (safeListHash) {
            try { window.location.hash = safeListHash; } catch (e) {}
          } else if (backAttemptCount < 5) {
            try { window.history.back(); } catch (e) {}
          } else {
            backAttempted = false;
            backAttemptCount = 0;
            historyBackTried = false;
            leftDisplayTs = 0;
            backStartHash = '';
            const fails = Array.isArray(sess.failedBills) ? sess.failedBills.length : 0;
            await send({
              type: 'BILL_STOP_SESSION',
              phase: 'DONE',
              reason: 'DONE! All processed' + (fails > 0 ? ' (' + fails + ' failed)' : '') + ' (filters safe rakhe gaye — Back dabakar list khol lein).',
            });
          }
        }
        return;
      }
      if (!leftDisplayTs) leftDisplayTs = now;
      if (isBusyOverlayVisible()) {
        pingBusyKeepAlive(sess, '[SAP Wait] Checkboxes clear karne ke liye list load ho rahi hai...');
        return;
      }
      // Give SAP UI5 ~350ms after returning from Display to finish rendering row selections before deselecting
      if (now - leftDisplayTs < 350) {
        return;
      }
      const rows = scanBillingTable();
      if (rows.length > 0) {
        lastActionTs = now;
        const totalDone = (sess.queueBills && sess.queueBills.length) || 0;
        let cleared = await deselectAllTableRows({ expectedCount: totalDone });
        await delay(250);
        // Second verification pass: if SAP re-applied selection or >20 rows were still checked, clear again!
        const stillAny = scanBillingTable().some((r) => r.chkEl && isRowChecked(r.chkEl, r.rowEl)) || Boolean(findDisplayBtn());
        if (stillAny) {
          const cleared2 = await deselectAllTableRows({ expectedCount: totalDone });
          cleared = Math.max(cleared, cleared2);
        }
        scannedRows = scanBillingTable();
        const fails = Array.isArray(sess.failedBills) ? sess.failedBills.length : 0;
        const okCnt = Math.max(0, totalDone - fails);
        backAttempted = false;
        backAttemptCount = 0;
        historyBackTried = false;
        leftDisplayTs = 0;
        backStartHash = '';
        await send({
          type: 'BILL_STOP_SESSION',
          phase: 'DONE',
          reason: 'DONE! ' + okCnt + '/' + totalDone + ' bill(s) printed' + (fails > 0 ? ' (' + fails + ' failed)' : '') + ' & ' + cleared + ' row(s) deselected (Last: ' + (state.lastPrintedBillNo || 'OK') + ')',
        });
      } else if (leftDisplayTs > 0 && now - leftDisplayTs > 30000) {
        backAttempted = false;
        backAttemptCount = 0;
        historyBackTried = false;
        leftDisplayTs = 0;
        backStartHash = '';
        const fails = Array.isArray(sess.failedBills) ? sess.failedBills.length : 0;
        await send({
          type: 'BILL_STOP_SESSION',
          phase: 'DONE',
          reason: 'DONE! All processed' + (fails > 0 ? ' (' + fails + ' failed)' : '') + ' (Last: ' + (state.lastPrintedBillNo || 'OK') + ') — list wapas khulne par Deselect dabayein.',
        });
      }
    }
  }

  /* ---- HUD ACTIONS ---- */
  async function scanNowIntoPanel() {
    if (!backupRestoreAttempted) {
      await maybeRestoreBackupFromSapLocalStorage();
    }
    let rows = scanBillingTable();
    const expTotal = getExpectedBillingCount();
    if (rows.length > 0 && (findMoreButton() || (expTotal > 0 && rows.length < expTotal))) {
      rows = await expandAllMoreRows({ maxClicks: 40 });
    }
    scannedRows = rows;
    const rangeOn = Boolean(state.settings && state.settings.rangeEnabled);
    const nextSel = {};
    rows.forEach((r) => {
      const allowRp = Boolean(reprintApprovedMap[r.norm]);
      if (r.alreadyPrinted && !allowRp) {
        nextSel[r.norm] = false;
      } else if (typeof selectedMap[r.norm] === 'boolean' && !rangeOn) {
        nextSel[r.norm] = r.isNew ? selectedMap[r.norm] : false;
      } else {
        nextSel[r.norm] = r.isNew && (!r.alreadyPrinted || allowRp);
      }
    });
    selectedMap = nextSel;
    const newCnt = rows.filter((r) => r.isNew && !r.alreadyPrinted).length;
    localStatus = rows.length > 0
      ? ('Found ' + rows.length + ' bill(s): ' + newCnt + ' NEW (after ' + (state.lastPrintedBillNo || 'start') + ')')
      : 'No billing rows visible — click Go first.';
    syncHud();
  }

  async function startPrintLoop(fromGo) {
    if (!IS_TOP) return;
    if (isBillingPdfPage()) {
      void send({ type: 'BILL_PRINT_NOW' });
      return;
    }

    if (isOnManageBillingListRoute()) {
      const cbOk = await verifyCreatedByGuardOrStop(false);
      if (!cbOk) return;
    }

    if (!backupRestoreAttempted) {
      await maybeRestoreBackupFromSapLocalStorage();
    }

    if (fromGo) {
      selectedMap = {};
      backAttempted = false;
      backAttemptCount = 0;
      historyBackTried = false;
      leftDisplayTs = 0;
      backStartHash = '';
      const goBtn = findGoBtn();
      if (goBtn) {
        flashEl(goBtn, '#1d4ed8');
        await send({
          type: 'BILL_START_SESSION',
          runMode: 'from_go',
          phase: 'WAIT_LIST',
          queueBills: [],
          listRouteHash: captureManageListHash(),
          goWaitMinTs: Date.now() + 1400,
          autoPopOut: Boolean(state.settings && state.settings.keepInOwnWindow === true),
          statusMsg: Boolean(state.settings && state.settings.autoStartPrintAfterGo === true)
            ? 'Go clicked — loading ALL new bills & starting print...'
            : 'Go clicked — loading & selecting ALL new bills (Auto-Print OFF)...',
        });
        botClickingGo = true;
        try { sapClick(goBtn); } finally { setTimeout(() => { botClickingGo = false; }, 600); }
        ensureLoopTimer();
        return;
      }
    }

    let rows = scanBillingTable();
    if (rows.length > 0) {
      const preChecked = rows.filter((r) => isRowChecked(r.chkEl, r.rowEl));
      const expTotal = getExpectedBillingCount();
      if (preChecked.length === 0 && (findMoreButton() || (expTotal > 0 && rows.length < expTotal))) {
        rows = await expandAllMoreRows({ maxClicks: 40 });
      }
      scannedRows = rows;
      const manuallyChecked = rows.filter((r) => isRowChecked(r.chkEl, r.rowEl));
      let chosenRows = [];
      let blockedStaleCount = 0;
      if (manuallyChecked.length > 0) {
        for (let mi = 0; mi < manuallyChecked.length; mi++) {
          const mr = manuallyChecked[mi];
          if (!mr.alreadyPrinted || reprintApprovedMap[mr.norm]) {
            chosenRows.push(mr);
          } else {
            blockedStaleCount++;
            // Clear stale already-printed checkbox left behind by powercut / interruption!
            await setRowChecked(mr, false);
          }
        }
      } else {
        chosenRows = rows.filter((r) => {
          if (typeof selectedMap[r.norm] === 'boolean') {
            return selectedMap[r.norm] && (!r.alreadyPrinted || Boolean(reprintApprovedMap[r.norm]));
          }
          return r.isNew && !r.alreadyPrinted;
        });
      }
      const toPrint = chosenRows.map((r) => r.billNo);
      toPrint.sort(compareBills);
      const queueMeta = {};
      const reprintNorms = {};
      chosenRows.forEach((r) => {
        queueMeta[r.billNo] = {
          obdNo: r.obdNo || '',
          salesOrder: r.salesOrder || '',
          partyName: r.partyName || '',
          vehicleNo: r.vehicleNo || '',
          hasVehicleCol: Boolean(r.hasVehicleCol),
        };
        queueMeta[r.norm] = queueMeta[r.billNo];
        if (reprintApprovedMap[r.norm]) reprintNorms[r.norm] = true;
      });
      if (toPrint.length === 0) {
        localStatus = blockedStaleCount > 0
          ? ('⚠ ' + blockedStaleCount + ' stale printed row(s) unchecked — Double-Print roka gaya! Naya bill chunein.')
          : 'Koi naya unprinted bill selected nahi hai.';
        syncHud();
        return;
      }
      backAttempted = false;
      backAttemptCount = 0;
      historyBackTried = false;
      leftDisplayTs = 0;
      backStartHash = '';
      await send({
        type: 'BILL_START_SESSION',
        runMode: 'from_list',
        phase: 'SELECT_AND_DISPLAY',
        queueBills: toPrint,
        queueMeta,
        reprintNorms,
        listRouteHash: captureManageListHash(),
        autoPopOut: Boolean(state.settings && state.settings.keepInOwnWindow === true),
        statusMsg: (blockedStaleCount > 0 ? ('[' + blockedStaleCount + ' already-printed skipped] ') : '') + 'Ticking ' + toPrint.length + ' bill(s) & clicking Display...',
      });
      ensureLoopTimer();
      return;
    }

    const prevBtn = findPreviewBtn();
    const dispBill = getActiveBillFromUrl();
    if (prevBtn && dispBill) {
      await send({
        type: 'BILL_START_SESSION',
        runMode: 'from_display',
        phase: 'AT_DISPLAY',
        queueBills: [dispBill],
        statusMsg: 'Single bill mode: Preview & Print ' + dispBill + '...',
      });
      ensureLoopTimer();
      return;
    }
    localStatus = 'Manage Billing table ya Go button nahi mila — "Pick Go" try karein.';
    syncHud();
  }

  /* ---- HUD UI (ZERO BLINK, ZERO innerHTML) ---- */
  function el(tag, css, text) {
    const n = document.createElement(tag);
    if (css) n.style.cssText = css;
    if (text !== undefined) n.textContent = text;
    return n;
  }

  function makeBtn(lbl, bg, fg, fn) {
    const b = el('button', 'border:1px solid rgba(15,23,42,0.18);border-radius:6px;padding:5px 7px;font-size:10.5px;font-weight:700;cursor:pointer;background:' + bg + ';color:' + fg + ';', lbl);
    b.type = 'button';
    b.addEventListener('click', fn);
    return b;
  }

  const BILL_THEMES = {
    light: { bg: '#ffffff', text: '#0f172a', border: '#0f172a', hdrBg: '#0f172a', hdrText: '#ffffff', cardBg: '#eff6ff', cardBorder: '#bfdbfe', subBg: '#f8fafc', subBorder: '#cbd5e1', muted: '#475569', accent: '#0ea5e9', accentText: '#0f172a', btnOffBg: '#1e293b', btnOffText: '#cbd5e1' },
    dark: { bg: '#0f172a', text: '#f1f5f9', border: '#38bdf8', hdrBg: '#020617', hdrText: '#f8fafc', cardBg: '#1e293b', cardBorder: '#334155', subBg: '#1e293b', subBorder: '#475569', muted: '#94a3b8', accent: '#38bdf8', accentText: '#020617', btnOffBg: '#1e293b', btnOffText: '#cbd5e1' },
    fiori: { bg: '#f5f8fc', text: '#1d2d3e', border: '#0a6ed1', hdrBg: '#0a6ed1', hdrText: '#ffffff', cardBg: '#e8f2fd', cardBorder: '#91c8f6', subBg: '#ffffff', subBorder: '#bccbdc', muted: '#475b70', accent: '#d1e8ff', accentText: '#0854a0', btnOffBg: '#0854a0', btnOffText: '#e8f2fd' },
    high: { bg: '#000000', text: '#fef08a', border: '#facc15', hdrBg: '#18181b', hdrText: '#facc15', cardBg: '#18181b', cardBorder: '#facc15', subBg: '#09090b', subBorder: '#facc15', muted: '#fde047', accent: '#facc15', accentText: '#000000', btnOffBg: '#27272a', btnOffText: '#fef08a' },
  };

  function pushPrintedBillsToAppPage(entries, force) {
    if (!IS_TOP || IS_SAP_PAGE || !Array.isArray(entries) || entries.length === 0) return;
    try {
      const cleaned = entries.slice(-300);
      localStorage.setItem('gd_bill_print_synced_bills_v1', JSON.stringify({ entries: cleaned, ts: Date.now() }));
      window.postMessage({ source: 'GD_BILL_BOT_SYNC_BILLS', entries: cleaned, force: Boolean(force) }, '*');
    } catch (e) {}
  }

  function applyBillHudDesign() {
    if (!hudEl) return;
    const set = state.settings || {};
    const src = (set.hudStyle && typeof set.hudStyle === 'object') ? set.hudStyle : {};
    const theme = BILL_THEMES[src.theme] ? src.theme : 'light';
    const density = (src.density === 'compact' || src.density === 'comfort') ? src.density : 'normal';
    const opNum = Number(src.opacity);
    const opacity = (opNum === 0.92 || opNum === 0.82) ? opNum : 1;
    const dock = src.dock === 'left' ? 'left' : 'right';
    const collapsed = Boolean(src.collapsed);
    const showCal = src.showCal !== false;
    const posLeft = (src.posLeft !== null && src.posLeft !== undefined && !Number.isNaN(Number(src.posLeft))) ? Number(src.posLeft) : null;
    const posTop = (src.posTop !== null && src.posTop !== undefined && !Number.isNaN(Number(src.posTop))) ? Number(src.posTop) : null;
    const width = Math.max(276, Math.min(440, Number(set.hudWidth) || 344));

    const pal = BILL_THEMES[theme];
    hudEl.style.width = width + 'px';
    hudEl.style.background = pal.bg;
    hudEl.style.color = pal.text;
    hudEl.style.borderColor = pal.border;
    hudEl.style.opacity = String(opacity);
    if (posLeft !== null && posTop !== null) {
      hudEl.style.right = 'auto';
      hudEl.style.left = Math.max(4, Math.min(window.innerWidth - 120, posLeft)) + 'px';
      hudEl.style.top = Math.max(4, Math.min(window.innerHeight - 46, posTop)) + 'px';
    } else if (dock === 'left') {
      hudEl.style.right = 'auto';
      hudEl.style.left = '18px';
    } else {
      hudEl.style.left = 'auto';
      hudEl.style.right = '18px';
    }

    if (ui) {
      if (ui.hdr) {
        ui.hdr.style.background = pal.hdrBg;
        ui.hdr.style.color = pal.hdrText;
      }
      if (ui.memCard) {
        ui.memCard.style.background = pal.cardBg;
        ui.memCard.style.borderColor = pal.cardBorder;
      }
      if (ui.memLbl) ui.memLbl.style.color = (theme === 'dark' || theme === 'high') ? pal.text : '#1e3a8a';
      if (ui.optCard) {
        ui.optCard.style.background = pal.subBg;
        ui.optCard.style.borderColor = pal.subBorder;
        ui.optCard.style.color = pal.text;
      }
      if (ui.listBox) {
        ui.listBox.style.background = pal.subBg;
        ui.listBox.style.borderColor = pal.subBorder;
        ui.listBox.style.maxHeight = density === 'compact' ? '82px' : density === 'comfort' ? '138px' : '110px';
      }
      if (ui.body) {
        ui.body.style.display = collapsed ? 'none' : 'flex';
        ui.body.style.padding = density === 'compact' ? '6px 7px' : density === 'comfort' ? '11px 12px' : '8px 10px';
        ui.body.style.gap = density === 'compact' ? '4px' : density === 'comfort' ? '8px' : '6px';
      }
      if (ui.miniBar) {
        ui.miniBar.style.display = collapsed ? 'flex' : 'none';
        ui.miniBar.style.background = pal.subBg;
        ui.miniBar.style.color = pal.text;
        ui.miniBar.style.borderTopColor = pal.subBorder;
      }
      if (ui.collapseBtn) {
        ui.collapseBtn.textContent = collapsed ? '+' : '—';
      }
      if (ui.designBox) {
        ui.designBox.style.display = (!collapsed && designDrawerOpen) ? 'flex' : 'none';
        ui.designBox.style.background = pal.subBg;
        ui.designBox.style.borderColor = pal.subBorder;
        ui.designBox.style.color = pal.text;
      }
      if (ui.designBtn) {
        ui.designBtn.style.background = designDrawerOpen ? pal.accent : pal.btnOffBg;
        ui.designBtn.style.color = designDrawerOpen ? pal.accentText : pal.btnOffText;
      }
      if (ui.calBar) ui.calBar.style.display = showCal ? 'flex' : 'none';
      if (ui.calToggleBtn) ui.calToggleBtn.textContent = showCal ? '⚙ Hide Pick Tools ▲' : '⚙ Show Pick Tools & Backup ▼';
      if (ui.widthBtns) {
        Object.keys(ui.widthBtns).forEach((k) => {
          const b = ui.widthBtns[k];
          const act = Number(k) === width;
          b.style.background = act ? pal.accent : pal.btnOffBg;
          b.style.color = act ? pal.accentText : pal.btnOffText;
        });
      }
      if (ui.themeBtns) {
        Object.keys(ui.themeBtns).forEach((k) => {
          const b = ui.themeBtns[k];
          const act = k === theme;
          b.style.background = act ? pal.accent : (theme === 'dark' || theme === 'high' ? '#1e293b' : '#ffffff');
          b.style.color = act ? pal.accentText : pal.text;
          b.style.borderColor = act ? pal.border : pal.subBorder;
        });
      }
      if (ui.densityBtns) {
        Object.keys(ui.densityBtns).forEach((k) => {
          const b = ui.densityBtns[k];
          const act = k === density;
          b.style.background = act ? pal.accent : (theme === 'dark' || theme === 'high' ? '#1e293b' : '#ffffff');
          b.style.color = act ? pal.accentText : pal.text;
          b.style.borderColor = act ? pal.border : pal.subBorder;
        });
      }
      if (ui.opacityBtns) {
        Object.keys(ui.opacityBtns).forEach((k) => {
          const b = ui.opacityBtns[k];
          const act = Number(k) === opacity;
          b.style.background = act ? pal.accent : (theme === 'dark' || theme === 'high' ? '#1e293b' : '#ffffff');
          b.style.color = act ? pal.accentText : pal.text;
          b.style.borderColor = act ? pal.border : pal.subBorder;
        });
      }
      if (ui.dockBtns) {
        Object.keys(ui.dockBtns).forEach((k) => {
          const b = ui.dockBtns[k];
          const act = k === dock && posLeft === null;
          b.style.background = act ? pal.accent : (theme === 'dark' || theme === 'high' ? '#1e293b' : '#ffffff');
          b.style.color = act ? pal.accentText : pal.text;
          b.style.borderColor = act ? pal.border : pal.subBorder;
        });
      }
    }
  }

  function mountHud() {
    if (!IS_TOP || hudEl) return;
    hudEl = el('div', 'position:fixed;top:56px;right:18px;width:344px;z-index:2147483640;background:#fff;border:2px solid #0f172a;border-radius:10px;box-shadow:0 12px 30px rgba(0,0,0,0.28);font-family:Segoe UI,system-ui,sans-serif;font-size:11.5px;color:#0f172a;overflow:hidden;');
    const hdr = el('div', 'background:#0f172a;color:#fff;padding:7px 9px;display:flex;align-items:center;justify-content:space-between;gap:4px;cursor:move;user-select:none;');
    hdr.appendChild(el('span', 'font-weight:700;font-size:11.5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;', 'GD · Bill Print Bot v3.4'));
    const hdrRight = el('div', 'display:flex;align-items:center;gap:3px;flex-shrink:0;');
    const designBtn = el('button', 'background:#1e293b;color:#cbd5e1;border:1px solid #475569;border-radius:3px;padding:1px 5px;cursor:pointer;font-size:9.5px;font-weight:800;', '🎨');
    designBtn.type = 'button';
    designBtn.title = 'Customize Theme, Density, Opacity & Dock Side';
    designBtn.addEventListener('click', (ev) => {
      ev.stopPropagation();
      designDrawerOpen = !designDrawerOpen;
      const curSt = (state.settings && state.settings.hudStyle) || {};
      if (designDrawerOpen && curSt.collapsed) {
        send({ type: 'BILL_UPDATE_SETTINGS', settings: { hudStyle: Object.assign({}, curSt, { collapsed: false }) } });
      }
      applyBillHudDesign();
    });
    hdrRight.appendChild(designBtn);
    const collapseBtn = el('button', 'background:#1e293b;color:#cbd5e1;border:1px solid #475569;border-radius:3px;padding:1px 6px;cursor:pointer;font-size:10px;font-weight:800;', '—');
    collapseBtn.type = 'button';
    collapseBtn.title = 'Mini-Pill Collapse / Expand';
    collapseBtn.addEventListener('click', (ev) => {
      ev.stopPropagation();
      const curSt = (state.settings && state.settings.hudStyle) || {};
      send({ type: 'BILL_UPDATE_SETTINGS', settings: { hudStyle: Object.assign({}, curSt, { collapsed: !curSt.collapsed }) } });
    });
    hdrRight.appendChild(collapseBtn);
    const widthBtns = {};
    [
      { w: 286, lbl: 'S' },
      { w: 344, lbl: 'M' },
      { w: 422, lbl: 'L' },
    ].forEach((sz) => {
      const sb = el('button', 'background:#1e293b;color:#cbd5e1;border:1px solid #475569;border-radius:3px;padding:1px 5px;cursor:pointer;font-size:9px;font-weight:800;', sz.lbl);
      sb.type = 'button';
      sb.addEventListener('click', (ev) => {
        ev.stopPropagation();
        send({ type: 'BILL_UPDATE_SETTINGS', settings: { hudWidth: sz.w } });
      });
      widthBtns[sz.w] = sb;
      hdrRight.appendChild(sb);
    });
    const xBtn = el('button', 'background:#334155;color:#fff;border:none;border-radius:4px;padding:1px 7px;margin-left:2px;cursor:pointer;font-weight:700;', 'X');
    xBtn.title = 'Close panel in ALL tabs';
    xBtn.addEventListener('click', () => send({ type: 'BILL_TOGGLE_HUD', open: false, closeAll: true }));
    hdrRight.appendChild(xBtn);
    hdr.appendChild(hdrRight);
    enableDrag(hdr, hudEl);
    hudEl.appendChild(hdr);

    const miniBar = el('div', 'display:none;align-items:center;justify-content:space-between;gap:6px;padding:5px 8px;border-top:1px solid #cbd5e1;');
    const miniText = el('span', 'font-size:10.5px;font-weight:700;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;flex:1;', 'Ready');
    const miniPlayBtn = makeBtn('▶ Print', '#0f766e', '#fff', () => {
      if (state.session && state.session.running) send({ type: 'BILL_STOP_SESSION', reason: 'Stopped from Mini-Pill.' });
      else void startPrintLoop(true);
    });
    miniPlayBtn.style.padding = '3px 8px';
    miniPlayBtn.style.fontSize = '10px';
    miniPlayBtn.style.flexShrink = '0';
    miniBar.appendChild(miniText);
    miniBar.appendChild(miniPlayBtn);
    hudEl.appendChild(miniBar);

    const designBox = el('div', 'display:none;flex-direction:column;gap:4px;padding:6px 9px;border-bottom:1px solid #cbd5e1;background:#f8fafc;');
    const themeBtns = {};
    const tRow = el('div', 'display:flex;align-items:center;gap:3px;');
    tRow.appendChild(el('span', 'font-size:9px;font-weight:800;min-width:44px;', 'Theme:'));
    [
      { id: 'light', label: 'Light' },
      { id: 'dark', label: 'Dark' },
      { id: 'fiori', label: 'Fiori' },
      { id: 'high', label: 'Contrast' },
    ].forEach((t) => {
      const tb = makeBtn(t.label, '#fff', '#0f172a', () => {
        const curSt = (state.settings && state.settings.hudStyle) || {};
        send({ type: 'BILL_UPDATE_SETTINGS', settings: { hudStyle: Object.assign({}, curSt, { theme: t.id }) } });
      });
      tb.style.flex = '1';
      tb.style.padding = '2px 4px';
      tb.style.fontSize = '9px';
      themeBtns[t.id] = tb;
      tRow.appendChild(tb);
    });
    designBox.appendChild(tRow);

    const dRow = el('div', 'display:flex;align-items:center;gap:3px;');
    dRow.appendChild(el('span', 'font-size:9px;font-weight:800;min-width:44px;', 'Spacing:'));
    const densityBtns = {};
    [
      { id: 'compact', label: 'Compact' },
      { id: 'normal', label: 'Normal' },
      { id: 'comfort', label: 'Comfort' },
    ].forEach((d) => {
      const db = makeBtn(d.label, '#fff', '#0f172a', () => {
        const curSt = (state.settings && state.settings.hudStyle) || {};
        send({ type: 'BILL_UPDATE_SETTINGS', settings: { hudStyle: Object.assign({}, curSt, { density: d.id }) } });
      });
      db.style.flex = '1';
      db.style.padding = '2px 4px';
      db.style.fontSize = '9px';
      densityBtns[d.id] = db;
      dRow.appendChild(db);
    });
    designBox.appendChild(dRow);

    const oRow = el('div', 'display:flex;align-items:center;gap:3px;');
    oRow.appendChild(el('span', 'font-size:9px;font-weight:800;min-width:44px;', 'Opacity:'));
    const opacityBtns = {};
    [
      { v: 1, label: '100%' },
      { v: 0.92, label: '92%' },
      { v: 0.82, label: '82%' },
    ].forEach((o) => {
      const ob = makeBtn(o.label, '#fff', '#0f172a', () => {
        const curSt = (state.settings && state.settings.hudStyle) || {};
        send({ type: 'BILL_UPDATE_SETTINGS', settings: { hudStyle: Object.assign({}, curSt, { opacity: o.v }) } });
      });
      ob.style.flex = '1';
      ob.style.padding = '2px 4px';
      ob.style.fontSize = '9px';
      opacityBtns[String(o.v)] = ob;
      oRow.appendChild(ob);
    });
    const dockBtns = {};
    [
      { id: 'left', label: '◀ L' },
      { id: 'right', label: 'R ▶' },
    ].forEach((dk) => {
      const dkb = makeBtn(dk.label, '#fff', '#0f172a', () => {
        const curSt = (state.settings && state.settings.hudStyle) || {};
        hudEl.style.top = '56px';
        send({ type: 'BILL_UPDATE_SETTINGS', settings: { hudStyle: Object.assign({}, curSt, { dock: dk.id, posLeft: null, posTop: null }) } });
      });
      dkb.style.padding = '2px 6px';
      dkb.style.fontSize = '9px';
      dockBtns[dk.id] = dkb;
      oRow.appendChild(dkb);
    });
    designBox.appendChild(oRow);
    hudEl.appendChild(designBox);

    const body = el('div', 'padding:8px 10px;display:flex;flex-direction:column;gap:6px;max-height:84vh;overflow-y:auto;');

    // Last Printed Bill Memory Card
    const memCard = el('div', 'background:#eff6ff;border:1px solid #bfdbfe;border-radius:6px;padding:6px 8px;display:flex;flex-direction:column;gap:4px;');
    const memLbl = el('div', 'font-weight:700;color:#1e3a8a;font-size:11px;', 'Last Printed Bill: None');
    memCard.appendChild(memLbl);
    const cutRow = el('div', 'display:flex;gap:4px;align-items:center;');
    const cutInp = document.createElement('input');
    cutInp.type = 'text';
    cutInp.placeholder = 'Set last bill (e.g. PB26248466)';
    cutInp.style.cssText = 'flex:1;border:1px solid #93c5fd;border-radius:4px;padding:3px 5px;font-size:10.5px;font-family:Consolas,monospace;background:#fff;color:#0f172a;';
    cutRow.appendChild(cutInp);
    cutRow.appendChild(makeBtn('Set', '#1d4ed8', '#fff', async () => {
      const v = cutInp.value.trim().toUpperCase();
      if (!v) return;
      selectedMap = {};
      cutInp.value = '';
      try {
        const curRaw = localStorage.getItem(KEY_SAP_BACKUP);
        const curBkp = curRaw ? JSON.parse(curRaw) : {};
        localStorage.setItem(KEY_SAP_BACKUP, JSON.stringify(Object.assign({}, curBkp, {
          lastPrintedBillNo: v,
          manualCutoffAt: Date.now(),
          manualResetAt: 0,
          savedAt: Date.now(),
        })));
      } catch (e) {}
      const resp = await send({ type: 'BILL_SET_LAST_PRINTED', billNo: v });
      await refresh();
      await scanNowIntoPanel();
      const clr = (resp && resp.clearedFailed) ? resp.clearedFailed : 0;
      localStatus = 'Cutoff set: ' + v + (clr > 0 ? (' (' + clr + ' old failed bill(s) cleared)') : ' (old failed bills cleared)');
      syncHud();
    }));
    cutRow.appendChild(makeBtn('Reset', '#fee2e2', '#991b1b', async () => {
      selectedMap = {};
      try {
        const curRaw = localStorage.getItem(KEY_SAP_BACKUP);
        const curBkp = curRaw ? JSON.parse(curRaw) : {};
        localStorage.setItem(KEY_SAP_BACKUP, JSON.stringify({
          lastPrintedBillNo: '',
          printedHistory: [],
          lockedCreatedBy: String(curBkp.lockedCreatedBy || (state.settings && state.settings.lockedCreatedBy) || ''),
          autoStartPrintAfterGo: Boolean(state.settings && state.settings.autoStartPrintAfterGo === true),
          autoStartPrintAfterGoV31: true,
          manualResetAt: Date.now(),
          savedAt: Date.now(),
        }));
      } catch (e) {}
      await send({ type: 'BILL_RESET_HISTORY' });
      await refresh();
    }));
    memCard.appendChild(cutRow);

    // Custom Range Reprint Bar (From -> To)
    const rangeRow = el('div', 'display:flex;gap:3px;align-items:center;padding-top:3px;border-top:1px dashed #bfdbfe;');
    const rangeToggleBtn = makeBtn('Range: OFF', '#e2e8f0', '#334155', () => {
      const nextEn = !(state.settings && state.settings.rangeEnabled);
      selectedMap = {};
      send({
        type: 'BILL_UPDATE_SETTINGS',
        settings: {
          rangeEnabled: nextEn,
          rangeFrom: fromInp.value.trim().toUpperCase(),
          rangeTo: toInp.value.trim().toUpperCase(),
        },
      }).then(() => scanNowIntoPanel());
    });
    rangeToggleBtn.style.padding = '2px 5px';
    rangeToggleBtn.style.fontSize = '9.5px';
    const fromInp = document.createElement('input');
    fromInp.type = 'text';
    fromInp.placeholder = 'From Bill';
    fromInp.style.cssText = 'width:82px;border:1px solid #93c5fd;border-radius:4px;padding:2px 4px;font-size:10px;font-family:Consolas,monospace;background:#fff;color:#0f172a;';
    const toInp = document.createElement('input');
    toInp.type = 'text';
    toInp.placeholder = 'To Bill';
    toInp.style.cssText = 'width:82px;border:1px solid #93c5fd;border-radius:4px;padding:2px 4px;font-size:10px;font-family:Consolas,monospace;background:#fff;color:#0f172a;';
    const applyRangeBtn = makeBtn('Scan', '#0369a1', '#fff', () => {
      selectedMap = {};
      send({
        type: 'BILL_UPDATE_SETTINGS',
        settings: {
          rangeEnabled: true,
          rangeFrom: fromInp.value.trim().toUpperCase(),
          rangeTo: toInp.value.trim().toUpperCase(),
        },
      }).then(() => scanNowIntoPanel());
    });
    applyRangeBtn.style.padding = '2px 6px';
    applyRangeBtn.style.fontSize = '9.5px';
    rangeRow.appendChild(rangeToggleBtn);
    rangeRow.appendChild(fromInp);
    rangeRow.appendChild(toInp);
    rangeRow.appendChild(applyRangeBtn);
    memCard.appendChild(rangeRow);
    body.appendChild(memCard);

    // Main Start / Stop
    const startBtn = makeBtn('▶ Go → Select New → Display → Print Loop', '#0f766e', '#fff', () => {
      if (state.session && state.session.running) send({ type: 'BILL_STOP_SESSION', reason: 'Stopped by user.' });
      else void startPrintLoop(true);
    });
    startBtn.style.padding = '7px';
    startBtn.style.fontSize = '11px';
    body.appendChild(startBtn);

    // Optional Go Auto-Print Toggle Checkbox (Checked = Go auto-starts print; Unchecked = Go selects all NEW bills & stops)
    const goAutoPrintRow = el('label', 'display:flex;align-items:center;gap:6px;padding:4px 7px;border-radius:5px;border:1px solid #cbd5e1;background:#f8fafc;cursor:pointer;font-size:10px;font-weight:700;color:#0f172a;user-select:none;');
    const goAutoPrintChk = document.createElement('input');
    goAutoPrintChk.type = 'checkbox';
    goAutoPrintChk.checked = false;
    goAutoPrintChk.style.cssText = 'margin:0;cursor:pointer;accent-color:#0f766e;width:13px;height:13px;flex-shrink:0;';
    const goAutoPrintTxt = el('span', 'flex:1;line-height:1.25;', 'Go par Auto-Print Start (Default OFF — Sirf Select & Stop)');
    goAutoPrintChk.addEventListener('change', () => {
      const nextVal = Boolean(goAutoPrintChk.checked);
      if (state.settings) state.settings.autoStartPrintAfterGo = nextVal;
      try {
        const curRaw = localStorage.getItem(KEY_SAP_BACKUP);
        const curBkp = curRaw ? JSON.parse(curRaw) : {};
        localStorage.setItem(KEY_SAP_BACKUP, JSON.stringify(Object.assign({}, curBkp, { autoStartPrintAfterGo: nextVal, autoStartPrintAfterGoV31: true, savedAt: Date.now() })));
      } catch (e) {}
      localStatus = nextVal
        ? 'Go mode: Auto-Print ON (Go dabate hi naye bills print honge).'
        : 'Go mode: Sirf Select & Stop (Go par print start nahi hoga — check karke "Print Selected" dabayein).';
      send({ type: 'BILL_UPDATE_SETTINGS', settings: { autoStartPrintAfterGo: nextVal } });
      syncHud();
    });
    goAutoPrintRow.title = 'Checked: Go dabate hi sabhi naye bill select + auto-print start. Unchecked: Go par sabhi naye bill select hokar bot ruk jayega (manual Print Selected dabana hoga).';
    goAutoPrintRow.appendChild(goAutoPrintChk);
    goAutoPrintRow.appendChild(goAutoPrintTxt);
    body.appendChild(goAutoPrintRow);

    const g1 = el('div', 'display:grid;grid-template-columns:1fr 1fr;gap:4px;');
    g1.appendChild(makeBtn('Scan Bills', '#0369a1', '#fff', () => scanNowIntoPanel()));
    g1.appendChild(makeBtn('Print Selected', '#4338ca', '#fff', () => void startPrintLoop(false)));
    body.appendChild(g1);

    const g2 = el('div', 'display:grid;grid-template-columns:1fr 1.25fr 0.9fr;gap:4px;');
    const printNowBtn = makeBtn('Print Now', '#059669', '#fff', () => {
      if (isBillingPdfPage()) void send({ type: 'BILL_PRINT_NOW' });
      else {
        const dlg = findInlinePdfDialog();
        if (dlg) triggerInlinePdfPrint(dlg);
        else { localStatus = 'Koi PDF open nahi hai.'; syncHud(); }
      }
    });
    const nextBtn = makeBtn('✓ Next (Alt+Shift+N)', '#b45309', '#fff', () => {
      send({ type: 'BILL_MARK_DONE_NEXT', reason: 'Manual Next' });
    });
    const deselBtn = makeBtn('Deselect All', '#64748b', '#fff', async () => {
      const cnt = await deselectAllTableRows();
      localStatus = cnt > 0 ? (cnt + ' row(s) deselected!') : 'All checkboxes already unchecked.';
      syncHud();
    });
    g2.appendChild(printNowBtn);
    g2.appendChild(nextBtn);
    g2.appendChild(deselBtn);
    body.appendChild(g2);

    // Return Mode & Print Engine + 1-Click Print Presets
    const optCard = el('div', 'background:#f8fafc;border:1px solid #cbd5e1;border-radius:6px;padding:5px 7px;display:flex;flex-direction:column;gap:4px;');
    optCard.appendChild(el('div', 'font-size:9.5px;font-weight:700;color:#475569;', '1-Click Print Presets (--kiosk-printing · Spool Safe):'));
    const presetRow = el('div', 'display:grid;grid-template-columns:repeat(5,1fr);gap:2px;');
    const BILL_PRESETS = [
      { id: 'turbo1', lbl: '🚀 1s', sec: 1, spoolMs: 1000, eng: 'iframe', loop: 'single', copies: 1, tip: 'Ultra-Fast Single 1s gap: Local/USB fast printer ke liye sabse tez!' },
      { id: 'multiFast', lbl: '🚀 Multi', sec: 1, spoolMs: 1200, eng: 'iframe', loop: 'multi', copies: 1, tip: 'Multi Fast 1.2s gap: Sidebar switch ke saath super-fast bulk printing!' },
      { id: 'fast2', lbl: '⚡ 1.5s', sec: 2, spoolMs: 1500, eng: 'iframe', loop: 'single', copies: 1, tip: 'Fast Default 1.5s spooler gap: Balanced speed + safety' },
      { id: 'safe4', lbl: '✅ 4.5s', sec: 4, spoolMs: 4500, eng: 'iframe', loop: 'single', copies: 1, tip: 'Safe Standard 4.5s spooler gap: Slow network printer ke liye Best' },
      { id: 'copy2', lbl: '📄 2×', sec: 2, spoolMs: 2000, eng: 'iframe', loop: 'single', copies: 2, tip: '2× Copy Pack: Har bill ki 2 copies + 2s gap' },
    ];
    const presetBtns = {};
    BILL_PRESETS.forEach((p) => {
      const pb = makeBtn(p.lbl, '#fff', '#0f172a', () => {
        localStatus = 'Preset active: ' + p.lbl;
        send({
          type: 'BILL_UPDATE_SETTINGS',
          settings: { autoReturnSec: p.sec, spoolCooldownMs: p.spoolMs, printEngine: p.eng, loopMode: p.loop, copies: p.copies },
        });
      });
      pb.title = p.tip;
      pb.style.padding = '3px 2px';
      pb.style.fontSize = '8.5px';
      presetBtns[p.id] = pb;
      presetRow.appendChild(pb);
    });
    optCard.appendChild(presetRow);

    optCard.appendChild(el('div', 'font-size:9.5px;font-weight:700;color:#475569;margin-top:2px;', 'Tab Switch Delay (1s-8s = --kiosk-printing Auto):'));
    const modeRow = el('div', 'display:grid;grid-template-columns:1.15fr 0.65fr 0.65fr 0.65fr 0.65fr 0.65fr;gap:3px;');
    const modeBtns = {};
    [
      { sec: 0, lbl: 'Enter' },
      { sec: 1, lbl: '1s' },
      { sec: 2, lbl: '2s' },
      { sec: 4, lbl: '4s' },
      { sec: 6, lbl: '6s' },
      { sec: 8, lbl: '8s' },
    ].forEach((m) => {
      const mb = makeBtn(m.lbl, '#fff', '#334155', () => {
        send({ type: 'BILL_UPDATE_SETTINGS', settings: { autoReturnSec: m.sec } });
      });
      mb.style.padding = '3px 2px';
      mb.style.fontSize = '9px';
      modeBtns[m.sec] = mb;
      modeRow.appendChild(mb);
    });
    optCard.appendChild(modeRow);

    const engRow = el('div', 'display:grid;grid-template-columns:1fr 1fr;gap:3px;margin-top:2px;');
    const engBtns = {};
    [
      { id: 'iframe', lbl: 'Iframe Print (Best)' },
      { id: 'tab', lbl: 'Tab Print' },
    ].forEach((e) => {
      const eb = makeBtn(e.lbl, '#fff', '#334155', () => {
        send({ type: 'BILL_UPDATE_SETTINGS', settings: { printEngine: e.id } });
      });
      eb.style.padding = '3px 2px';
      eb.style.fontSize = '9.5px';
      engBtns[e.id] = eb;
      engRow.appendChild(eb);
    });
    optCard.appendChild(engRow);

    const loopRow = el('div', 'display:grid;grid-template-columns:1.25fr 0.85fr;gap:3px;margin-top:2px;');
    const loopBtns = {};
    [
      { id: 'single', lbl: 'Loop: 1-by-1 (Best)' },
      { id: 'multi', lbl: 'Loop: Multi' },
    ].forEach((lm) => {
      const lb = makeBtn(lm.lbl, '#fff', '#334155', () => {
        send({ type: 'BILL_UPDATE_SETTINGS', settings: { loopMode: lm.id } });
      });
      lb.style.padding = '3px 2px';
      lb.style.fontSize = '9.5px';
      loopBtns[lm.id] = lb;
      loopRow.appendChild(lb);
    });
    optCard.appendChild(loopRow);

    const utilRow = el('div', 'display:grid;grid-template-columns:1fr 1fr 1fr 1fr;gap:3px;margin-top:2px;');
    const copiesBtn = makeBtn('1× Copy', '#fff', '#334155', () => {
      const curC = (state.settings && Number(state.settings.copies) === 2) ? 2 : 1;
      const nextC = curC === 2 ? 1 : 2;
      send({ type: 'BILL_UPDATE_SETTINGS', settings: { copies: nextC } });
    });
    copiesBtn.style.padding = '3px 2px';
    copiesBtn.style.fontSize = '9px';
    const alertBtn = makeBtn('🔔 Alerts', '#0f766e', '#fff', () => {
      const nextAlert = !(state.settings && state.settings.soundAlerts !== false);
      send({ type: 'BILL_UPDATE_SETTINGS', settings: { soundAlerts: nextAlert } });
      if (nextAlert) playBillAlertSound('done');
    });
    alertBtn.style.padding = '3px 2px';
    alertBtn.style.fontSize = '9px';
    const syncAppBtn = makeBtn('Sync→App', '#1d4ed8', '#fff', async () => {
      const r = await send({ type: 'BILL_PUSH_NOW' });
      const cnt = (r && r.count) || 0;
      localStatus = cnt > 0
        ? ('Synced ' + cnt + ' printed bill(s) -> GaadiDispatch!')
        : 'Abhi koi printed bill log nahi hai.';
      syncHud();
    });
    syncAppBtn.style.padding = '3px 2px';
    syncAppBtn.style.fontSize = '9px';
    syncAppBtn.title = 'Printed Bills ko open GaadiDispatch App tab me auto-save karein';
    const exportCsvBtn = makeBtn('Log CSV', '#0f172a', '#fff', () => {
      const hist = Array.isArray(state.printedHistory) ? state.printedHistory : [];
      if (hist.length === 0) {
        localStatus = 'Abhi koi printed bill history nahi hai.';
        syncHud();
        return;
      }
      const esc = (v) => '"' + String(v || '').replace(/"/g, '""') + '"';
      const csvRows = ['Bill No,OBD No,Sales Order,Party Name,Normalized,Printed At'].concat(
        hist.map((h) => [esc(h.billNo), esc(h.obdNo || ''), esc(h.salesOrder || ''), esc(h.partyName || ''), esc(h.norm), esc(h.at)].join(','))
      );
      const blob = new Blob([csvRows.join('\\n')], { type: 'text/csv;charset=utf-8;' });
      const u = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = u;
      a.download = 'Bill_Print_Log_' + new Date().toISOString().slice(0, 10) + '.csv';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(u), 1500);
      localStatus = 'Exported ' + hist.length + ' printed bill(s) CSV!';
      syncHud();
    });
    exportCsvBtn.style.padding = '3px 2px';
    exportCsvBtn.style.fontSize = '9px';
    utilRow.appendChild(copiesBtn);
    utilRow.appendChild(alertBtn);
    utilRow.appendChild(syncAppBtn);
    utilRow.appendChild(exportCsvBtn);
    optCard.appendChild(utilRow);

    const safeRow = el('div', 'display:grid;grid-template-columns:1fr 1fr 0.72fr;gap:3px;margin-top:2px;');
    const autoGoBtn = makeBtn('⚡ Auto-Go: OFF', '#e2e8f0', '#475569', () => {
      const nextVal = !(state.settings && state.settings.autoPrintOnGo === true);
      send({ type: 'BILL_UPDATE_SETTINGS', settings: { autoPrintOnGo: nextVal } });
    });
    autoGoBtn.style.padding = '3px 2px';
    autoGoBtn.style.fontSize = '9px';
    autoGoBtn.title = 'Default OFF. ON karne par Manage Billing par Go dabate hi naye bills scan honge (print sirf tab hoga jab upar "Go par Auto-Print Start" check ho)!';
    const ownWinBtn = makeBtn('🪟 Tab: Same', '#0f766e', '#fff', () => {
      const nextVal = !(state.settings && state.settings.keepInOwnWindow === true);
      send({ type: 'BILL_UPDATE_SETTINGS', settings: { keepInOwnWindow: nextVal } });
    });
    ownWinBtn.style.padding = '3px 2px';
    ownWinBtn.style.fontSize = '9px';
    ownWinBtn.title = 'Default OFF (Same Tab) — SAP Filter Layout & Created By safe rehta hai!';
    const popOutBtn = makeBtn('Pop Out ↗', '#334155', '#fff', async () => {
      const r = await send({ type: 'BILL_POP_OUT_WINDOW' });
      localStatus = (r && r.ok)
        ? 'SAP Print tab alag background window me shift ho gaya — GaadiDispatch freely chalayein!'
        : 'Tab pehle se alag window me hai.';
      syncHud();
    });
    popOutBtn.style.padding = '3px 2px';
    popOutBtn.style.fontSize = '9px';
    popOutBtn.title = 'Sirf chaho tabhi manual click se SAP tab ko alag window me shift karein';
    safeRow.appendChild(autoGoBtn);
    safeRow.appendChild(ownWinBtn);
    safeRow.appendChild(popOutBtn);
    optCard.appendChild(safeRow);

    const guardRow = el('div', 'display:grid;grid-template-columns:1fr 1fr 1fr;gap:3px;margin-top:2px;');
    const seqLockBtn = makeBtn('🛡 Seq Lock: ON', '#0f766e', '#fff', () => {
      const nextVal = !(state.settings && state.settings.pauseOnPrintError !== false);
      send({ type: 'BILL_UPDATE_SETTINGS', settings: { pauseOnPrintError: nextVal } });
    });
    seqLockBtn.style.padding = '3px 2px';
    seqLockBtn.style.fontSize = '9px';
    seqLockBtn.title = 'ON: Error ya printer delay par agla bill skip nahi karega (in-place pause for Retry)';
    const cbGuardBtn = makeBtn('🔒 CB Guard: ON', '#1d4ed8', '#fff', () => {
      const curReq = !state.settings || state.settings.requireCreatedByFilter !== false;
      const curLock = (state.settings && state.settings.lockedCreatedBy) || '';
      if (curReq && curLock) {
        send({ type: 'BILL_UPDATE_SETTINGS', settings: { lockedCreatedBy: '' } });
        localStatus = 'Locked Created By clear kar diya — agle scan par naya Created By lock hoga.';
        syncHud();
      } else {
        send({ type: 'BILL_UPDATE_SETTINGS', settings: { requireCreatedByFilter: !curReq, lockedCreatedBy: '' } });
      }
    });
    cbGuardBtn.style.padding = '3px 2px';
    cbGuardBtn.style.fontSize = '9px';
    cbGuardBtn.title = 'Created By Filter Guard: Empty ya dusre user ka filter hone par Auto-Go/Print rokta hai (click to reset lock)';
    const vehGuardBtn = makeBtn('🚛 Veh Check: ON', '#0f766e', '#fff', () => {
      const nextVal = !(state.settings && state.settings.requireVehicleNo !== false);
      send({ type: 'BILL_UPDATE_SETTINGS', settings: { requireVehicleNo: nextVal } });
    });
    vehGuardBtn.style.padding = '3px 2px';
    vehGuardBtn.style.fontSize = '9px';
    vehGuardBtn.title = 'ON: Agar SAP table ya Billing Display me Vehicle No blank ho to print rok dega (Column na ho to safe skip)';
    guardRow.appendChild(seqLockBtn);
    guardRow.appendChild(cbGuardBtn);
    guardRow.appendChild(vehGuardBtn);
    optCard.appendChild(guardRow);

    body.appendChild(optCard);

    // Failed & Powercut Recovery Box (Persistent — excludes exact printed history, never hidden by Last Printed cutoff!)
    const failedWrap = el('div', 'display:none;flex-direction:column;gap:4px;border:1px solid #fca5a5;background:#fef2f2;border-radius:6px;padding:5px 6px;');
    const failedHdr = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;');
    const failedTitle = el('span', 'font-size:9.5px;font-weight:800;color:#991b1b;', 'Pending / Failed (0)');
    const failedBtnGrp = el('div', 'display:flex;gap:3px;');
    async function runRetryFailedBills() {
      const cbOk = await verifyCreatedByGuardOrStop(false);
      if (!cbOk) return;
      const rawFails = Array.isArray(state.failedBills)
        ? state.failedBills
        : ((state.session && Array.isArray(state.session.failedBills)) ? state.session.failedBills : []);
      const unprinted = rawFails.filter((f) => f && f.billNo && !isInExactPrintedHistory(f.billNo));
      if (unprinted.length === 0) {
        localStatus = 'Sabhi failed bills pehle hi print ho chuke hain — Double-Print blocked!';
        syncHud();
        return;
      }
      const bills = unprinted.map((f) => f.billNo).filter(Boolean).sort(compareBills);
      const reprintNorms = {};
      bills.forEach((b) => {
        const nb = normBill(b);
        if (nb) reprintNorms[nb] = true;
      });
      await send({
        type: 'BILL_START_SESSION',
        runMode: 'from_list',
        phase: isOnDetailDisplayRoute() ? 'AT_DISPLAY' : 'SELECT_AND_DISPLAY',
        queueBills: bills,
        reprintNorms,
        autoPopOut: Boolean(state.settings && state.settings.keepInOwnWindow === true),
        statusMsg: 'Retrying ' + bills.length + ' failed bill(s) in exact sequence...',
      });
      ensureLoopTimer();
    }
    runRetryFailedBillsRef = runRetryFailedBills;
    const retryFailedBtn = makeBtn('Retry Unprinted', '#991b1b', '#fff', runRetryFailedBills);
    retryFailedBtn.style.padding = '2px 6px';
    retryFailedBtn.style.fontSize = '9px';
    const clearFailedBtn = makeBtn('Clear', '#fee2e2', '#991b1b', () => {
      void send({ type: 'BILL_CLEAR_FAILED' });
    });
    clearFailedBtn.style.padding = '2px 5px';
    clearFailedBtn.style.fontSize = '9px';
    failedBtnGrp.appendChild(retryFailedBtn);
    failedBtnGrp.appendChild(clearFailedBtn);
    failedHdr.appendChild(failedTitle);
    failedHdr.appendChild(failedBtnGrp);
    const failedList = el('div', 'max-height:76px;overflow-y:auto;display:flex;flex-direction:column;gap:2px;', '');
    failedWrap.appendChild(failedHdr);
    failedWrap.appendChild(failedList);
    body.appendChild(failedWrap);

    // Scanned Bills Preview List
    const listBox = el('div', 'max-height:110px;overflow-y:auto;border:1px solid #cbd5e1;border-radius:6px;background:#f8fafc;padding:4px;display:flex;flex-direction:column;gap:2px;');
    body.appendChild(listBox);

    const calToggleBtn = makeBtn('⚙ Hide Pick Tools ▲', '#f1f5f9', '#334155', () => {
      const curSt = (state.settings && state.settings.hudStyle) || {};
      const nextShow = curSt.showCal === false;
      send({ type: 'BILL_UPDATE_SETTINGS', settings: { hudStyle: Object.assign({}, curSt, { showCal: nextShow }) } });
    });
    calToggleBtn.style.padding = '3px 6px';
    calToggleBtn.style.fontSize = '9px';
    body.appendChild(calToggleBtn);

    // Calibration Bar + Backup Export/Import
    const calBar = el('div', 'display:flex;flex-wrap:wrap;gap:3px;border-top:1px solid #e2e8f0;padding-top:4px;');
    calBar.appendChild(makeBtn('Pick Go', '#fff', '#334155', () => { pickMode = 'goBtn'; localStatus = 'CLICK "Go" button on SAP'; syncHud(); }));
    calBar.appendChild(makeBtn('Pick Display', '#fff', '#334155', () => { pickMode = 'displayBtn'; localStatus = 'CLICK "Display" button on SAP'; syncHud(); }));
    calBar.appendChild(makeBtn('Pick Preview', '#fff', '#334155', () => { pickMode = 'previewBtn'; localStatus = 'CLICK "Preview" button on SAP'; syncHud(); }));
    const importBillInp = document.createElement('input');
    importBillInp.type = 'file';
    importBillInp.accept = '.json,application/json';
    importBillInp.style.display = 'none';
    importBillInp.addEventListener('change', () => {
      const f = importBillInp.files && importBillInp.files[0];
      importBillInp.value = '';
      if (!f) return;
      const rd = new FileReader();
      rd.onload = () => {
        try {
          const parsed = JSON.parse(String(rd.result || '{}'));
          if (!parsed || parsed.app !== 'GD-BILL-BOT') {
            localStatus = 'Invalid Bill Bot backup file.';
            syncHud();
            return;
          }
          send({ type: 'BILL_IMPORT_BACKUP', backup: parsed }).then(() => {
            localStatus = 'Bill Bot Calibration & Settings restored!';
            syncHud();
          });
        } catch (err) {
          localStatus = 'Backup JSON read error.';
          syncHud();
        }
      };
      rd.readAsText(f);
    });
    calBar.appendChild(importBillInp);
    calBar.appendChild(makeBtn('Export Pick', '#f1f5f9', '#0f172a', () => {
      const payload = {
        app: 'GD-BILL-BOT',
        version: '3.3.0',
        exportedAt: new Date().toISOString(),
        calibration: state.calibration || {},
        settings: state.settings || {},
      };
      const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
      const u = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = u;
      a.download = 'BillPrint_Bot_Backup_' + new Date().toISOString().slice(0, 10) + '.json';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(u), 1500);
      localStatus = 'Exported Bill Bot Calibration & Settings!';
      syncHud();
    }));
    calBar.appendChild(makeBtn('Import Pick', '#f1f5f9', '#0f172a', () => importBillInp.click()));
    body.appendChild(calBar);

    const statusBar = el('div', 'font-size:10px;font-weight:600;color:#0f172a;background:#fef3c7;border:1px solid #fcd34d;border-radius:5px;padding:4px 6px;', localStatus);
    body.appendChild(statusBar);

    const hotkeyFooter = el('div', 'font-size:9px;font-weight:600;color:#64748b;text-align:center;', 'Hotkeys: Alt+P Print/Stop · Alt+N Next · Alt+M Mini · Esc Stop');
    body.appendChild(hotkeyFooter);

    hudEl.appendChild(body);
    document.body.appendChild(hudEl);
    ui = { hdr, designBtn, collapseBtn, widthBtns, miniBar, miniText, miniPlayBtn, designBox, themeBtns, densityBtns, opacityBtns, dockBtns, body, memCard, memLbl, optCard, presetBtns, BILL_PRESETS, rangeToggleBtn, fromInp, toInp, startBtn, goAutoPrintRow, goAutoPrintChk, goAutoPrintTxt, nextBtn, printNowBtn, modeBtns, engBtns, loopBtns, copiesBtn, alertBtn, autoGoBtn, ownWinBtn, popOutBtn, seqLockBtn, cbGuardBtn, vehGuardBtn, failedWrap, failedTitle, failedList, listBox, calToggleBtn, calBar, statusBar, hotkeyFooter, lastSig: '', lastFailSig: '' };
    applyBillHudDesign();
  }

  function syncHud() {
    if (!IS_TOP) return;
    if (!state.hudOpen) {
      if (hudEl) hudEl.style.display = 'none';
      return;
    }
    mountHud();
    hudEl.style.display = 'block';
    applyBillHudDesign();

    const sess = state.session || {};
    const histCount = Array.isArray(state.printedHistory) ? state.printedHistory.length : 0;
    const wantCopies = (state.settings && Number(state.settings.copies) === 2) ? 2 : 1;
    if (ui.miniText && ui.miniPlayBtn) {
      const curB = (sess.queueBills && sess.queueBills[sess.cursor]) || state.lastPrintedBillNo || 'Ready';
      ui.miniText.textContent = sess.running
        ? ('Bill ' + curB + ' (' + Math.min((sess.cursor || 0) + 1, sess.queueBills.length) + '/' + sess.queueBills.length + ')')
        : ('Last: ' + (state.lastPrintedBillNo || 'None') + ' · Total ' + histCount);
      ui.miniPlayBtn.textContent = sess.running ? '■ Stop' : '▶ Print';
      ui.miniPlayBtn.style.background = sess.running ? '#dc2626' : '#0f766e';
    }
    ui.memLbl.textContent =
      'Last Printed: ' + (state.lastPrintedBillNo || 'None') +
      ' · Total: ' + histCount +
      (sess.running && sess.queueBills && sess.queueBills.length ? (' · Active ' + Math.min((sess.cursor || 0) + 1, sess.queueBills.length) + '/' + sess.queueBills.length + (wantCopies > 1 ? ' (C' + (sess.currentCopy || 1) + '/2)' : '')) : '');

    if (ui.rangeToggleBtn) {
      const rOn = Boolean(state.settings && state.settings.rangeEnabled);
      ui.rangeToggleBtn.textContent = rOn ? 'Range: ON' : 'Range: OFF';
      ui.rangeToggleBtn.style.background = rOn ? '#b45309' : '#e2e8f0';
      ui.rangeToggleBtn.style.color = rOn ? '#fff' : '#334155';
      if (document.activeElement !== ui.fromInp && state.settings && typeof state.settings.rangeFrom === 'string') {
        ui.fromInp.value = state.settings.rangeFrom;
      }
      if (document.activeElement !== ui.toInp && state.settings && typeof state.settings.rangeTo === 'string') {
        ui.toInp.value = state.settings.rangeTo;
      }
    }

    const goAutoStartOn = Boolean(state.settings && state.settings.autoStartPrintAfterGo === true);
    ui.startBtn.textContent = sess.running
      ? '■ STOP Print Loop (Esc)'
      : (goAutoStartOn ? '▶ Go → Select All New → Print Loop' : '▶ Go → Scan & Select All New (Stop)');
    ui.startBtn.style.background = sess.running ? '#dc2626' : (goAutoStartOn ? '#0f766e' : '#0369a1');
    if (ui.goAutoPrintChk && ui.goAutoPrintRow && ui.goAutoPrintTxt) {
      ui.goAutoPrintChk.checked = goAutoStartOn;
      ui.goAutoPrintRow.style.background = goAutoStartOn ? '#ecfdf5' : '#fff7ed';
      ui.goAutoPrintRow.style.borderColor = goAutoStartOn ? '#6ee7b7' : '#fdba74';
      ui.goAutoPrintTxt.style.color = goAutoStartOn ? '#065f46' : '#9a3412';
      ui.goAutoPrintTxt.textContent = goAutoStartOn
        ? 'Go par Auto-Print Start (ON — uncheck = Sirf Select & Stop)'
        : 'Go par Auto-Print OFF (Default — Sirf Select & Stop karega)';
    }

    const activeSec = Number((state.settings && state.settings.autoReturnSec) || 0);
    Object.keys(ui.modeBtns).forEach((k) => {
      const b = ui.modeBtns[k];
      const on = Number(k) === activeSec;
      b.style.background = on ? '#0f172a' : '#fff';
      b.style.color = on ? '#fff' : '#334155';
    });

    const activeEng = (state.settings && state.settings.printEngine) || 'iframe';
    const activeLoop = (state.settings && state.settings.loopMode) || 'single';
    if (ui.presetBtns && Array.isArray(ui.BILL_PRESETS)) {
      ui.BILL_PRESETS.forEach((p) => {
        const b = ui.presetBtns[p.id];
        if (!b) return;
        const on = activeSec === p.sec && activeEng === p.eng && activeLoop === p.loop && wantCopies === p.copies;
        b.style.background = on ? '#0f766e' : '#fff';
        b.style.color = on ? '#fff' : '#0f172a';
        b.style.borderColor = on ? '#0f766e' : 'rgba(15,23,42,0.18)';
      });
    }
    Object.keys(ui.engBtns).forEach((k) => {
      const b = ui.engBtns[k];
      const on = k === activeEng;
      b.style.background = on ? '#0f766e' : '#fff';
      b.style.color = on ? '#fff' : '#334155';
    });

    Object.keys(ui.loopBtns).forEach((k) => {
      const b = ui.loopBtns[k];
      const on = k === activeLoop;
      b.style.background = on ? '#1d4ed8' : '#fff';
      b.style.color = on ? '#fff' : '#334155';
    });

    if (ui.copiesBtn) {
      ui.copiesBtn.textContent = wantCopies === 2 ? '2× Copies' : '1× Copy';
      ui.copiesBtn.style.background = wantCopies === 2 ? '#7c3aed' : '#fff';
      ui.copiesBtn.style.color = wantCopies === 2 ? '#fff' : '#334155';
    }

    if (ui.alertBtn) {
      const alertsOn = !state.settings || state.settings.soundAlerts !== false;
      ui.alertBtn.textContent = alertsOn ? '🔔 Alerts: ON' : '🔕 Alerts: OFF';
      ui.alertBtn.style.background = alertsOn ? '#0f766e' : '#475569';
      ui.alertBtn.style.color = '#fff';
    }

    if (ui.autoGoBtn) {
      const agOn = Boolean(state.settings && state.settings.autoPrintOnGo === true);
      ui.autoGoBtn.textContent = agOn ? (goAutoStartOn ? '⚡ Auto-Go: PRINT' : '⚡ Auto-Go: SCAN') : '⚡ Auto-Go: OFF';
      ui.autoGoBtn.style.background = agOn ? (goAutoStartOn ? '#0f766e' : '#0369a1') : '#e2e8f0';
      ui.autoGoBtn.style.color = agOn ? '#fff' : '#475569';
    }

    if (ui.ownWinBtn) {
      const owOn = Boolean(state.settings && state.settings.keepInOwnWindow === true);
      ui.ownWinBtn.textContent = owOn ? '🪟 Own Win: ON' : '🪟 Tab: Same';
      ui.ownWinBtn.style.background = owOn ? '#1d4ed8' : '#0f766e';
      ui.ownWinBtn.style.color = '#fff';
    }

    if (ui.seqLockBtn) {
      const seqOn = !state.settings || state.settings.pauseOnPrintError !== false;
      ui.seqLockBtn.textContent = seqOn ? '🛡 Seq Lock: ON' : '🛡 Seq Lock: OFF';
      ui.seqLockBtn.style.background = seqOn ? '#0f766e' : '#e2e8f0';
      ui.seqLockBtn.style.color = seqOn ? '#fff' : '#475569';
    }

    if (ui.cbGuardBtn) {
      const cbReq = !state.settings || state.settings.requireCreatedByFilter !== false;
      const lockedCb = normalizeUserTokenText((state.settings && state.settings.lockedCreatedBy) || '');
      ui.cbGuardBtn.textContent = !cbReq
        ? '🔓 CB Guard: OFF'
        : (lockedCb ? ('🔒 CB: ' + lockedCb.slice(0, 12)) : '🔒 CB Guard: ON');
      ui.cbGuardBtn.style.background = cbReq ? '#1d4ed8' : '#e2e8f0';
      ui.cbGuardBtn.style.color = cbReq ? '#fff' : '#475569';
    }

    if (ui.vehGuardBtn) {
      const vehReq = !state.settings || state.settings.requireVehicleNo !== false;
      ui.vehGuardBtn.textContent = vehReq ? '🚛 Veh Check: ON' : '🚛 Veh Check: OFF';
      ui.vehGuardBtn.style.background = vehReq ? '#0f766e' : '#e2e8f0';
      ui.vehGuardBtn.style.color = vehReq ? '#fff' : '#475569';
    }

    const failsRaw = Array.isArray(state.failedBills)
      ? state.failedBills
      : (Array.isArray(sess.failedBills) ? sess.failedBills : []);
    const fails = failsRaw.filter((f) => f && f.billNo && !isInExactPrintedHistory(f.billNo));
    if (ui.failedWrap) {
      const failSig = fails.map((f) => f.billNo + ':' + (f.reason || '')).join('|') + '|' + ((state.interrupted && state.interrupted.billNo) || '');
      if (fails.length > 0) {
        ui.failedWrap.style.display = 'flex';
        ui.failedTitle.textContent = (state.interrupted ? '⚠ Powercut / Pending (' : 'Pending / Failed (') + fails.length + ')';
        if (ui.lastFailSig !== failSig) {
          ui.lastFailSig = failSig;
          while (ui.failedList.firstChild) ui.failedList.removeChild(ui.failedList.firstChild);
          fails.forEach((f) => {
            const fRow = el('div', 'display:flex;align-items:center;gap:4px;background:#fff;border:1px solid #fecaca;border-radius:4px;padding:2px 4px;');
            const fTxt = el('span', 'flex:1;font-family:Consolas,monospace;font-size:9px;color:#7f1d1d;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;', (f.billNo || '-') + ' · ' + (f.reason || 'Error'));
            fTxt.title = (f.billNo || '-') + ': ' + (f.reason || 'Error');
            const markBtn = makeBtn('✓ Printed', '#065f46', '#fff', () => {
              void send({ type: 'BILL_MARK_FAILED_PRINTED', billNo: f.billNo });
            });
            markBtn.style.padding = '1px 4px';
            markBtn.style.fontSize = '8.5px';
            markBtn.title = 'Agar paper nikal aaya tha to Printed mark karein (dubara print nahi hoga)';
            fRow.appendChild(fTxt);
            fRow.appendChild(markBtn);
            ui.failedList.appendChild(fRow);
          });
        }
      } else {
        ui.failedWrap.style.display = 'none';
        ui.lastFailSig = '';
        while (ui.failedList.firstChild) ui.failedList.removeChild(ui.failedList.firstChild);
      }
    }

    const sig = scannedRows.map((r) => r.norm + ':' + (r.isNew ? 'N' : 'P') + ':' + (r.alreadyPrinted ? 'A' : 'F') + ':' + Boolean(selectedMap[r.norm]) + ':' + Boolean(reprintApprovedMap[r.norm])).join('|');
    if (ui.lastSig !== sig) {
      ui.lastSig = sig;
      while (ui.listBox.firstChild) ui.listBox.removeChild(ui.listBox.firstChild);
      if (scannedRows.length === 0) {
        ui.listBox.appendChild(el('div', 'font-size:10px;color:#64748b;text-align:center;padding:4px;', 'Manage Billing screen par "Scan Bills" ya "Go → Loop" dabayein.'));
      } else {
        scannedRows.forEach((r) => {
          const isChecked = typeof selectedMap[r.norm] === 'boolean' ? selectedMap[r.norm] : (r.isNew && !r.alreadyPrinted);
          const row = el('div', 'display:flex;align-items:center;gap:4px;padding:2px 4px;border-radius:4px;background:#fff;color:#0f172a;border:1px solid ' + (r.alreadyPrinted && isChecked ? '#f59e0b' : '#e2e8f0') + ';');
          const cb = document.createElement('input');
          cb.type = 'checkbox';
          cb.checked = isChecked;
          cb.addEventListener('change', () => {
            const nxt = Boolean(cb.checked);
            selectedMap[r.norm] = nxt;
            if (r.alreadyPrinted) {
              reprintApprovedMap[r.norm] = nxt;
            }
            ui.lastSig = '';
            syncHud();
          });
          row.appendChild(cb);
          const vehMissing = Boolean(r.hasVehicleCol && isMissingVehicleToken(r.vehicleNo));
          const billSpan = el('span', 'flex:1;font-family:Consolas,monospace;font-size:10px;font-weight:700;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;', r.billNo + (r.obdNo ? (' · ' + r.obdNo) : '') + (r.vehicleNo ? (' · ' + r.vehicleNo) : ''));
          billSpan.title = r.billNo + (r.obdNo ? (' | OBD: ' + r.obdNo) : '') + (r.vehicleNo ? (' | Veh: ' + r.vehicleNo) : (r.hasVehicleCol ? ' | Veh: MISSING!' : '')) + (r.partyName ? (' | ' + r.partyName) : '');
          row.appendChild(billSpan);
          if (vehMissing) {
            row.appendChild(el('span', 'font-size:8.5px;font-weight:800;padding:1px 4px;border-radius:4px;background:#fee2e2;color:#991b1b;', 'NO VEH'));
          }
          const badgeTxt = r.alreadyPrinted ? (isChecked ? 'REPRINT!' : 'PRINTED') : (r.isNew ? 'NEW' : 'PRINTED');
          const badgeCss = r.alreadyPrinted
            ? (isChecked ? 'background:#fef3c7;color:#92400e;' : 'background:#e2e8f0;color:#475569;')
            : 'background:#d1fae5;color:#065f46;';
          row.appendChild(el('span', 'font-size:9px;font-weight:800;padding:1px 4px;border-radius:4px;' + badgeCss, badgeTxt));
          ui.listBox.appendChild(row);
        });
      }
    }

    ui.statusBar.textContent = (sess.running && sess.statusMsg) ? sess.statusMsg : (sess.statusMsg || localStatus);
  }

  function enableDrag(handle, box) {
    let drag = false, sx = 0, sy = 0, bx = 0, by = 0, moved = false;
    handle.addEventListener('mousedown', (e) => {
      if (e.target.tagName === 'BUTTON') return;
      drag = true;
      moved = false;
      const r = box.getBoundingClientRect();
      sx = e.clientX; sy = e.clientY; bx = r.left; by = r.top;
      box.style.right = 'auto';
      box.style.left = bx + 'px';
      box.style.top = by + 'px';
      e.preventDefault();
    });
    window.addEventListener('mousemove', (e) => {
      if (!drag) return;
      moved = true;
      box.style.left = Math.max(4, Math.min(window.innerWidth - 80, bx + (e.clientX - sx))) + 'px';
      box.style.top = Math.max(4, Math.min(window.innerHeight - 40, by + (e.clientY - sy))) + 'px';
    });
    window.addEventListener('mouseup', () => {
      if (!drag) return;
      drag = false;
      if (moved) {
        const curSt = (state.settings && state.settings.hudStyle) || {};
        const posLeft = Math.round(parseFloat(box.style.left) || 0);
        const posTop = Math.round(parseFloat(box.style.top) || 0);
        send({ type: 'BILL_UPDATE_SETTINGS', settings: { hudStyle: Object.assign({}, curSt, { posLeft, posTop }) } });
      }
    });
  }

  function scheduleAutoPrintOnGoTrigger(triggerLabel) {
    if (!IS_TOP || !IS_SAP_PAGE) return;
    if (!isOnManageBillingListRoute()) return;
    if (pickMode || botClickingGo) return;
    if (!state.settings || state.settings.autoPrintOnGo !== true) return;
    if (state.session && state.session.running) return;
    if (autoGoTriggerTimer) clearTimeout(autoGoTriggerTimer);
    autoGoTriggerTimer = setTimeout(async () => {
      autoGoTriggerTimer = null;
      if (!isOnManageBillingListRoute()) return;
      if (state.session && state.session.running) return;
      if (!backupRestoreAttempted) {
        await maybeRestoreBackupFromSapLocalStorage();
      }
      const cbOk = await verifyCreatedByGuardOrStop(false);
      if (!cbOk) return;
      selectedMap = {};
      backAttempted = false;
      backAttemptCount = 0;
      historyBackTried = false;
      leftDisplayTs = 0;
      backStartHash = '';
      const goAutoStart = Boolean(state.settings && state.settings.autoStartPrintAfterGo === true);
      await send({
        type: 'BILL_START_SESSION',
        runMode: 'auto_go',
        phase: 'WAIT_LIST',
        queueBills: [],
        listRouteHash: captureManageListHash(),
        goWaitMinTs: Date.now() + 1200,
        autoPopOut: Boolean(state.settings && state.settings.keepInOwnWindow === true),
        statusMsg: goAutoStart
          ? ('⚡ Auto-Go (' + triggerLabel + '): Sabhi naye bills scan & print ho rahe hain...')
          : ('⚡ Auto-Go (' + triggerLabel + '): Sabhi naye bills select ho rahe hain (Auto-Print OFF)...'),
      });
      ensureLoopTimer();
    }, 350);
  }

  document.addEventListener('click', (e) => {
    if (pickMode) {
      if (hudEl && hudEl.contains(e.target)) return;
      e.preventDefault();
      e.stopPropagation();
      const key = pickMode;
      pickMode = null;
      const sel = buildSel(closestBtn(e.target));
      if (sel) {
        const f = {};
        f[key] = sel;
        flashEl(e.target, '#1d4ed8');
        send({ type: 'BILL_SAVE_CAL', host: HOST_KEY, fields: f }).then(() => {
          localStatus = 'Saved ' + key + '!';
          syncHud();
        });
      }
      return;
    }
    if (!IS_TOP || !IS_SAP_PAGE || botClickingGo) return;
    if (hudEl && hudEl.contains(e.target)) return;
    const btn = closestBtn(e.target);
    if (!btn || !isVisible(btn)) return;
    const lbl = getElLabel(btn);
    const idStr = String(btn.id || '');
    const isGoClick = /^go$/i.test(lbl) || /-btnBasicSearch$|btnGo$|FilterBar.*go/i.test(idStr);
    if (isGoClick && isOnManageBillingListRoute()) {
      scheduleAutoPrintOnGoTrigger('Go');
    }
  }, true);

  let runRetryFailedBillsRef = null;

  function publishBillLiveStatusToAppPage() {
    if (!IS_TOP || IS_SAP_PAGE) return;
    try {
      const sess = state.session || {};
      const q = Array.isArray(sess.queueBills) ? sess.queueBills : [];
      const curIdx = Number(sess.cursor || 0);
      const activeBillNo = (sess.running && q[curIdx]) ? String(q[curIdx]) : '';
      const nextBillNo = (!sess.running && q[curIdx])
        ? String(q[curIdx])
        : (sess.running && q[curIdx + 1] ? String(q[curIdx + 1]) : '');
      const hist = Array.isArray(state.printedHistory) ? state.printedHistory : [];
      const failsRaw = Array.isArray(state.failedBills)
        ? state.failedBills
        : (Array.isArray(sess.failedBills) ? sess.failedBills : []);
      const fails = failsRaw.filter((f) => f && f.billNo);
      const st = state.settings || {};
      const payload = {
        app: 'BILL_PRINT',
        version: '3.4.0',
        running: Boolean(sess.running),
        phase: String(sess.phase || 'IDLE'),
        cursor: curIdx,
        totalBills: q.length,
        activeBillNo,
        nextBillNo,
        lastPrintedBillNo: String(state.lastPrintedBillNo || ''),
        totalPrintedHistory: hist.length,
        failedCount: fails.length,
        failedBills: fails.slice(0, 12).map((f) => ({
          billNo: String(f.billNo || ''),
          reason: String(f.reason || ''),
        })),
        recentPrinted: hist.slice(-6).reverse().map((h) => ({
          billNo: String((h && h.billNo) || ''),
          obdNo: String((h && h.obdNo) || ''),
          partyName: String((h && h.partyName) || ''),
          at: String((h && h.at) || ''),
        })),
        autoReturnSec: Number(st.autoReturnSec || 0),
        copies: Number(st.copies || 1) === 2 ? 2 : 1,
        printEngine: String(st.printEngine || 'iframe'),
        loopMode: String(st.loopMode || 'single'),
        pauseOnPrintError: st.pauseOnPrintError !== false,
        requireCreatedByFilter: st.requireCreatedByFilter !== false,
        requireVehicleNo: st.requireVehicleNo !== false,
        lockedCreatedBy: String(st.lockedCreatedBy || ''),
        autoPrintOnGo: Boolean(st.autoPrintOnGo === true),
        autoStartPrintAfterGo: Boolean(st.autoStartPrintAfterGo === true),
        keepInOwnWindow: Boolean(st.keepInOwnWindow === true),
        sapTabOpen: typeof state.sapTabOpen === 'boolean' ? state.sapTabOpen : undefined,
        statusMsg: String(sess.statusMsg || ''),
        updatedAt: Date.now(),
      };
      localStorage.setItem('gd_bill_bot_live_status_v1', JSON.stringify(payload));
      window.postMessage({ source: 'GD_BILL_BOT_LIVE_STATUS', status: payload }, '*');
    } catch (e) {}
  }

  function handleBillHotkeyAction(cmd) {
    if (!IS_TOP) return;
    const active = Boolean(state.hudOpen || (state.session && state.session.running));
    if (!active) return;
    if (cmd === 'RUN_PAUSE') {
      if (state.session && state.session.running) {
        send({ type: 'BILL_STOP_SESSION', reason: 'Stopped by Alt+P.' });
      } else {
        void startPrintLoop(true);
      }
    } else if (cmd === 'NEXT_SKIP') {
      send({ type: 'BILL_MARK_DONE_NEXT', reason: 'Next by Alt+N' });
    } else if (cmd === 'MINI_TOGGLE') {
      const curSt = (state.settings && state.settings.hudStyle) || {};
      send({ type: 'BILL_UPDATE_SETTINGS', settings: { hudStyle: Object.assign({}, curSt, { collapsed: !curSt.collapsed }) } });
    }
  }

  document.addEventListener('keydown', (e) => {
    if (e.altKey && !e.shiftKey && !e.ctrlKey && !e.metaKey) {
      const k = String(e.key || '').toLowerCase();
      const c = String(e.code || '');
      let hk = '';
      if (k === 'p' || c === 'KeyP') hk = 'RUN_PAUSE';
      else if (k === 'n' || c === 'KeyN') hk = 'NEXT_SKIP';
      else if (k === 'm' || c === 'KeyM') hk = 'MINI_TOGGLE';
      if (hk) {
        if (IS_TOP) {
          if (state.hudOpen || (state.session && state.session.running)) {
            e.preventDefault();
            handleBillHotkeyAction(hk);
          }
        } else {
          window.top.postMessage({ source: 'GD_BILL_BOT', action: 'HOTKEY_ACTION', cmd: hk }, '*');
        }
      }
    } else if (e.key === 'Enter' && IS_TOP && IS_SAP_PAGE && !e.altKey && !e.ctrlKey && !e.metaKey) {
      if (hudEl && hudEl.contains(e.target)) return;
      if (isOnManageBillingListRoute() && isInsideFilterBar(e.target)) {
        scheduleAutoPrintOnGoTrigger('Enter');
      }
    } else if (e.key === 'Escape') {
      if (pickMode) {
        pickMode = null;
        localStatus = 'Calibration cancelled.';
        syncHud();
      } else if (IS_TOP && state.session && state.session.running) {
        send({ type: 'BILL_STOP_SESSION', reason: 'Stopped by Esc.' });
      } else if (!IS_TOP) {
        window.top.postMessage({ source: 'GD_BILL_BOT', action: 'ESC_STOP' }, '*');
      }
    }
  }, true);

  window.addEventListener('message', async (ev) => {
    const d = ev.data;
    if (!d || (!IS_TOP && !CAN_BRIDGE_APP)) return;
    if (d.source === 'GD_APP_CMD' && ev.source === window && CAN_BRIDGE_APP) {
      if (d.action === 'REQUEST_BILL_LIVE_STATUS') {
        await refresh();
      } else if (d.action === 'REMOTE_STOP_BILL_BOT') {
        await send({ type: 'BILL_STOP_SESSION', reason: 'Stopped from GaadiDispatch bar.' });
      } else if (d.action === 'REMOTE_BILL_SETTINGS' && d.settings && typeof d.settings === 'object') {
        await send({ type: 'BILL_UPDATE_SETTINGS', settings: d.settings });
      } else if (d.action === 'REMOTE_BILL_ACTION') {
        const cmd = String(d.cmd || '');
        if (cmd === 'mark_next') {
          await send({ type: 'BILL_MARK_DONE_NEXT', reason: 'Next from In-App HUD' });
        } else if (cmd === 'clear_failed') {
          await send({ type: 'BILL_CLEAR_FAILED' });
        } else if (cmd === 'mark_failed_printed' && d.billNo) {
          await send({ type: 'BILL_MARK_FAILED_PRINTED', billNo: String(d.billNo) });
        } else if (cmd === 'reset_cb_lock') {
          await send({ type: 'BILL_UPDATE_SETTINGS', settings: { lockedCreatedBy: '' } });
        } else if (cmd === 'sync_app') {
          await send({ type: 'BILL_PUSH_NOW' });
        } else if (cmd) {
          await send({ type: 'BILL_REMOTE_ACTION', cmd, extra: d.extra || {} });
        }
      }
      return;
    }
    if (d.source !== 'GD_BILL_BOT') return;
    if (d.action === 'HOTKEY_ACTION') {
      handleBillHotkeyAction(d.cmd);
    } else if (d.action === 'ESC_STOP') {
      if (state.session && state.session.running) {
        send({ type: 'BILL_STOP_SESSION', reason: 'Stopped by Esc.' });
      }
    }
  });

  const KEY_SAP_BACKUP = 'gd_bill_bot_backup_v1';
  let backupRestoreAttempted = false;

  function saveBackupToSapLocalStorage() {
    if (!IS_TOP || !IS_SAP_PAGE) return;
    try {
      const last = String(state.lastPrintedBillNo || '').trim().toUpperCase();
      const hist = Array.isArray(state.printedHistory) ? state.printedHistory.slice(-1000) : [];
      const lockedCb = String((state.settings && state.settings.lockedCreatedBy) || '').trim();
      const autoStartPrintAfterGo = Boolean(state.settings && state.settings.autoStartPrintAfterGo === true);
      const prevRaw = localStorage.getItem(KEY_SAP_BACKUP);
      const prevBkp = prevRaw ? JSON.parse(prevRaw) : {};
      if (!last && hist.length === 0 && !lockedCb && !prevBkp.manualResetAt) return;
      localStorage.setItem(KEY_SAP_BACKUP, JSON.stringify({
        lastPrintedBillNo: last,
        printedHistory: hist,
        lockedCreatedBy: lockedCb,
        autoStartPrintAfterGo,
        autoStartPrintAfterGoV31: true,
        manualCutoffAt: prevBkp.manualCutoffAt || 0,
        manualResetAt: prevBkp.manualResetAt || 0,
        savedAt: Date.now(),
      }));
    } catch (e) {}
  }

  async function maybeRestoreBackupFromSapLocalStorage() {
    if (!IS_TOP || !IS_SAP_PAGE || backupRestoreAttempted) return false;
    backupRestoreAttempted = true;
    try {
      const raw = localStorage.getItem(KEY_SAP_BACKUP);
      if (!raw) return false;
      const bkp = JSON.parse(raw);
      if (!bkp || typeof bkp !== 'object') return false;
      const curLast = String(state.lastPrintedBillNo || '').trim().toUpperCase();
      const curHist = Array.isArray(state.printedHistory) ? state.printedHistory : [];
      const curCb = String((state.settings && state.settings.lockedCreatedBy) || '').trim();
      const bkpLast = String(bkp.lastPrintedBillNo || '').trim().toUpperCase();
      const bkpHist = Array.isArray(bkp.printedHistory) ? bkp.printedHistory : [];
      const needsLast = Boolean(bkpLast) && (!curLast || (!bkp.manualCutoffAt && compareBills(bkpLast, curLast) > 0));
      const needsHist = !bkp.manualResetAt && bkpHist.length > curHist.length;
      const needsCb = !curCb && Boolean(bkp.lockedCreatedBy);
      if (!needsLast && !needsHist && !needsCb) return false;
      const resp = await send({ type: 'BILL_RESTORE_BACKUP', backup: bkp });
      if (resp && resp.restored) {
        const nextSt = await send({ type: 'BILL_GET_STATE' });
        if (nextSt) state = nextSt;
        localStatus = '♻ Backup restored (Last: ' + (state.lastPrintedBillNo || '-') + ' · ' + (Array.isArray(state.printedHistory) ? state.printedHistory.length : 0) + ' printed)';
        return true;
      }
    } catch (e) {}
    return false;
  }

  async function refresh() {
    const st = await send({ type: 'BILL_GET_STATE' });
    if (st) state = st;
    if (IS_TOP && IS_SAP_PAGE) {
      if (!backupRestoreAttempted) {
        await maybeRestoreBackupFromSapLocalStorage();
      } else {
        saveBackupToSapLocalStorage();
      }
    }
    if (IS_TOP) {
      syncHud();
    }
    if (CAN_BRIDGE_APP) {
      publishBillLiveStatusToAppPage();
      if (Array.isArray(state.printedHistory) && state.printedHistory.length > 0) {
        const sig = state.printedHistory.length + ':' + (state.lastPrintedBillNo || '');
        if (sig !== lastAppPushSig) {
          lastAppPushSig = sig;
          pushPrintedBillsToAppPage(state.printedHistory, false);
        }
      }
    }
    if (IS_TOP) {
      if (isBillingPdfPage()) {
        if (!pdfReported && state.session && state.session.running) {
          pdfReported = true;
          void send({ type: 'BILL_PDF_TAB_READY', url: window.location.href });
        }
      } else if (state.session && state.session.running) {
        ensureLoopTimer();
      }
      if (IS_SAP_PAGE && !isBillingPdfPage()) {
        scheduleCreatedByAutoRestoreOnLoad();
      }
    }
  }

  chrome.runtime.onMessage.addListener((msg) => {
    if (!msg) return false;
    if (msg.type === 'BILL_STATE_UPDATED') {
      void refresh();
    } else if (msg.type === 'BILL_HUD_VISIBILITY') {
      if (msg.closeAll || !msg.open) {
        state.hudOpen = false;
      } else {
        state.hudOpen = true;
      }
      if (IS_TOP) syncHud();
    } else if (msg.type === 'BILL_IFRAME_PRINT' && IS_TOP && msg.pdfUrl) {
      void printPdfViaSameOriginIframe(msg.pdfUrl, msg.billNo || '');
    } else if (msg.type === 'BILL_PLAY_ALERT' && IS_TOP) {
      playBillAlertSound(msg.kind || 'done');
    } else if (msg.type === 'BILL_PUSH_TO_APP' && CAN_BRIDGE_APP) {
      pushPrintedBillsToAppPage(msg.entries || [], Boolean(msg.force));
    } else if (msg.type === 'BILL_EXEC_REMOTE_ACTION' && IS_TOP && IS_SAP_PAGE) {
      const cmd = String(msg.cmd || '');
      if (cmd === 'go_scan') {
        void startPrintLoop(true);
      } else if (cmd === 'auto_print') {
        void startPrintLoop(false);
      } else if (cmd === 'retry_failed') {
        if (typeof runRetryFailedBillsRef === 'function') {
          void runRetryFailedBillsRef();
        } else {
          const failsRaw = Array.isArray(state.failedBills)
            ? state.failedBills
            : ((state.session && Array.isArray(state.session.failedBills)) ? state.session.failedBills : []);
          const bills = failsRaw.filter((f) => f && f.billNo && !isInExactPrintedHistory(f.billNo)).map((f) => f.billNo).sort(compareBills);
          if (bills.length > 0) {
            const reprintNorms = {};
            bills.forEach((b) => { const nb = normBill(b); if (nb) reprintNorms[nb] = true; });
            void send({
              type: 'BILL_START_SESSION',
              runMode: 'from_list',
              phase: isOnDetailDisplayRoute() ? 'AT_DISPLAY' : 'SELECT_AND_DISPLAY',
              queueBills: bills,
              reprintNorms,
              autoPopOut: Boolean(state.settings && state.settings.keepInOwnWindow === true),
              statusMsg: 'Retrying ' + bills.length + ' failed bill(s)...',
            }).then(() => ensureLoopTimer());
          }
        }
      }
    }
    return false;
  });

  if (IS_TOP && IS_SAP_PAGE) {
    window.addEventListener('message', (ev) => {
      try {
        if (!ev || ev.origin !== window.location.origin || !ev.data) return;
        if (ev.data.source === 'gd-bill-bot-main' && ev.data.type === 'CAPTURED_PDF_URL' && ev.data.pdfUrl) {
          void send({ type: 'BILL_CAPTURED_PDF_URL', pdfUrl: String(ev.data.pdfUrl) });
        }
      } catch (e) {}
    });
  }

  if (IS_TOP || CAN_BRIDGE_APP) void refresh();
})();
`;

export const CHROME_AUTO_PRINT_BAT = `@echo off
title GaadiDispatch - Chrome ZERO-CLICK Auto-Print Launcher
echo ====================================================================
echo   GAADIDISPATCH - CHROME AUTO-PRINT MODE (--kiosk-printing)
echo ====================================================================
echo.
echo IMPORTANT: Apna printer (e.g. Canon iR2224 UFR II) Windows me
echo            DEFAULT PRINTER set rakhein!
echo.
echo Closing existing Chrome windows so --kiosk-printing activates...
taskkill /F /IM chrome.exe >nul 2>&1
timeout /t 2 /nobreak >nul

set "CHROME_EXE="
if exist "%ProgramFiles%\\Google\\Chrome\\Application\\chrome.exe" set "CHROME_EXE=%ProgramFiles%\\Google\\Chrome\\Application\\chrome.exe"
if not defined CHROME_EXE if exist "%ProgramFiles(x86)%\\Google\\Chrome\\Application\\chrome.exe" set "CHROME_EXE=%ProgramFiles(x86)%\\Google\\Chrome\\Application\\chrome.exe"
if not defined CHROME_EXE if exist "%LocalAppData%\\Google\\Chrome\\Application\\chrome.exe" set "CHROME_EXE=%LocalAppData%\\Google\\Chrome\\Application\\chrome.exe"

if not defined CHROME_EXE (
  echo [ERROR] Chrome executable nahi mila! Kripya manually shortcut me --kiosk-printing lagayein.
  pause
  exit /b 1
)

start "" "%CHROME_EXE%" --kiosk-printing --restore-last-session
echo.
echo [OK] Chrome ZERO-CLICK AUTO-PRINT mode me khul gaya!
echo      Ab Bill Print Bot me "Auto 4s" ya "Auto 6s" chunein aur Start dabayein!
timeout /t 3 >nul
`;

export const EDGE_AUTO_PRINT_BAT = `@echo off
title GaadiDispatch - Edge ZERO-CLICK Auto-Print Launcher
echo ====================================================================
echo   GAADIDISPATCH - EDGE AUTO-PRINT MODE (--kiosk-printing)
echo ====================================================================
echo.
echo IMPORTANT: Apna printer Windows me DEFAULT PRINTER set rakhein!
echo.
echo Closing existing Edge windows so --kiosk-printing activates...
taskkill /F /IM msedge.exe >nul 2>&1
timeout /t 2 /nobreak >nul

set "EDGE_EXE="
if exist "%ProgramFiles(x86)%\\Microsoft\\Edge\\Application\\msedge.exe" set "EDGE_EXE=%ProgramFiles(x86)%\\Microsoft\\Edge\\Application\\msedge.exe"
if not defined EDGE_EXE if exist "%ProgramFiles%\\Microsoft\\Edge\\Application\\msedge.exe" set "EDGE_EXE=%ProgramFiles%\\Microsoft\\Edge\\Application\\msedge.exe"

if not defined EDGE_EXE (
  echo [ERROR] Edge executable nahi mila!
  pause
  exit /b 1
)

start "" "%EDGE_EXE%" --kiosk-printing --restore-last-session
echo.
echo [OK] Edge ZERO-CLICK AUTO-PRINT mode me khul gaya!
echo      Ab Bill Print Bot me "Auto 4s" ya "Auto 6s" chunein aur Start dabayein!
timeout /t 3 >nul
`;

export const PERMANENT_AUTO_PRINT_SHORTCUT_BAT = `@echo off
title GaadiDispatch - 1-TIME Permanent Auto-Print Desktop Shortcut Setup
echo ====================================================================
echo   1-TIME SETUP: DESKTOP SHORTCUT WITH --kiosk-printing
echo   (Ek baar chalayein — uske baad roz .bat nahi chalani padegi!)
echo ====================================================================
echo.

set "CHROME_EXE="
if exist "%ProgramFiles%\\Google\\Chrome\\Application\\chrome.exe" set "CHROME_EXE=%ProgramFiles%\\Google\\Chrome\\Application\\chrome.exe"
if not defined CHROME_EXE if exist "%ProgramFiles(x86)%\\Google\\Chrome\\Application\\chrome.exe" set "CHROME_EXE=%ProgramFiles(x86)%\\Google\\Chrome\\Application\\chrome.exe"
if not defined CHROME_EXE if exist "%LocalAppData%\\Google\\Chrome\\Application\\chrome.exe" set "CHROME_EXE=%LocalAppData%\\Google\\Chrome\\Application\\chrome.exe"

set "EDGE_EXE="
if exist "%ProgramFiles(x86)%\\Microsoft\\Edge\\Application\\msedge.exe" set "EDGE_EXE=%ProgramFiles(x86)%\\Microsoft\\Edge\\Application\\msedge.exe"
if not defined EDGE_EXE if exist "%ProgramFiles%\\Microsoft\\Edge\\Application\\msedge.exe" set "EDGE_EXE=%ProgramFiles%\\Microsoft\\Edge\\Application\\msedge.exe"

set "VBS_FILE=%TEMP%\\gd_make_kiosk_shortcuts_%RANDOM%.vbs"
> "%VBS_FILE%" echo Set ws = CreateObject("WScript.Shell")
>> "%VBS_FILE%" echo desk = ws.SpecialFolders("Desktop")
if defined CHROME_EXE (
  >> "%VBS_FILE%" echo Set sc = ws.CreateShortcut(desk ^& "\\Chrome (SAP Auto-Print).lnk")
  >> "%VBS_FILE%" echo sc.TargetPath = "%CHROME_EXE%"
  >> "%VBS_FILE%" echo sc.Arguments = "--kiosk-printing --restore-last-session"
  >> "%VBS_FILE%" echo sc.IconLocation = "%CHROME_EXE%, 0"
  >> "%VBS_FILE%" echo sc.Description = "Chrome with Zero-Click SAP Auto-Print"
  >> "%VBS_FILE%" echo sc.Save
  echo [OK] Desktop shortcut created: Chrome ^(SAP Auto-Print^).lnk
)
if defined EDGE_EXE (
  >> "%VBS_FILE%" echo Set se = ws.CreateShortcut(desk ^& "\\Edge (SAP Auto-Print).lnk")
  >> "%VBS_FILE%" echo se.TargetPath = "%EDGE_EXE%"
  >> "%VBS_FILE%" echo se.Arguments = "--kiosk-printing --restore-last-session"
  >> "%VBS_FILE%" echo se.IconLocation = "%EDGE_EXE%, 0"
  >> "%VBS_FILE%" echo se.Description = "Edge with Zero-Click SAP Auto-Print"
  >> "%VBS_FILE%" echo se.Save
  echo [OK] Desktop shortcut created: Edge ^(SAP Auto-Print^).lnk
)

cscript //nologo "%VBS_FILE%"
del "%VBS_FILE%" >nul 2>&1

echo.
echo DONE! Ab Desktop par "Chrome (SAP Auto-Print)" ya "Edge (SAP Auto-Print)" ban gaya hai.
echo Chahein to ise Taskbar par Pin kar lein. Roz .bat chalane ki zaroorat nahi!
echo NOTE: Agar Chrome/Edge pehle se bina flag ke khula hai to ek baar sab tabs band karke
echo       is naye Desktop shortcut se kholein.
echo.
pause
`;

const EXT_BILL_README_TXT = `GAADIDISPATCH — SAP FIORI MANAGE BILLING DOCUMENTS BULK PRINT BOT v3.4
=======================================================================

WHAT'S NEW IN v3.4:
- FIXED 60+ BILL BACK & DESELECT: 50-60+ bills print hone ke baad Display se seedha Manage Billing List (?sap-iapp-state filters safe rakhte hue) par wapas aata hai aur "More [20/N]" pagination / Header Select-All ke saath sabhi selected rows deselect karta hai.
- VEHICLE NO CHECK ("🚛 Veh Check: ON"): Agar SAP Manage Billing list table ya Billing Document Display page par Vehicle No khali / - / NA ho, to bot print block karke Failed list me Sequence Lock kar dega (column hidden hone par safe skip).
- BOTH "Auto-Go" & "Go par Auto-Print Start" DEFAULT OFF (+ Auto-Migration).
- STRICT PRINT VERIFICATION: %PDF- header + cw.print() confirm hone par hi Printed mark hota hai.
- FAST MULTI MODE + "🚀 Multi" (1.2s) PRESET preserved.
`;

function triggerTextFileDownload(fileName: string, content: string) {
  const blob = new Blob([content], { type: 'application/octet-stream' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

export function downloadChromeAutoPrintBat(): string {
  const fileName = 'START_CHROME_AUTO_PRINT.bat';
  triggerTextFileDownload(fileName, CHROME_AUTO_PRINT_BAT);
  return fileName;
}

export function downloadEdgeAutoPrintBat(): string {
  const fileName = 'START_EDGE_AUTO_PRINT.bat';
  triggerTextFileDownload(fileName, EDGE_AUTO_PRINT_BAT);
  return fileName;
}

export function downloadPermanentShortcutBat(): string {
  const fileName = 'MAKE_PERMANENT_AUTO_PRINT_SHORTCUT.bat';
  triggerTextFileDownload(fileName, PERMANENT_AUTO_PRINT_SHORTCUT_BAT);
  return fileName;
}

export type BillPrintBotVersionId = '3.4';

export interface BillPrintBotVersionMeta {
  id: BillPrintBotVersionId;
  semver: string;
  label: string;
  tag: string;
  note: string;
  fileName: string;
}

export const BILL_PRINT_BOT_VERSIONS: readonly BillPrintBotVersionMeta[] = [
  {
    id: '3.4',
    semver: '3.4.0',
    label: 'v3.4',
    tag: 'Latest',
    note: '60+ Bill Back & Deselect fix + Veh Check + strict %PDF- verify',
    fileName: 'GaadiDispatch_Fiori_BillPrint_Bot_v3_4.zip',
  },
];

export function buildFioriBillPrintExtensionFiles(_version: BillPrintBotVersionId = '3.4'): {
  fileName: string;
  files: Array<{ path: string; data: string | Uint8Array }>;
} {
  return {
    fileName: 'GaadiDispatch_Fiori_BillPrint_Bot_v3_4.zip',
    files: [
      { path: 'manifest.json', data: EXT_BILL_MANIFEST_JSON },
      { path: 'background.js', data: EXT_BILL_BACKGROUND_JS },
      { path: 'popup.html', data: EXT_BILL_POPUP_HTML },
      { path: 'popup.css', data: EXT_BILL_POPUP_CSS },
      { path: 'popup.js', data: EXT_BILL_POPUP_JS },
      { path: 'content.js', data: EXT_BILL_CONTENT_JS },
      { path: 'icon.png', data: base64ToUint8ArrayBill(EXT_BILL_ICON_B64) },
      { path: 'MAKE_PERMANENT_AUTO_PRINT_SHORTCUT.bat', data: PERMANENT_AUTO_PRINT_SHORTCUT_BAT },
      { path: 'START_CHROME_AUTO_PRINT.bat', data: CHROME_AUTO_PRINT_BAT },
      { path: 'START_EDGE_AUTO_PRINT.bat', data: EDGE_AUTO_PRINT_BAT },
      { path: 'README_SETUP.txt', data: EXT_BILL_README_TXT },
    ],
  };
}

export async function downloadFioriBillPrintExtensionZip(
  version: BillPrintBotVersionId = '3.4'
): Promise<string> {
  const { fileName, files } = buildFioriBillPrintExtensionFiles(version);
  const blob = await createZipArchiveBlob(files);

  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
  return fileName;
}
