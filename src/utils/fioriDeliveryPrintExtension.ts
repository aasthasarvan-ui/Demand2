import { createZipArchiveBlob } from './simpleZip';

/* =====================================================================
   GAADIDISPATCH — SAP FIORI MANAGE OUTPUT ITEMS FOR DELIVERIES
   DELIVERY NOTE BULK AUTO-PRINT BOT v1.7
   Edge & Chrome Extension (Manifest V3) — Zero external deps, Zero innerHTML

   Built specifically for:
   SAP S/4HANA Cloud -> Manage Output Items for Deliveries
   (#OutboundDelivery-manageOutputItems)

   v1.7 10+ OBD Complete Scan & Scroll Fix:
   - Auto-expands SAP "More [N/Total]" growing lists and scrolls virtualized/overflow
     tables (sap.m.Table & sap.ui.table.Table) during Go+Scan, Auto-Print & Multi Loop
     so earlier OBDs are never missed or blocked by lastPrintedDoc cutoff on 10+ OBD runs.
   - Auto-scrolls / loads "More" when locating an off-screen Delivery Note before Display click.
   - All v1.6 Speed Presets (1s/1.5s/4.5s/2x/Dlg), Zero Manual Next, Multi Loop, Landscape/Portrait,
     Descending List, Vehicle-No Guard & Anti-Double-Print Lock 100% preserved.

   v1.6 Speed & Full-Automation Upgrades (Bill Print Bot Engine):
   1. Fully Automatic Zero-Click Default (+ v1.6 Auto-Migration):
      - Default printMode = 'kiosk_auto' with autoPrintDelaySec = 1.5s & spoolerCooldownSec = 1.5s
        so it auto-prints, auto-marks Last Printed & advances in ~2-3s/doc (NO manual Next!).
      - Optional "🖨 Dialog" button remains available whenever manual Print Preview is needed.
   2. 1-Click Speed Presets (same as Bill Print Bot):
      - 🚀 1s (Ultra-Fast) · ⚡ 1.5s (Default Balanced) · ✅ 4.5s (Safe Network) · 📄 2× (Copies) · 🖨 Dialog
   3. Fast Isolated Iframe Engine:
      - opacity: 1 + 450ms onload settle (down from 1150ms) + 3× cw.print() retry.
      - Isolated 25s iframe cleanup (never cancels previous spool mid-print!).
      - Fast SAP busy check (180ms instant pass when idle, down from 920ms).
   4. Preserved v1.5 Features & Safety:
      - Last Printed Mark & Update Fix, Multi Loop (5s/10s/15s/30s/60s), Landscape/Portrait Toggle,
        Descending Delivery No List, Vehicle-No Guard, Anti-Double-Print Lock, Powercut Recovery,
        %PDF- verification, Zero-Save Downloads, Sticky SAPUI5 Header Matching.
   ===================================================================== */

export function parseDeliveryDocParts(raw: string | undefined): {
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

export function normalizeDeliveryDocNo(raw: string | undefined): string {
  const p = parseDeliveryDocParts(raw);
  return p ? p.norm : '';
}

const EXT_OBD_ICON_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAQklEQVR4nO3XMQ4AEBBAQRL//xk6E4W2O4m8s5l3R5nUGVmyAvD/OAB8AAQAfwAAAOAAABAAAwDAAQAAwAHAuwM8VwEjqP/rRwAAAABJRU5ErkJggg==';

function base64ToUint8ArrayObd(b64: string): Uint8Array {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

const EXT_OBD_MANIFEST_JSON = JSON.stringify(
  {
    manifest_version: 3,
    name: 'GaadiDispatch Delivery Note Print Bot',
    version: '1.7.0',
    description:
      'Edge & Chrome SAP S/4HANA Cloud Manage Output Items for Deliveries Auto-Print Bot v1.7: 10+ OBD Auto "More" & Scroll Full-Table Scan, Fast Auto Engine (1s/1.5s/4.5s/2x), Zero Manual Next, Multi Loop, Landscape/Portrait & Vehicle-No Guard.',
    icons: {
      '32': 'icon.png',
      '48': 'icon.png',
      '128': 'icon.png',
    },
    permissions: [
      'storage',
      'tabs',
      'activeTab',
      'scripting',
      'downloads',
      'downloads.open',
      'notifications',
    ],
    host_permissions: ['<all_urls>'],
    background: {
      service_worker: 'background.js',
    },
    action: {
      default_title: 'GaadiDispatch Delivery Note Print Bot (Alt+Shift+D)',
      default_popup: 'popup.html',
    },
    commands: {
      'toggle-obd-hud': {
        suggested_key: {
          default: 'Alt+Shift+D',
          mac: 'Alt+Shift+D',
        },
        description: 'Open or close Delivery Note Print Bot panel',
      },
      'next-obd-doc': {
        suggested_key: {
          default: 'Alt+Shift+K',
          mac: 'Alt+Shift+K',
        },
        description: 'Mark current Delivery Note printed & advance to next',
      },
      'stop-obd-bot': {
        suggested_key: {
          default: 'Alt+Shift+E',
          mac: 'Alt+Shift+E',
        },
        description: 'Immediately stop Delivery Note Auto-Print loop',
      },
    },
    content_scripts: [
      {
        matches: ['<all_urls>'],
        all_frames: true,
        run_at: 'document_start',
        world: 'MAIN',
        js: ['page_hook.js'],
      },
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

/* ---- MAIN-WORLD INTERCEPTOR (Captures SAP Delivery Note Display PDF URLs cleanly) ---- */
const EXT_OBD_PAGE_HOOK_JS = `// GaadiDispatch Delivery Note Print Bot v1.7 — MAIN-world PDF URL Hook
(function () {
  if (window.__gdObdPrintPageHookInstalled) return;
  window.__gdObdPrintPageHookInstalled = true;

  function isActive() {
    try {
      return document.documentElement && document.documentElement.getAttribute('data-gd-obd-print-active') === '1';
    } catch (e) {
      return false;
    }
  }

  function currentToken() {
    try {
      return document.documentElement.getAttribute('data-gd-obd-doc-token') || '';
    } catch (e) {
      return '';
    }
  }

  function looksLikeDeliveryPdfUrl(rawUrl) {
    if (!rawUrl || typeof rawUrl !== 'string') return false;
    const u = rawUrl.trim();
    if (!u || /^javascript:/i.test(u) || /^mailto:/i.test(u)) return false;
    if (/^blob:/i.test(u)) return true;
    return /pdf|outputitem|getdocument|renderpdf|delivery.?note|apoc_|fop|fdp_|\\/\\$value/i.test(u);
  }

  let lastEmitUrl = '';
  let lastEmitTok = '';
  let lastEmitTs = 0;

  function emitCaptured(url, kind) {
    try {
      const absUrl = /^blob:|^data:/i.test(url) ? url : new URL(url, window.location.href).href;
      const tok = currentToken();
      const now = Date.now();
      // Prevent back-to-back duplicate fires for the same document token
      if (tok && tok === lastEmitTok && absUrl === lastEmitUrl && (now - lastEmitTs) < 4000) {
        return true;
      }
      lastEmitTok = tok;
      lastEmitUrl = absUrl;
      lastEmitTs = now;
      window.postMessage(
        { source: 'GD_OBD_PRINT_HOOK', action: 'CAPTURED_PDF_URL', url: absUrl, kind: kind || 'hook', docToken: tok, ts: now },
        '*'
      );
      return true;
    } catch (e) {
      return false;
    }
  }

  // 1. Intercept window.open (SAP sap.m.URLHelper.redirect(pdfUrl, true) uses this!)
  const origOpen = window.open;
  window.open = function (url, target, features) {
    try {
      if (isActive() && url && looksLikeDeliveryPdfUrl(String(url))) {
        const mode = document.documentElement.getAttribute('data-gd-obd-print-mode') || 'silent';
        if (mode === 'silent') {
          if (emitCaptured(String(url), 'window.open')) {
            return { closed: false, focus: function () {}, close: function () {}, blur: function () {}, location: { href: String(url) } };
          }
        } else {
          try {
            window.postMessage(
              { source: 'GD_OBD_PRINT_HOOK', action: 'OPENED_PDF_TAB', url: String(url), docToken: currentToken(), ts: Date.now() },
              '*'
            );
          } catch (e2) {}
        }
      }
    } catch (e) {}
    return origOpen.apply(this, arguments);
  };

  // 2. Intercept programmatic <a href="..."> .click() used by SAP UI5 File/PDF download
  const origAnchorClick = HTMLAnchorElement.prototype.click;
  HTMLAnchorElement.prototype.click = function () {
    try {
      if (isActive()) {
        const href = this.getAttribute('href') || this.href || '';
        const dl = this.getAttribute('download') || '';
        const mode = document.documentElement.getAttribute('data-gd-obd-print-mode') || 'silent';
        if (href && (dl || looksLikeDeliveryPdfUrl(href))) {
          if (mode === 'silent' && emitCaptured(href, dl ? 'a-download' : 'a-click')) {
            return undefined;
          }
        }
      }
    } catch (e) {}
    return origAnchorClick.apply(this, arguments);
  };

  // 3. Intercept user/synthetic DOM clicks on <a target="_blank" href="...pdf...">
  document.addEventListener('click', function (ev) {
    try {
      if (!isActive()) return;
      const a = ev.target && ev.target.closest ? ev.target.closest('a[href]') : null;
      if (!a) return;
      const href = a.getAttribute('href') || a.href || '';
      const dl = a.getAttribute('download') || '';
      const tgt = (a.getAttribute('target') || '').toLowerCase();
      if ((dl || tgt === '_blank') && looksLikeDeliveryPdfUrl(href)) {
        const mode = document.documentElement.getAttribute('data-gd-obd-print-mode') || 'silent';
        if (mode === 'silent' && emitCaptured(href, 'click-event')) {
          ev.preventDefault();
          ev.stopPropagation();
        }
      }
    } catch (e) {}
  }, true);
})();
`;

/* ---- BACKGROUND SERVICE WORKER (Strict Anti-Double-Print Lock + Powercut Recovery + Zero-Save Downloads) ---- */
const EXT_OBD_BACKGROUND_JS = `// GaadiDispatch SAP Fiori Delivery Note Print Bot v1.7 — Service Worker
const KEY_LAST_DOC = 'gd_obd_last_printed';
const KEY_PRINTED = 'gd_obd_printed_history';
const KEY_SESSION = 'gd_obd_session';
const KEY_FAILED = 'gd_obd_failed_docs';
const KEY_INTERRUPTED = 'gd_obd_interrupted_info';
const KEY_INFLIGHT = 'gd_obd_inflight_doc';
const KEY_HUD_TABS = 'gd_obd_hud_tabs';
const KEY_CAL = 'gd_obd_calibration';
const KEY_SETTINGS = 'gd_obd_settings';

const pendingDownloads = {}; // { [downloadId]: { docNo, runId, docSeq, tabId, mode, startedAt, url, filename, fetchAttempted } }
const openedPrintTabs = {};  // { [tabId]: { docNo, createdAt } }
let lastUserWindowId = null;
let autoAdvanceTimer = null;
let loopWaitTimer = null;

try {
  if (chrome.windows && chrome.windows.onFocusChanged) {
    chrome.windows.onFocusChanged.addListener((winId) => {
      if (winId && winId > 0) {
        chrome.tabs.query({ windowId: winId, active: true }, (tabs) => {
          const t = tabs && tabs[0];
          const u = String((t && t.url) || '').toLowerCase();
          if (t && !u.includes('pdf') && !u.startsWith('chrome-extension://')) {
            lastUserWindowId = winId;
          }
        });
      }
    });
  }
} catch (e) {}

function restoreUserWindowFocusSoon() {
  if (!lastUserWindowId) return;
  try {
    if (chrome.windows && chrome.windows.update) {
      setTimeout(() => {
        try { chrome.windows.update(lastUserWindowId, { focused: true }, () => {}); } catch (e) {}
      }, 280);
    }
  } catch (e) {}
}

function normDoc(raw) {
  const s = String(raw || '').trim().toUpperCase().replace(/\\s+/g, '');
  const m = s.match(/^([A-Z]{0,6})(\\d+)$/);
  if (!m) return s;
  return (m[1] || '') + ((m[2] || '').replace(/^0+/, '') || '0');
}

function parseDocParts(raw) {
  const s = String(raw || '').trim().toUpperCase().replace(/\\s+/g, '');
  if (!s) return null;
  const m = s.match(/^([A-Z]{0,6})(\\d+)$/);
  if (!m) return { raw: s, norm: s, prefix: s, numStr: '' };
  const prefix = m[1] || '';
  const numStr = (m[2] || '').replace(/^0+/, '') || '0';
  return { raw: s, norm: prefix + numStr, prefix, numStr };
}

function compareDocs(a, b) {
  const pa = parseDocParts(a);
  const pb = parseDocParts(b);
  if (!pa && !pb) return 0;
  if (!pa) return -1;
  if (!pb) return 1;
  if (pa.prefix === pb.prefix && pa.numStr && pb.numStr) {
    try {
      const ba = BigInt(pa.numStr);
      const bb = BigInt(pb.numStr);
      return ba < bb ? -1 : ba > bb ? 1 : 0;
    } catch (e) {
      return Number(pa.numStr) - Number(pb.numStr);
    }
  }
  return pa.norm.localeCompare(pb.norm);
}

function makeRunId() {
  return 'run_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7);
}

function defaultSettings() {
  return {
    handleMode: 'silent',        // 'silent' (No Popup iframe A4) | 'open_download' (auto-click Open)
    printMode: 'kiosk_auto',     // DEFAULT FAST AUTO (like Bill Print Bot): 'kiosk_auto' | 'wait_dialog' (manual Print Preview)
    orientation: 'landscape',    // 'landscape' (A4 Landscape) | 'portrait' (A4 Portrait)
    multiLoopEnabled: false,     // true: automatically rescan Go -> print new Delivery Notes in a loop
    multiLoopSec: 10,            // seconds between Multi Loop rescans (5/10/15/30/60)
    confirmMode: 'auto',         // 'auto' (spooler cooldown auto-next) | 'manual' (press Alt+N after each sheet checks out)
    spoolerCooldownSec: 1.5,     // spacing between deliveries (1.0s / 1.5s / 2.0s / 4.5s)
    autoPrintDelaySec: 1.5,      // delay after cw.print() returns in silent auto mode before marking Printed & advancing
    autoReturnSec: 2,            // used in auto-open download tab mode
    copies: 1,
    skipAlreadyPrinted: true,
    onlyCompletedStatus: true,
    requireVehicleNo: true,
    stopOnError: true,           // SAFE DEFAULT: Pause immediately on error/offline/session timeout instead of blind skip!
    soundAlerts: true,
    downloadWaitTimeoutSec: 20,
    migratedFastAutoV16: true,
  };
}

function defaultSession() {
  return {
    running: false,
    stopAfterCurrent: false,
    phase: 'IDLE', // 'IDLE' | 'CLICKING_DISPLAY' | 'WAIT_PDF' | 'PRINTING' | 'WAIT_MANUAL_CONFIRM' | 'COOLDOWN' | 'LOOP_WAIT'
    runId: '',
    docSeq: 0,
    loopCount: 1,
    sourceTabId: null,
    printTabId: null,
    queue: [],
    idx: 0,
    currentDoc: '',
    currentMeta: null,
    lastActionTs: 0,
    lastError: '',
    retryCount: 0,
    sessionPrintedCount: 0,
    reprintMode: false,
  };
}

function broadcastAll(msg) {
  try {
    chrome.tabs.query({}, (tabs) => {
      if (!Array.isArray(tabs)) return;
      for (let i = 0; i < tabs.length; i++) {
        if (tabs[i] && tabs[i].id) {
          chrome.tabs.sendMessage(tabs[i].id, msg).catch(() => {});
        }
      }
    });
  } catch (e) {}
}

function sendToTab(tabId, msg) {
  if (!tabId) return;
  try { chrome.tabs.sendMessage(tabId, msg).catch(() => {}); } catch (e) {}
}

function notifyUser(title, message) {
  try {
    if (chrome.notifications && chrome.notifications.create) {
      chrome.notifications.create({
        type: 'basic',
        iconUrl: 'icon.png',
        title: title || 'Delivery Note Print Bot',
        message: message || '',
      });
    }
  } catch (e) {}
}

function buildStateObj(res, tabId) {
  const hudTabs = (res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object') ? res[KEY_HUD_TABS] : {};
  const rawSet = (res[KEY_SETTINGS] && typeof res[KEY_SETTINGS] === 'object') ? res[KEY_SETTINGS] : {};
  const settings = Object.assign(defaultSettings(), rawSet);
  // One-time migration: switch existing v1.4/v1.5 users to Bill-Print-Bot-style fast automatic defaults!
  if (!rawSet.migratedFastAutoV16) {
    settings.printMode = 'kiosk_auto';
    settings.spoolerCooldownSec = 1.5;
    settings.autoPrintDelaySec = 1.5;
    settings.autoReturnSec = 2;
    settings.confirmMode = 'auto';
    settings.migratedFastAutoV16 = true;
    try { chrome.storage.local.set({ [KEY_SETTINGS]: settings }); } catch (e) {}
  }
  const session = Object.assign(defaultSession(), res[KEY_SESSION] || {});
  const printed = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
  const failedDocs = Array.isArray(res[KEY_FAILED]) ? res[KEY_FAILED] : [];
  return {
    lastPrintedDoc: String(res[KEY_LAST_DOC] || ''),
    printedHistory: printed,
    failedDocs,
    interruptedInfo: res[KEY_INTERRUPTED] || null,
    inflightDoc: res[KEY_INFLIGHT] || null,
    session,
    settings,
    calibration: res[KEY_CAL] || {},
    hudOpen: tabId ? Boolean(hudTabs[tabId]) : Object.keys(hudTabs).length > 0,
  };
}

function isNormInHistory(printedList, docNo) {
  const n = normDoc(docNo);
  if (!n) return false;
  return Array.isArray(printedList) && printedList.some((x) => x && normDoc(x.docNo) === n);
}

function isDocBlockedByCutoff(printedList, lastPrintedDoc, docNo) {
  if (isNormInHistory(printedList, docNo)) return true;
  const p = parseDocParts(docNo);
  const lp = parseDocParts(lastPrintedDoc);
  if (!p || !lp) return false;
  if (p.prefix === lp.prefix && p.numStr && lp.numStr) {
    return compareDocs(p.norm, lp.norm) <= 0;
  }
  return p.norm === lp.norm;
}

function markDocPrintedInternal(docNo, meta, cb) {
  const p = parseDocParts(docNo);
  if (!p) { if (cb) cb(null); return; }
  chrome.storage.local.get([KEY_LAST_DOC, KEY_PRINTED, KEY_FAILED, KEY_INTERRUPTED, KEY_INFLIGHT], (res) => {
    const prevList = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
    const nowTs = Date.now();
    const filtered = prevList.filter((x) => x && normDoc(x.docNo) !== p.norm);
    filtered.push({
      docNo: p.raw,
      norm: p.norm,
      shipTo: (meta && meta.shipTo) || '',
      plannedGiDate: (meta && meta.plannedGiDate) || '',
      status: (meta && meta.status) || '',
      printedAt: nowTs,
    });
    const trimmed = filtered.slice(-1200);
    let nextLast = String(res[KEY_LAST_DOC] || '');
    const pp = parseDocParts(nextLast);
    if (!pp) {
      nextLast = p.raw;
    } else if (pp.prefix === p.prefix && p.numStr && pp.numStr) {
      if (compareDocs(p.norm, pp.norm) >= 0) nextLast = p.raw;
    } else {
      nextLast = p.raw;
    }
    const prevFails = Array.isArray(res[KEY_FAILED]) ? res[KEY_FAILED] : [];
    const nextFails = prevFails.filter((f) => f && normDoc(f.docNo) !== p.norm);
    const prevIntr = res[KEY_INTERRUPTED] || null;
    const nextIntr = (prevIntr && normDoc(prevIntr.docNo) === p.norm) ? null : prevIntr;
    const prevInf = res[KEY_INFLIGHT] || null;
    const nextInf = (prevInf && normDoc(prevInf.docNo) === p.norm) ? null : prevInf;
    chrome.storage.local.set(
      {
        [KEY_LAST_DOC]: nextLast,
        [KEY_PRINTED]: trimmed,
        [KEY_FAILED]: nextFails,
        [KEY_INTERRUPTED]: nextIntr,
        [KEY_INFLIGHT]: nextInf,
      },
      () => {
        if (cb) cb({ lastPrintedDoc: nextLast, printedHistory: trimmed, failedDocs: nextFails });
      }
    );
  });
}

function recordFailedDoc(docNo, reason, meta, cb) {
  const p = parseDocParts(docNo);
  if (!p) { if (cb) cb(); return; }
  chrome.storage.local.get([KEY_FAILED], (res) => {
    const list = Array.isArray(res[KEY_FAILED]) ? res[KEY_FAILED] : [];
    const next = list.filter((x) => x && normDoc(x.docNo) !== p.norm);
    next.push({
      docNo: p.raw,
      norm: p.norm,
      reason: String(reason || 'Print / download failed').slice(0, 160),
      shipTo: (meta && meta.shipTo) || '',
      plannedGiDate: (meta && meta.plannedGiDate) || '',
      failedAt: Date.now(),
    });
    chrome.storage.local.set({ [KEY_FAILED]: next.slice(-250) }, () => {
      if (cb) cb(next);
    });
  });
}

function clearTimers() {
  if (autoAdvanceTimer) { clearTimeout(autoAdvanceTimer); autoAdvanceTimer = null; }
  if (loopWaitTimer) { clearTimeout(loopWaitTimer); loopWaitTimer = null; }
}

function scheduleNextLoopCycle(sess, settings, doneCnt, lastPrintedDoc, prevNote) {
  clearTimers();
  const nextLoop = (Number(sess.loopCount) || 1) + 1;
  const waitSec = Math.max(5, Math.round(Number(settings.multiLoopSec) || 10));
  const expectedRunId = sess.runId || makeRunId();
  const nextSess = Object.assign({}, sess, {
    running: true,
    stopAfterCurrent: false,
    phase: 'LOOP_WAIT',
    runId: expectedRunId,
    loopCount: nextLoop,
    queue: [],
    idx: 0,
    currentDoc: '',
    currentMeta: null,
    printTabId: null,
    sessionPrintedCount: doneCnt,
    lastError: '',
    lastActionTs: Date.now(),
  });
  chrome.storage.local.set({ [KEY_SESSION]: nextSess, [KEY_INFLIGHT]: null }, () => {
    broadcastAll({
      type: 'OBD_STATE_CHANGED',
      reason: 'loop_wait',
      lastPrintedDoc,
      note: (prevNote ? prevNote + ' · ' : '') + '🔁 Loop #' + nextLoop + ' in ' + waitSec + 's (Last: ' + (lastPrintedDoc || 'None') + ')',
    });
    loopWaitTimer = setTimeout(() => {
      chrome.storage.local.get([KEY_SESSION, KEY_SETTINGS], (r2) => {
        const s2 = Object.assign(defaultSession(), r2[KEY_SESSION] || {});
        const st2 = Object.assign(defaultSettings(), r2[KEY_SETTINGS] || {});
        if (!s2.running || s2.runId !== expectedRunId || !st2.multiLoopEnabled) return;
        sendToTab(s2.sourceTabId, { type: 'OBD_LOOP_RESCAN', runId: expectedRunId, loopCount: nextLoop });
      });
    }, waitSec * 1000);
  });
}

function buildRemainingUnprintedQueue(sess, printedList, lastPrintedDoc, includeCurrent) {
  const q = Array.isArray(sess.queue) ? sess.queue : [];
  const startIdx = includeCurrent ? Math.max(0, Number(sess.idx) || 0) : Math.max(0, (Number(sess.idx) || 0) + 1);
  const tail = q.slice(startIdx);
  if (sess.reprintMode) return tail;
  return tail.filter((item) => item && item.docNo && !isDocBlockedByCutoff(printedList, lastPrintedDoc, item.docNo));
}

function stopSessionInternal(reason, markInterrupted) {
  clearTimers();
  chrome.storage.local.get([KEY_SESSION, KEY_PRINTED, KEY_LAST_DOC, KEY_INFLIGHT], (res) => {
    const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
    const printed = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
    const lastPrintedDoc = String(res[KEY_LAST_DOC] || '');
    const inflight = res[KEY_INFLIGHT] || null;
    const curDoc = sess.currentDoc || '';
    const nextSess = Object.assign({}, sess, {
      running: false,
      stopAfterCurrent: false,
      phase: 'IDLE',
      lastError: reason || '',
      lastActionTs: Date.now(),
      printTabId: null,
    });
    const updates = { [KEY_SESSION]: nextSess, [KEY_INFLIGHT]: null };
    if (markInterrupted && curDoc) {
      updates[KEY_INTERRUPTED] = {
        docNo: curDoc,
        meta: sess.currentMeta || null,
        phaseAtInterrupt: (inflight && inflight.phase) || sess.phase || 'PRINTING',
        reason: reason || 'Interrupted',
        remainingQueue: buildRemainingUnprintedQueue(sess, printed, lastPrintedDoc, false),
        ts: Date.now(),
      };
    }
    chrome.storage.local.set(updates, () => {
      broadcastAll({ type: 'OBD_STATE_CHANGED', reason: reason || 'stopped', note: reason || '' });
    });
  });
}

function dispatchRunCurrentDoc(sess) {
  if (!sess || !sess.running || !sess.sourceTabId || !sess.currentDoc) return;
  const inflight = {
    docNo: sess.currentDoc,
    norm: normDoc(sess.currentDoc),
    runId: sess.runId,
    docSeq: sess.docSeq,
    phase: 'DISPATCHING',
    ts: Date.now(),
  };
  chrome.storage.local.set({ [KEY_INFLIGHT]: inflight }, () => {
    sendToTab(sess.sourceTabId, {
      type: 'OBD_RUN_CURRENT_DOC',
      runId: sess.runId,
      docSeq: sess.docSeq,
      docNo: sess.currentDoc,
    });
  });
}

function advanceToNextDoc(prevOk, prevNote) {
  clearTimers();
  chrome.storage.local.get([KEY_SESSION, KEY_SETTINGS, KEY_PRINTED, KEY_LAST_DOC], (res) => {
    const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
    const settings = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {});
    const printed = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
    const lastPrintedDoc = String(res[KEY_LAST_DOC] || '');
    if (!sess.running) return;
    const oldPrintTab = sess.printTabId;
    if (oldPrintTab) {
      delete openedPrintTabs[oldPrintTab];
      try { chrome.tabs.remove(oldPrintTab).catch(() => {}); } catch (e) {}
    }

    const doneCnt = (Number(sess.sessionPrintedCount) || 0) + (prevOk ? 1 : 0);

    // If operator requested "Stop After Current", stop cleanly NOW without starting next Delivery Note!
    if (sess.stopAfterCurrent) {
      const rem = buildRemainingUnprintedQueue(sess, printed, lastPrintedDoc, false);
      const nextSess = Object.assign({}, sess, {
        running: false,
        stopAfterCurrent: false,
        phase: 'IDLE',
        idx: Math.min((sess.queue || []).length, (Number(sess.idx) || 0) + 1),
        currentDoc: rem[0] ? rem[0].docNo : '',
        printTabId: null,
        sessionPrintedCount: doneCnt,
        lastError: '',
        lastActionTs: Date.now(),
      });
      chrome.storage.local.set({ [KEY_SESSION]: nextSess, [KEY_INFLIGHT]: null }, () => {
        broadcastAll({
          type: 'OBD_STATE_CHANGED',
          reason: 'stopped_after_current',
          note: '⏹ Safely paused after ' + (sess.currentDoc || 'current sheet') + ' (' + rem.length + ' remaining).',
        });
      });
      return;
    }

    const q = Array.isArray(sess.queue) ? sess.queue : [];
    let nextIdx = (Number(sess.idx) || 0) + 1;

    // Strict Anti-Double-Print Skip: fast-forward past any doc already recorded in printedHistory or <= lastPrintedDoc (unless Reprint Mode)
    if (!sess.reprintMode && settings.skipAlreadyPrinted !== false) {
      while (nextIdx < q.length && isDocBlockedByCutoff(printed, lastPrintedDoc, q[nextIdx] && q[nextIdx].docNo)) {
        nextIdx += 1;
      }
    }

    if (nextIdx >= q.length) {
      if (settings.multiLoopEnabled && !sess.stopAfterCurrent && !sess.reprintMode) {
        scheduleNextLoopCycle(sess, settings, doneCnt, lastPrintedDoc, prevNote || ('Batch done: ' + doneCnt + ' printed'));
        return;
      }
      const nextSess = Object.assign({}, sess, {
        running: false,
        stopAfterCurrent: false,
        phase: 'IDLE',
        idx: q.length,
        currentDoc: '',
        printTabId: null,
        sessionPrintedCount: doneCnt,
        lastError: '',
        lastActionTs: Date.now(),
      });
      chrome.storage.local.set({ [KEY_SESSION]: nextSess, [KEY_INFLIGHT]: null }, () => {
        notifyUser('Delivery Notes Complete', doneCnt + ' Delivery Note(s) processed safely. Last: ' + (lastPrintedDoc || 'None'));
        broadcastAll({
          type: 'OBD_STATE_CHANGED',
          reason: 'queue_complete',
          lastPrintedDoc,
          note: '✓ Complete: ' + doneCnt + ' printed · Last: ' + (lastPrintedDoc || 'None'),
        });
      });
      return;
    }

    const nextItem = q[nextIdx];
    const nextDoc = String((nextItem && nextItem.docNo) || '').trim();
    const nextSeq = (Number(sess.docSeq) || 0) + 1;
    const waitMs = Math.max(800, Math.round((Number(settings.spoolerCooldownSec) || 1.5) * 1000));
    const expectedRunId = sess.runId;

    const nextSess = Object.assign({}, sess, {
      running: true,
      phase: 'COOLDOWN',
      docSeq: nextSeq,
      idx: nextIdx,
      currentDoc: nextDoc,
      currentMeta: nextItem || null,
      printTabId: null,
      retryCount: 0,
      sessionPrintedCount: doneCnt,
      lastActionTs: Date.now(),
      lastError: '',
    });

    chrome.storage.local.set({ [KEY_SESSION]: nextSess, [KEY_INFLIGHT]: null }, () => {
      broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'cooldown', note: (prevNote ? prevNote + ' · ' : '') + 'Next ' + nextDoc + ' in ' + (waitMs / 1000).toFixed(1) + 's' });
      autoAdvanceTimer = setTimeout(() => {
        chrome.storage.local.get([KEY_SESSION, KEY_PRINTED, KEY_SETTINGS], (r2) => {
          const s2 = Object.assign(defaultSession(), r2[KEY_SESSION] || {});
          const p2 = Array.isArray(r2[KEY_PRINTED]) ? r2[KEY_PRINTED] : [];
          const st2 = Object.assign(defaultSettings(), r2[KEY_SETTINGS] || {});
          if (!s2.running || s2.runId !== expectedRunId || Number(s2.docSeq) !== nextSeq) return;
          if (!s2.reprintMode && st2.skipAlreadyPrinted !== false && isNormInHistory(p2, s2.currentDoc)) {
            advanceToNextDoc(false, 'Skipped already-printed ' + s2.currentDoc);
            return;
          }
          s2.phase = 'CLICKING_DISPLAY';
          s2.lastActionTs = Date.now();
          chrome.storage.local.set({ [KEY_SESSION]: s2 }, () => {
            broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'next_doc' });
            dispatchRunCurrentDoc(s2);
          });
        });
      }, waitMs);
    });
  });
}

/* ---- Powercut / Crash Safe Boot Guard (Never Blindly Reprints on Startup!) ---- */
function recoverOnBoot() {
  chrome.storage.local.get([KEY_SESSION, KEY_FAILED, KEY_PRINTED, KEY_LAST_DOC, KEY_INFLIGHT], (res) => {
    const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
    const printed = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
    const lastPrintedDoc = String(res[KEY_LAST_DOC] || '');
    const inflight = res[KEY_INFLIGHT] || null;
    if (sess.running && sess.currentDoc) {
      const fails = Array.isArray(res[KEY_FAILED]) ? res[KEY_FAILED].slice() : [];
      const curNorm = normDoc(sess.currentDoc);
      const alreadyDone = isNormInHistory(printed, sess.currentDoc);
      if (!alreadyDone && !fails.some((f) => f && normDoc(f.docNo) === curNorm)) {
        fails.push({
          docNo: sess.currentDoc,
          norm: curNorm,
          reason: 'Interrupted (Powercut / Browser restart)',
          shipTo: (sess.currentMeta && sess.currentMeta.shipTo) || '',
          plannedGiDate: (sess.currentMeta && sess.currentMeta.plannedGiDate) || '',
          failedAt: Date.now(),
        });
      }
      const remainingQueue = buildRemainingUnprintedQueue(sess, printed, lastPrintedDoc, false);
      chrome.storage.local.set({
        [KEY_SESSION]: Object.assign({}, sess, {
          running: false,
          stopAfterCurrent: false,
          phase: 'IDLE',
          printTabId: null,
          lastError: 'Powercut recovery: printer check karke choice chunein',
        }),
        [KEY_FAILED]: fails.slice(-250),
        [KEY_INFLIGHT]: null,
        [KEY_INTERRUPTED]: {
          docNo: sess.currentDoc,
          meta: sess.currentMeta || null,
          phaseAtInterrupt: (inflight && inflight.phase) || sess.phase || 'PRINTING',
          reason: 'Powercut / Browser restart mid-print',
          remainingQueue,
          ts: Date.now(),
        },
      });
    }
  });
}

const claimedPrintTokens = {}; // { [runId:docSeq]: { docNo, url, ts } }
const lastHttpUrlByNorm = {};  // { [normDoc]: url }

function extractPnlFromString(raw) {
  const s = String(raw || '').toUpperCase();
  const m = s.match(/(?:^|[^A-Z0-9])([A-Z]{2,5}\\d{6,10})(?:[^A-Z0-9]|$)/);
  return m ? m[1] : '';
}

function cancelAndEraseDownload(did) {
  if (!did || !chrome.downloads) return;
  delete pendingDownloads[did];
  try {
    chrome.downloads.cancel(did, () => {
      try {
        if (chrome.downloads.removeFile) {
          chrome.downloads.removeFile(did, () => {
            try { if (chrome.downloads.erase) chrome.downloads.erase({ id: did }); } catch (e) {}
          });
        } else if (chrome.downloads.erase) {
          chrome.downloads.erase({ id: did });
        }
      } catch (e) {
        try { if (chrome.downloads.erase) chrome.downloads.erase({ id: did }); } catch (e2) {}
      }
    });
  } catch (e) {}
}

chrome.runtime.onStartup.addListener(() => {
  recoverOnBoot();
});

/* ---- Edge / Chrome Downloads API Auto-Handler (Zero Disk Save in Silent Mode + Filename Mismatch Guard) ---- */
if (chrome.downloads && chrome.downloads.onCreated) {
  chrome.downloads.onCreated.addListener((item) => {
    if (!item || !item.id) return;
    chrome.storage.local.get([KEY_SESSION, KEY_SETTINGS], (res) => {
      const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
      const settings = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {});
      if (!sess.running) return;
      const dlUrl = String(item.finalUrl || item.url || '');
      const fname = String(item.filename || '');
      const mime = String(item.mime || '').toLowerCase();
      const looksPdf =
        mime.includes('pdf') ||
        /\\.pdf($|\\?)/i.test(fname) ||
        /\\.pdf($|\\?)/i.test(dlUrl) ||
        /delivery\\s*note|pnl\\d+|outputitem|getdocument|renderpdf/i.test(fname + ' ' + dlUrl);
      if (!looksPdf) return;

      // Strict Delivery Note filename mismatch guard (prevents printing PNL8127005 when PNL8127004 is expected!)
      const fileDoc = extractPnlFromString(fname);
      const expectedDoc = String(sess.currentDoc || '').trim();
      if (fileDoc && expectedDoc && normDoc(fileDoc) !== normDoc(expectedDoc)) {
        cancelAndEraseDownload(item.id);
        recordFailedDoc(expectedDoc, 'Mismatch PDF: expected ' + expectedDoc + ' but got ' + fileDoc, sess.currentMeta, () => {
          stopSessionInternal('⚠ Wrong PDF blocked! Expected ' + expectedDoc + ' but SAP gave ' + fileDoc, true);
        });
        return;
      }

      const mode = settings.handleMode === 'open_download' ? 'open_download' : 'silent';
      pendingDownloads[item.id] = {
        docNo: expectedDoc,
        runId: sess.runId || '',
        docSeq: Number(sess.docSeq) || 0,
        tabId: sess.sourceTabId,
        mode,
        url: dlUrl,
        filename: fname,
        startedAt: Date.now(),
        fetchAttempted: false,
      };
      // In Silent mode, PAUSE immediately so browser doesn't write to disk while we fetch in RAM!
      if (mode === 'silent' && sess.sourceTabId && /^https?:/i.test(dlUrl)) {
        try { if (chrome.downloads.pause) chrome.downloads.pause(item.id, () => {}); } catch (e) {}
        pendingDownloads[item.id].fetchAttempted = true;
        sendToTab(sess.sourceTabId, {
          type: 'OBD_FETCH_AND_PRINT_PDF',
          url: dlUrl,
          filename: fname,
          downloadId: item.id,
          docNo: expectedDoc,
          runId: sess.runId || '',
          docSeq: Number(sess.docSeq) || 0,
        });
      }
    });
  });

  chrome.downloads.onChanged.addListener((delta) => {
    if (!delta || !delta.id || !delta.state) return;
    const info = pendingDownloads[delta.id];
    if (!info) return;
    if (delta.state.current === 'complete') {
      if (info.mode === 'open_download') {
        try {
          if (chrome.downloads.open) chrome.downloads.open(delta.id);
          restoreUserWindowFocusSoon();
        } catch (e) {}
        chrome.storage.local.get([KEY_SESSION, KEY_SETTINGS], (res) => {
          const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
          const settings = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {});
          if (!sess.running || (info.runId && sess.runId !== info.runId)) return;
          const docNo = sess.currentDoc || info.docNo;
          markDocPrintedInternal(docNo, sess.currentMeta, () => {
            if (settings.confirmMode === 'manual') {
              const sNext = Object.assign({}, sess, { phase: 'WAIT_MANUAL_CONFIRM', lastActionTs: Date.now() });
              chrome.storage.local.set({ [KEY_SESSION]: sNext }, () => {
                broadcastAll({
                  type: 'OBD_STATE_CHANGED',
                  reason: 'wait_manual',
                  note: 'Opened ' + docNo + ' — print check karke Alt+N / "✓ Mark Current" dabayein!',
                });
              });
              return;
            }
            const waitSec = Math.max(1, Number(settings.autoReturnSec) || 2);
            broadcastAll({
              type: 'OBD_STATE_CHANGED',
              reason: 'opened_download',
              note: 'Opened ' + docNo + ' PDF — next in ' + waitSec + 's',
            });
            clearTimers();
            autoAdvanceTimer = setTimeout(() => {
              advanceToNextDoc(true, 'Opened & marked printed: ' + docNo);
            }, waitSec * 1000);
          });
        });
      }
      delete pendingDownloads[delta.id];
    } else if (delta.state.current === 'interrupted') {
      delete pendingDownloads[delta.id];
    }
  });
}

/* ---- Keyboard shortcuts ---- */
chrome.commands.onCommand.addListener((cmd) => {
  chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
    const tid = (tabs && tabs[0] && tabs[0].id) ? tabs[0].id : null;
    if (cmd === 'toggle-obd-hud' && tid) {
      chrome.storage.local.get([KEY_HUD_TABS], (res) => {
        const hudTabs = (res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object') ? Object.assign({}, res[KEY_HUD_TABS]) : {};
        const nextOpen = !Boolean(hudTabs[tid]);
        if (nextOpen) hudTabs[tid] = true; else delete hudTabs[tid];
        chrome.storage.local.set({ [KEY_HUD_TABS]: hudTabs }, () => {
          sendToTab(tid, { type: 'OBD_HUD_VISIBILITY', open: nextOpen });
        });
      });
    } else if (cmd === 'stop-obd-bot') {
      stopSessionInternal('Stopped by shortcut (Alt+Shift+E)', false);
    } else if (cmd === 'next-obd-doc') {
      chrome.storage.local.get([KEY_SESSION], (res) => {
        const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
        if (sess.running && sess.currentDoc) {
          markDocPrintedInternal(sess.currentDoc, sess.currentMeta, () => {
            advanceToNextDoc(true, 'Confirmed printed: ' + sess.currentDoc);
          });
        }
      });
    }
  });
});

/* ---- Message Bus ---- */
chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (!msg || !msg.type) return false;
  const senderTabId = (sender && sender.tab && sender.tab.id) ? sender.tab.id : null;

  if (msg.type === 'OBD_GET_STATE') {
    chrome.storage.local.get([KEY_LAST_DOC, KEY_PRINTED, KEY_SESSION, KEY_FAILED, KEY_INTERRUPTED, KEY_INFLIGHT, KEY_HUD_TABS, KEY_CAL, KEY_SETTINGS], (res) => {
      sendResponse(buildStateObj(res, msg.tabId || senderTabId));
    });
    return true;
  }

  if (msg.type === 'OBD_TOGGLE_HUD') {
    const tid = msg.tabId || senderTabId;
    if (!tid) { sendResponse({ ok: false }); return false; }
    chrome.storage.local.get([KEY_HUD_TABS], (res) => {
      const hudTabs = (res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object') ? Object.assign({}, res[KEY_HUD_TABS]) : {};
      if (msg.open) hudTabs[tid] = true; else delete hudTabs[tid];
      chrome.storage.local.set({ [KEY_HUD_TABS]: hudTabs }, () => {
        sendToTab(tid, { type: 'OBD_HUD_VISIBILITY', open: Boolean(msg.open) });
        sendResponse({ ok: true, open: Boolean(msg.open) });
      });
    });
    return true;
  }

  if (msg.type === 'OBD_SAVE_SETTINGS') {
    chrome.storage.local.get([KEY_SETTINGS], (res) => {
      const next = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {}, msg.settings || {});
      chrome.storage.local.set({ [KEY_SETTINGS]: next }, () => {
        broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'settings' });
        sendResponse({ ok: true, settings: next });
      });
    });
    return true;
  }

  if (msg.type === 'OBD_SAVE_CAL') {
    chrome.storage.local.get([KEY_CAL], (res) => {
      const cur = (res[KEY_CAL] && typeof res[KEY_CAL] === 'object') ? Object.assign({}, res[KEY_CAL]) : {};
      const host = String(msg.hostKey || 'default');
      cur[host] = Object.assign({}, cur[host] || {}, msg.patch || {});
      chrome.storage.local.set({ [KEY_CAL]: cur }, () => {
        broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'cal' });
        sendResponse({ ok: true, calibration: cur });
      });
    });
    return true;
  }

  if (msg.type === 'OBD_START_QUEUE') {
    const rawQueue = Array.isArray(msg.queue) ? msg.queue.filter((x) => x && x.docNo) : [];
    const reprintMode = Boolean(msg.reprintMode);
    const startLoopIfEmpty = Boolean(msg.startLoopIfEmpty);
    chrome.storage.local.get([KEY_PRINTED, KEY_LAST_DOC, KEY_SETTINGS], (res) => {
      const printed = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
      const lastPrintedDoc = String(res[KEY_LAST_DOC] || '');
      const settings = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {});
      // Dedup within queue AND drop already printed / <= lastPrintedDoc unless explicit Reprint mode
      const seenNorms = new Set();
      const queue = [];
      for (let i = 0; i < rawQueue.length; i++) {
        const it = rawQueue[i];
        const n = normDoc(it.docNo);
        if (!n || seenNorms.has(n)) continue;
        if (!reprintMode && settings.skipAlreadyPrinted !== false && isDocBlockedByCutoff(printed, lastPrintedDoc, n)) continue;
        seenNorms.add(n);
        queue.push(it);
      }
      queue.sort((a, b) => compareDocs(a.docNo, b.docNo));
      if (queue.length === 0) {
        if (startLoopIfEmpty && settings.multiLoopEnabled && !reprintMode) {
          const watchSess = Object.assign(defaultSession(), {
            running: true,
            phase: 'LOOP_WAIT',
            runId: makeRunId(),
            loopCount: 1,
            sourceTabId: senderTabId || msg.tabId || null,
            lastActionTs: Date.now(),
          });
          scheduleNextLoopCycle(watchSess, settings, 0, lastPrintedDoc, '0 pending right now — Multi Loop watching');
          sendResponse({ ok: true, watchingLoop: true });
          return;
        }
        sendResponse({ ok: false, error: 'Sabhi Delivery Notes pehle se Printed hain (ya queue khali hai).' });
        return;
      }
      const first = queue[0];
      const runId = makeRunId();
      const nextSess = {
        running: true,
        stopAfterCurrent: false,
        phase: 'CLICKING_DISPLAY',
        runId,
        docSeq: 1,
        loopCount: 1,
        sourceTabId: senderTabId || msg.tabId || null,
        printTabId: null,
        queue,
        idx: 0,
        currentDoc: String(first.docNo || '').trim(),
        currentMeta: first,
        lastActionTs: Date.now(),
        lastError: '',
        retryCount: 0,
        sessionPrintedCount: 0,
        reprintMode,
      };
      clearTimers();
      chrome.storage.local.set({ [KEY_SESSION]: nextSess, [KEY_INTERRUPTED]: null }, () => {
        broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'started', note: 'Starting ' + first.docNo + ' (' + queue.length + ' pending)' });
        dispatchRunCurrentDoc(nextSess);
        sendResponse({ ok: true, session: nextSess });
      });
    });
    return true;
  }

  if (msg.type === 'OBD_CONTINUE_LOOP_QUEUE') {
    const rawQueue = Array.isArray(msg.queue) ? msg.queue.filter((x) => x && x.docNo) : [];
    chrome.storage.local.get([KEY_SESSION, KEY_PRINTED, KEY_LAST_DOC, KEY_SETTINGS], (res) => {
      const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
      const settings = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {});
      const printed = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
      const lastPrintedDoc = String(res[KEY_LAST_DOC] || '');
      if (!sess.running || (msg.runId && msg.runId !== sess.runId) || !settings.multiLoopEnabled) {
        sendResponse({ ok: false });
        return;
      }
      const seenNorms = new Set();
      const queue = [];
      for (let i = 0; i < rawQueue.length; i++) {
        const it = rawQueue[i];
        const n = normDoc(it.docNo);
        if (!n || seenNorms.has(n)) continue;
        if (settings.skipAlreadyPrinted !== false && isDocBlockedByCutoff(printed, lastPrintedDoc, n)) continue;
        seenNorms.add(n);
        queue.push(it);
      }
      queue.sort((a, b) => compareDocs(a.docNo, b.docNo));
      if (queue.length === 0) {
        scheduleNextLoopCycle(sess, settings, Number(sess.sessionPrintedCount) || 0, lastPrintedDoc, 'No new Delivery Notes');
        sendResponse({ ok: true, empty: true });
        return;
      }
      const first = queue[0];
      const nextSeq = (Number(sess.docSeq) || 0) + 1;
      const nextSess = Object.assign({}, sess, {
        running: true,
        stopAfterCurrent: false,
        phase: 'CLICKING_DISPLAY',
        docSeq: nextSeq,
        queue,
        idx: 0,
        currentDoc: String(first.docNo || '').trim(),
        currentMeta: first,
        printTabId: null,
        retryCount: 0,
        lastError: '',
        lastActionTs: Date.now(),
      });
      clearTimers();
      chrome.storage.local.set({ [KEY_SESSION]: nextSess, [KEY_INFLIGHT]: null }, () => {
        broadcastAll({
          type: 'OBD_STATE_CHANGED',
          reason: 'loop_batch_started',
          note: '🔁 Loop #' + (sess.loopCount || 1) + ': Found ' + queue.length + ' new Delivery Note(s), printing ' + first.docNo + '...',
        });
        dispatchRunCurrentDoc(nextSess);
        sendResponse({ ok: true, count: queue.length });
      });
    });
    return true;
  }

  if (msg.type === 'OBD_OPENED_PDF_TAB') {
    chrome.storage.local.get([KEY_SESSION, KEY_SETTINGS], (res) => {
      const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
      const settings = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {});
      if (!sess.running || settings.handleMode !== 'open_download') {
        sendResponse({ ok: false });
        return;
      }
      const docNo = String(sess.currentDoc || '').trim();
      if (!docNo) { sendResponse({ ok: false }); return; }
      markDocPrintedInternal(docNo, sess.currentMeta, (upd) => {
        const lastDoc = (upd && upd.lastPrintedDoc) || docNo;
        if (settings.confirmMode === 'manual') {
          const sNext = Object.assign({}, sess, { phase: 'WAIT_MANUAL_CONFIRM', lastActionTs: Date.now() });
          chrome.storage.local.set({ [KEY_SESSION]: sNext }, () => {
            broadcastAll({
              type: 'OBD_STATE_CHANGED',
              reason: 'wait_manual',
              lastPrintedDoc: lastDoc,
              note: 'Opened PDF tab for ' + docNo + ' — Last=' + lastDoc + ', print check karke Alt+N dabayein!',
            });
          });
          sendResponse({ ok: true, waitingManual: true });
          return;
        }
        const waitSec = Math.max(1, Number(settings.autoReturnSec) || 2);
        broadcastAll({
          type: 'OBD_STATE_CHANGED',
          reason: 'opened_pdf_tab',
          lastPrintedDoc: lastDoc,
          note: '✓ Opened PDF ' + docNo + ' (Last=' + lastDoc + ') — next in ' + waitSec + 's',
        });
        clearTimers();
        autoAdvanceTimer = setTimeout(() => {
          advanceToNextDoc(true, 'Opened & marked printed: ' + docNo);
        }, waitSec * 1000);
        sendResponse({ ok: true, lastPrintedDoc: lastDoc });
      });
    });
    return true;
  }

  if (msg.type === 'OBD_STOP_AFTER_CURRENT') {
    chrome.storage.local.get([KEY_SESSION], (res) => {
      const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
      if (!sess.running) { sendResponse({ ok: false }); return; }
      const nextFlag = msg.enable === undefined ? !Boolean(sess.stopAfterCurrent) : Boolean(msg.enable);
      sess.stopAfterCurrent = nextFlag;
      chrome.storage.local.set({ [KEY_SESSION]: sess }, () => {
        broadcastAll({
          type: 'OBD_STATE_CHANGED',
          reason: 'stop_after_current',
          note: nextFlag ? ('⏹ Will pause safely after ' + (sess.currentDoc || 'current print') + ' finishes') : 'Resumed continuous loop',
        });
        sendResponse({ ok: true, stopAfterCurrent: nextFlag });
      });
    });
    return true;
  }

  if (msg.type === 'OBD_UPDATE_INFLIGHT_PHASE') {
    chrome.storage.local.get([KEY_INFLIGHT, KEY_SESSION], (res) => {
      const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
      const inf = res[KEY_INFLIGHT] || {};
      if (!sess.running || (msg.runId && msg.runId !== sess.runId)) {
        sendResponse({ ok: false });
        return;
      }
      const nextInf = Object.assign({}, inf, {
        docNo: msg.docNo || sess.currentDoc,
        norm: normDoc(msg.docNo || sess.currentDoc),
        runId: sess.runId,
        docSeq: sess.docSeq,
        phase: msg.phase || 'SPOOLED',
        ts: Date.now(),
      });
      sess.phase = msg.phase === 'SPOOLED' ? 'PRINTING' : (msg.phase || sess.phase);
      sess.lastActionTs = Date.now();
      chrome.storage.local.set({ [KEY_INFLIGHT]: nextInf, [KEY_SESSION]: sess }, () => {
        broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'phase_update' });
        sendResponse({ ok: true });
      });
    });
    return true;
  }

  if (msg.type === 'OBD_RESOLVE_INTERRUPTED') {
    // action: 'printed_next' (paper DID print before powercut) | 'reprint' (paper did NOT print)
    chrome.storage.local.get([KEY_INTERRUPTED, KEY_PRINTED, KEY_FAILED, KEY_SETTINGS], (res) => {
      const intr = res[KEY_INTERRUPTED] || null;
      const printed = Array.isArray(res[KEY_PRINTED]) ? res[KEY_PRINTED] : [];
      const settings = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {});
      if (!intr || !intr.docNo) { sendResponse({ ok: false }); return; }
      const rem = Array.isArray(intr.remainingQueue) ? intr.remainingQueue : [];

      const launchQueue = (items, printedList) => {
        const clean = [];
        const seen = new Set();
        for (let i = 0; i < items.length; i++) {
          const it = items[i];
          const n = normDoc(it && it.docNo);
          if (!n || seen.has(n) || isNormInHistory(printedList, n)) continue;
          seen.add(n);
          clean.push(it);
        }
        if (clean.length === 0) {
          chrome.storage.local.set({ [KEY_INTERRUPTED]: null }, () => {
            broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'intr_resolved_empty', note: '✓ Recovery resolved — aur koi pending print nahi hai.' });
            sendResponse({ ok: true, empty: true });
          });
          return;
        }
        const first = clean[0];
        const nextSess = {
          running: true,
          stopAfterCurrent: false,
          phase: 'CLICKING_DISPLAY',
          runId: makeRunId(),
          docSeq: 1,
          sourceTabId: senderTabId || msg.tabId || null,
          printTabId: null,
          queue: clean,
          idx: 0,
          currentDoc: String(first.docNo || '').trim(),
          currentMeta: first,
          lastActionTs: Date.now(),
          lastError: '',
          retryCount: 0,
          sessionPrintedCount: 0,
          reprintMode: false,
        };
        clearTimers();
        chrome.storage.local.set({ [KEY_SESSION]: nextSess, [KEY_INTERRUPTED]: null }, () => {
          broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'intr_resumed', note: 'Resumed safely with ' + clean.length + ' remaining Delivery Note(s).' });
          if (msg.startNow !== false && nextSess.sourceTabId && settings) {
            dispatchRunCurrentDoc(nextSess);
          }
          sendResponse({ ok: true, count: clean.length });
        });
      };

      if (msg.resolution === 'printed_next') {
        markDocPrintedInternal(intr.docNo, intr.meta || null, (upd) => {
          const nextPrinted = (upd && upd.printedHistory) || printed;
          launchQueue(rem, nextPrinted);
        });
      } else {
        const docItem = intr.meta && intr.meta.docNo ? intr.meta : { docNo: intr.docNo, norm: normDoc(intr.docNo), status: 'Completed' };
        launchQueue([docItem].concat(rem), printed);
      }
    });
    return true;
  }

  if (msg.type === 'OBD_STOP') {
    stopSessionInternal(msg.reason || 'Stopped by user', Boolean(msg.markInterrupted));
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'OBD_CANCEL_DOWNLOAD') {
    const did = Number(msg.downloadId);
    if (did && chrome.downloads) {
      delete pendingDownloads[did];
      try {
        chrome.downloads.cancel(did, () => {
          try {
            if (chrome.downloads.removeFile) {
              chrome.downloads.removeFile(did, () => {
                try { if (chrome.downloads.erase) chrome.downloads.erase({ id: did }); } catch (e) {}
              });
            } else if (chrome.downloads.erase) {
              chrome.downloads.erase({ id: did });
            }
          } catch (e) {
            try { if (chrome.downloads.erase) chrome.downloads.erase({ id: did }); } catch (e2) {}
          }
        });
      } catch (e) {}
    }
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'OBD_RESUME_DOWNLOAD') {
    const did = Number(msg.downloadId);
    if (did && chrome.downloads && chrome.downloads.resume) {
      if (pendingDownloads[did]) pendingDownloads[did].mode = 'open_download';
      try { chrome.downloads.resume(did, () => {}); } catch (e) {}
    }
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'OBD_DOC_PRINT_DONE') {
    chrome.storage.local.get([KEY_SESSION, KEY_SETTINGS], (res) => {
      const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
      const settings = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {});
      const docNo = String(msg.docNo || sess.currentDoc || '').trim();
      if (!docNo) { sendResponse({ ok: false }); return; }
      // Strict stale-token guard: ignore late callbacks from an older runId / docSeq / wrong docNo!
      if (sess.running && msg.runId && msg.runId !== sess.runId) {
        sendResponse({ ok: false, stale: true });
        return;
      }
      if (sess.running && msg.docSeq && Number(msg.docSeq) !== Number(sess.docSeq)) {
        sendResponse({ ok: false, stale: true });
        return;
      }
      if (sess.running && sess.currentDoc && normDoc(docNo) !== normDoc(sess.currentDoc)) {
        sendResponse({ ok: false, mismatch: true });
        return;
      }
      // Manual confirm mode: if this came from automatic iframe print (not operator Alt+N/button), wait for operator sheet check!
      if (sess.running && !msg.manualConfirm && settings.confirmMode === 'manual') {
        const sWait = Object.assign({}, sess, { phase: 'WAIT_MANUAL_CONFIRM', lastActionTs: Date.now() });
        chrome.storage.local.set({ [KEY_SESSION]: sWait }, () => {
          broadcastAll({
            type: 'OBD_STATE_CHANGED',
            reason: 'wait_manual',
            note: 'Spool sent for ' + docNo + ' — paper bahar aane par Alt+N (ya "✓ Mark Current") dabayein.',
          });
          sendResponse({ ok: true, waitingManual: true });
        });
        return;
      }
      markDocPrintedInternal(docNo, sess.currentMeta, (updated) => {
        const lastDoc = (updated && updated.lastPrintedDoc) || docNo;
        if (sess.running) {
          advanceToNextDoc(true, '✓ Printed: ' + docNo + ' (Last=' + lastDoc + ')');
        } else {
          broadcastAll({
            type: 'OBD_STATE_CHANGED',
            reason: 'manual_printed',
            lastPrintedDoc: lastDoc,
            note: '✓ Marked Printed: ' + docNo + ' · Last Updated: ' + lastDoc,
          });
        }
        sendResponse({ ok: true, updated });
      });
    });
    return true;
  }

  if (msg.type === 'OBD_DOC_FAILED') {
    chrome.storage.local.get([KEY_SESSION, KEY_SETTINGS], (res) => {
      const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
      const settings = Object.assign(defaultSettings(), res[KEY_SETTINGS] || {});
      const docNo = String(msg.docNo || sess.currentDoc || '').trim();
      if (sess.running && msg.runId && msg.runId !== sess.runId) {
        sendResponse({ ok: false, stale: true });
        return;
      }
      if (sess.running && msg.docSeq && Number(msg.docSeq) !== Number(sess.docSeq)) {
        sendResponse({ ok: false, stale: true });
        return;
      }
      recordFailedDoc(docNo, msg.reason || 'Failed', sess.currentMeta, () => {
        if (sess.running) {
          const shouldPause = msg.stopOnError !== undefined ? Boolean(msg.stopOnError) : (settings.stopOnError !== false);
          if (shouldPause) {
            stopSessionInternal('Paused on ' + docNo + ': ' + (msg.reason || 'Failed'), true);
          } else {
            advanceToNextDoc(false, 'Skipped failed: ' + docNo);
          }
        } else {
          broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'failed_recorded' });
        }
        sendResponse({ ok: true });
      });
    });
    return true;
  }

  if (msg.type === 'OBD_MARK_MANUAL_PRINTED') {
    markDocPrintedInternal(msg.docNo, msg.meta || null, (updated) => {
      const lastDoc = (updated && updated.lastPrintedDoc) || String(msg.docNo || '');
      broadcastAll({
        type: 'OBD_STATE_CHANGED',
        reason: 'manual_mark',
        lastPrintedDoc: lastDoc,
        note: '✓ Marked Printed: ' + String(msg.docNo || '') + ' · Last: ' + lastDoc,
      });
      sendResponse({ ok: true, updated });
    });
    return true;
  }

  if (msg.type === 'OBD_SET_LAST_DOC') {
    const val = String(msg.docNo || '').trim().toUpperCase();
    chrome.storage.local.set({ [KEY_LAST_DOC]: val }, () => {
      broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'set_last', lastPrintedDoc: val, note: '✓ Last Printed set to ' + (val || 'None') });
      sendResponse({ ok: true, lastPrintedDoc: val });
    });
    return true;
  }

  if (msg.type === 'OBD_CLAIM_PRINT') {
    chrome.storage.local.get([KEY_SESSION], (res) => {
      const sess = Object.assign(defaultSession(), res[KEY_SESSION] || {});
      if (!sess.running) { sendResponse({ ok: false, reason: 'not_running' }); return; }
      const runId = String(msg.runId || sess.runId || '');
      const docSeq = Number(msg.docSeq || sess.docSeq || 0);
      const docNo = String(msg.docNo || sess.currentDoc || '').trim();
      const url = String(msg.url || '').trim();
      const fname = String(msg.filename || '').trim();
      if (runId !== sess.runId || docSeq !== Number(sess.docSeq)) {
        sendResponse({ ok: false, reason: 'stale_token' });
        return;
      }
      const key = runId + ':' + docSeq;
      if (claimedPrintTokens[key]) {
        sendResponse({ ok: false, reason: 'already_claimed' });
        return;
      }
      const fileDoc = extractPnlFromString(fname);
      if (fileDoc && normDoc(fileDoc) !== normDoc(docNo)) {
        sendResponse({ ok: false, reason: 'filename_mismatch', fileDoc });
        return;
      }
      // Block exact same HTTP(S) PDF URL being reused across two different PNL numbers
      if (/^https?:/i.test(url)) {
        const myNorm = normDoc(docNo);
        const dupEntry = Object.entries(lastHttpUrlByNorm).find((e) => e[0] !== myNorm && e[1] === url);
        if (dupEntry) {
          sendResponse({ ok: false, reason: 'duplicate_url_of_' + dupEntry[0] });
          return;
        }
        lastHttpUrlByNorm[myNorm] = url;
      }
      claimedPrintTokens[key] = { docNo, url, ts: Date.now() };
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'OBD_RELEASE_CLAIM') {
    const key = String(msg.runId || '') + ':' + Number(msg.docSeq || 0);
    delete claimedPrintTokens[key];
    if (msg.docNo) delete lastHttpUrlByNorm[normDoc(msg.docNo)];
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'OBD_CLEAR_HISTORY') {
    Object.keys(claimedPrintTokens).forEach((k) => delete claimedPrintTokens[k]);
    Object.keys(lastHttpUrlByNorm).forEach((k) => delete lastHttpUrlByNorm[k]);
    chrome.storage.local.set({ [KEY_LAST_DOC]: '', [KEY_PRINTED]: [], [KEY_FAILED]: [], [KEY_INTERRUPTED]: null, [KEY_INFLIGHT]: null }, () => {
      broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'cleared' });
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'OBD_DISMISS_INTERRUPTED') {
    chrome.storage.local.set({ [KEY_INTERRUPTED]: null }, () => {
      broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'dismiss_intr' });
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'OBD_REMOVE_FAILED') {
    const targetNorm = normDoc(msg.docNo);
    chrome.storage.local.get([KEY_FAILED], (res) => {
      const list = Array.isArray(res[KEY_FAILED]) ? res[KEY_FAILED] : [];
      const next = list.filter((x) => x && normDoc(x.docNo) !== targetNorm);
      chrome.storage.local.set({ [KEY_FAILED]: next }, () => {
        broadcastAll({ type: 'OBD_STATE_CHANGED', reason: 'removed_failed' });
        sendResponse({ ok: true });
      });
    });
    return true;
  }

  return false;
});
`;

/* ---- POPUP HTML / CSS / JS ---- */
const EXT_OBD_POPUP_HTML = `<!doctype html>
<html>
<head>
  <meta charset="utf-8" />
  <link rel="stylesheet" href="popup.css" />
</head>
<body>
  <div class="card">
    <div class="hdr">
      <div class="title">Delivery Note Print Bot</div>
      <div class="ver">v1.7</div>
    </div>
    <div class="meta">SAP Manage Output Items for Deliveries</div>
    <div class="stat">
      <div><span>Last Printed:</span> <strong id="lastDoc">—</strong></div>
      <div><span>Printed Saved:</span> <strong id="printedCnt">0</strong></div>
      <div><span>Failed / Pending:</span> <strong id="failedCnt">0</strong></div>
    </div>
    <button id="toggleHudBtn" class="btn primary">Open / Hide Bot Panel (Alt+Shift+D)</button>
    <button id="stopBtn" class="btn danger">Emergency Stop</button>
    <div id="msg" class="msg"></div>
  </div>
  <script src="popup.js"></script>
</body>
</html>`;

const EXT_OBD_POPUP_CSS = `body {
  margin: 0; padding: 10px; width: 260px;
  font-family: system-ui, -apple-system, Segoe UI, sans-serif;
  background: #f8fafc; color: #0f172a;
}
.card {
  background: #fff; border: 1px solid #cbd5e1; border-radius: 10px; padding: 10px;
  display: flex; flex-direction: column; gap: 8px;
}
.hdr { display: flex; align-items: center; justify-content: space-between; }
.title { font-size: 13px; font-weight: 800; color: #9a3412; }
.ver { font-size: 10px; font-weight: 800; background: #ffedd5; color: #9a3412; padding: 2px 6px; border-radius: 999px; }
.meta { font-size: 10.5px; color: #64748b; margin-top: -4px; }
.stat {
  background: #fff7ed; border: 1px solid #fed7aa; border-radius: 8px; padding: 7px 8px;
  font-size: 11px; display: flex; flex-direction: column; gap: 3px;
}
.stat span { color: #64748b; }
.btn {
  border: 0; border-radius: 7px; padding: 8px; font-size: 11.5px; font-weight: 700; cursor: pointer;
}
.primary { background: #c2410c; color: #fff; }
.primary:hover { background: #9a3412; }
.danger { background: #fee2e2; color: #991b1b; }
.msg { font-size: 10.5px; color: #334155; min-height: 14px; }`;

const EXT_OBD_POPUP_JS = `function send(msg) {
  return new Promise((resolve) => {
    try {
      chrome.runtime.sendMessage(msg, (r) => resolve(r || null));
    } catch (e) { resolve(null); }
  });
}
async function refresh() {
  const tabs = await new Promise((r) => chrome.tabs.query({ active: true, currentWindow: true }, r));
  const tid = tabs && tabs[0] ? tabs[0].id : null;
  const st = await send({ type: 'OBD_GET_STATE', tabId: tid });
  if (!st) return;
  document.getElementById('lastDoc').textContent = st.lastPrintedDoc || 'None';
  document.getElementById('printedCnt').textContent = String((st.printedHistory || []).length);
  document.getElementById('failedCnt').textContent = String((st.failedDocs || []).length);
  const btn = document.getElementById('toggleHudBtn');
  btn.textContent = st.hudOpen ? 'Hide Bot Panel (Alt+Shift+D)' : 'Open Bot Panel (Alt+Shift+D)';
}
document.getElementById('toggleHudBtn').addEventListener('click', async () => {
  const tabs = await new Promise((r) => chrome.tabs.query({ active: true, currentWindow: true }, r));
  const tid = tabs && tabs[0] ? tabs[0].id : null;
  if (!tid) return;
  const st = await send({ type: 'OBD_GET_STATE', tabId: tid });
  await send({ type: 'OBD_TOGGLE_HUD', tabId: tid, open: !(st && st.hudOpen) });
  window.close();
});
document.getElementById('stopBtn').addEventListener('click', async () => {
  await send({ type: 'OBD_STOP', reason: 'Stopped from popup' });
  document.getElementById('msg').textContent = 'Stopped.';
  refresh();
});
refresh();`;

/* ---- CONTENT SCRIPT (HUD + Sticky SAP Table Detector + %PDF- Verified Silent Print) ---- */
const EXT_OBD_CONTENT_JS = `// GaadiDispatch SAP Fiori Manage Output Items for Deliveries Print Bot v1.7
(function () {
  if (window.__gdObdPrintContentLoaded) return;
  window.__gdObdPrintContentLoaded = true;

  const IS_TOP = window === window.top;
  const HOST_KEY = window.location.host || 'default';
  let state = {
    lastPrintedDoc: '',
    printedHistory: [],
    failedDocs: [],
    interruptedInfo: null,
    inflightDoc: null,
    session: { running: false, stopAfterCurrent: false, phase: 'IDLE', runId: '', docSeq: 0, loopCount: 1, queue: [], idx: 0, currentDoc: '' },
    settings: { handleMode: 'silent', printMode: 'kiosk_auto', orientation: 'landscape', multiLoopEnabled: false, multiLoopSec: 10, confirmMode: 'auto', spoolerCooldownSec: 1.5, autoPrintDelaySec: 1.5, autoReturnSec: 2, copies: 1, skipAlreadyPrinted: true, onlyCompletedStatus: true, requireVehicleNo: true, stopOnError: true, downloadWaitTimeoutSec: 20, migratedFastAutoV16: true },
    calibration: {},
    hudOpen: false,
  };
  let hudEl = null;
  let ui = null;
  let miniMode = false;
  let pickMode = '';
  let scannedRows = [];
  let waitPdfTimer = null;
  let printWatchdogTimer = null;
  let printActiveIframe = null;
  let activePrintWaitCancelFn = null;
  let activePdfCapturedToken = '';
  let clickedDisplayToken = '';
  let lastObservedPrintedDoc = '';
  const printedRunDocTokens = new Set(); // Extra local guard against double print in same run
  let lastStatusText = 'Ready — Manage Output Items for Deliveries me Go + Scan dabayein.';

  function send(msg) {
    return new Promise((resolve) => {
      try {
        chrome.runtime.sendMessage(msg, (r) => resolve(r || null));
      } catch (e) { resolve(null); }
    });
  }

  function delay(ms) {
    return new Promise((resolve) => setTimeout(resolve, ms));
  }

  function normDoc(raw) {
    const s = String(raw || '').trim().toUpperCase().replace(/\\s+/g, '');
    const m = s.match(/^([A-Z]{0,6})(\\d+)$/);
    if (!m) return s;
    return (m[1] || '') + ((m[2] || '').replace(/^0+/, '') || '0');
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

  function currentDocToken() {
    const sess = state.session || {};
    if (!sess.running || !sess.currentDoc) return '';
    return String(sess.runId || 'r') + ':' + String(sess.docSeq || 0) + ':' + normDoc(sess.currentDoc);
  }

  function syncPageOrientationStyle() {
    if (!IS_TOP) return;
    try {
      const orient = (state.settings && state.settings.orientation) === 'portrait' ? 'portrait' : 'landscape';
      let stEl = document.getElementById('gd-obd-page-orient');
      if (!stEl) {
        stEl = document.createElement('style');
        stEl.id = 'gd-obd-page-orient';
        (document.head || document.documentElement).appendChild(stEl);
      }
      stEl.textContent = '@media print { @page { size: A4 ' + orient + '; margin: 4mm; } }';
    } catch (e) {}
  }

  function syncHookFlags() {
    try {
      const running = Boolean(state.session && state.session.running);
      document.documentElement.setAttribute('data-gd-obd-print-active', running ? '1' : '0');
      document.documentElement.setAttribute('data-gd-obd-print-mode', (state.settings && state.settings.handleMode) === 'open_download' ? 'open_download' : 'silent');
      document.documentElement.setAttribute('data-gd-obd-doc-token', currentDocToken());
      syncPageOrientationStyle();
    } catch (e) {}
  }

  function setStatus(txt) {
    lastStatusText = String(txt || '');
    if (ui && ui.status) ui.status.textContent = lastStatusText;
  }

  function el(tag, style, text) {
    const node = document.createElement(tag);
    if (style) node.style.cssText = style;
    if (text !== undefined && text !== null) node.textContent = String(text);
    return node;
  }

  function makeBtn(label, bg, color, onClick, extraStyle) {
    const b = el('button', 'border:1px solid rgba(15,23,42,0.14);border-radius:6px;padding:5px 8px;font-size:10.5px;font-weight:700;cursor:pointer;background:' + bg + ';color:' + color + ';' + (extraStyle || ''), label);
    b.type = 'button';
    b.addEventListener('click', (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      onClick();
    });
    return b;
  }

  function isVisible(node) {
    if (!node || !node.getBoundingClientRect) return false;
    const r = node.getBoundingClientRect();
    if (r.width <= 0 || r.height <= 0) return false;
    const st = window.getComputedStyle(node);
    return st.display !== 'none' && st.visibility !== 'hidden' && st.opacity !== '0';
  }

  function sapClick(target) {
    if (!target) return false;
    try { target.scrollIntoView({ block: 'center', inline: 'nearest' }); } catch (e) {}
    const r = target.getBoundingClientRect();
    const cx = r.left + r.width / 2;
    const cy = r.top + r.height / 2;
    const opts = { bubbles: true, cancelable: true, view: window, clientX: cx, clientY: cy, button: 0 };
    try {
      target.dispatchEvent(new PointerEvent('pointerdown', opts));
      target.dispatchEvent(new MouseEvent('mousedown', opts));
      target.dispatchEvent(new PointerEvent('pointerup', opts));
      target.dispatchEvent(new MouseEvent('mouseup', opts));
    } catch (e) {}
    try { target.click(); } catch (e) {}
    return true;
  }

  function getCal() {
    return (state.calibration && state.calibration[HOST_KEY]) || {};
  }

  function parseDocParts(raw) {
    const s = String(raw || '').trim().toUpperCase().replace(/\\s+/g, '');
    if (!s) return null;
    const m = s.match(/^([A-Z]{0,6})(\\d+)$/);
    if (!m) return { raw: s, norm: s, prefix: s, numStr: '' };
    const prefix = m[1] || '';
    const numStr = (m[2] || '').replace(/^0+/, '') || '0';
    return { raw: s, norm: prefix + numStr, prefix, numStr };
  }

  function compareDocs(a, b) {
    const pa = parseDocParts(a);
    const pb = parseDocParts(b);
    if (!pa && !pb) return 0;
    if (!pa) return -1;
    if (!pb) return 1;
    if (pa.prefix === pb.prefix && pa.numStr && pb.numStr) {
      try {
        const ba = BigInt(pa.numStr);
        const bb = BigInt(pb.numStr);
        return ba < bb ? -1 : ba > bb ? 1 : 0;
      } catch (e) {
        return Number(pa.numStr) - Number(pb.numStr);
      }
    }
    return pa.norm.localeCompare(pb.norm);
  }

  function isDocAlreadyPrinted(docNo) {
    const p = parseDocParts(docNo);
    if (!p) return false;
    const hist = Array.isArray(state.printedHistory) ? state.printedHistory : [];
    if (hist.some((x) => x && normDoc(x.docNo) === p.norm)) return true;
    const lp = parseDocParts(state.lastPrintedDoc);
    if (!lp) return false;
    if (p.prefix === lp.prefix && p.numStr && lp.numStr) {
      return compareDocs(p.norm, lp.norm) <= 0;
    }
    return p.norm === lp.norm;
  }

  /* ---- Real-Time SAP UI5 Net Speed Sync Barrier ---- */
  function isSapBusyOverlayVisible() {
    const busyEls = document.querySelectorAll('.sapMBusyDialog, .sapUiLocalBusyIndicatorAnimation, .sapUiBusy, #sap-ui-blocklayer-popup, .sapMDialogBlockLayer, [aria-busy="true"]');
    for (let i = 0; i < busyEls.length; i++) {
      const b = busyEls[i];
      if (hudEl && hudEl.contains(b)) continue;
      if (!isVisible(b)) continue;
      if (b.classList && (b.classList.contains('sapMBusyDialog') || b.classList.contains('sapMDialogBlockLayer'))) return true;
      const r = b.getBoundingClientRect();
      if (r.width >= 24 || r.height >= 24) return true;
    }
    return false;
  }

  async function waitForSapSettled(maxWaitMs, statusPrefix) {
    const start = Date.now();
    const limit = Math.max(2000, maxWaitMs || 15000);
    // Fast path: if SAP isn't busy right now, settle almost immediately (like Bill Print Bot!)
    if (!isSapBusyOverlayVisible()) {
      await delay(140);
      if (!isSapBusyOverlayVisible()) return true;
    }
    let quietCount = 0;
    while (Date.now() - start < limit) {
      if (isSapBusyOverlayVisible()) {
        quietCount = 0;
        if (statusPrefix) setStatus(statusPrefix + ' SAP loading...');
      } else {
        quietCount += 1;
        if (quietCount >= 2) return true;
      }
      await delay(180);
    }
    return !isSapBusyOverlayVisible();
  }

  /* ---- SAP "Manage Output Items for Deliveries" Table & Sticky-Header Column Detector ---- */
  function findGoButton() {
    const cal = getCal();
    if (cal.goSel) {
      const c = document.querySelector(cal.goSel);
      if (c && isVisible(c)) return c;
    }
    const btns = document.querySelectorAll('button, [role="button"], .sapMBtn');
    for (let i = 0; i < btns.length; i++) {
      const b = btns[i];
      if (!isVisible(b) || (hudEl && hudEl.contains(b))) continue;
      const t = String(b.textContent || '').trim();
      const id = String(b.id || '').toLowerCase();
      if (/^go$/i.test(t) || id.endsWith('btnsearch') || id.endsWith('-go')) return b;
    }
    return null;
  }

  function findDocumentColInfo(tblEl) {
    const info = { delivIdx: -1, delivRect: null, docIdx: -1, logIdx: -1, docRect: null, logRect: null, vehIdx: -1, vehRect: null };
    if (!tblEl) return info;

    function scanHeaders(list, recordIdx) {
      for (let i = 0; i < list.length; i++) {
        const cell = list[i];
        if (!isVisible(cell)) continue;
        const t = String(cell.textContent || '').replace(/\\s+/g, ' ').trim().toLowerCase();
        if (info.delivIdx < 0 && (/^delivery\\s*d|^outbound\\s*del|^delivery\\b/.test(t)) && !/date/.test(t)) {
          if (recordIdx) info.delivIdx = i;
          info.delivRect = cell.getBoundingClientRect();
        }
        if (info.docIdx < 0 && /^document\\b/.test(t) && !/delivery\\s*d|document\\s*date/.test(t)) {
          if (recordIdx) info.docIdx = i;
          info.docRect = cell.getBoundingClientRect();
        }
        if (info.logIdx < 0 && /^log\\b/.test(t)) {
          if (recordIdx) info.logIdx = i;
          info.logRect = cell.getBoundingClientRect();
        }
        if (info.vehIdx < 0 && /^(?:veh(?:icle)?\\s*(?:no\\.?|num(?:ber)?|id)?|veh\\.?\\s*no\\.?|registration\\s*(?:no\\.?|number)?|truck\\s*(?:no\\.?|number)?|lorry\\s*(?:no\\.?|number)?|trailer(?:\\s*(?:no\\.?|id))?|means\\s*of\\s*trans(?:port)?\\.?\\s*id)$/.test(t)) {
          if (recordIdx) info.vehIdx = i;
          info.vehRect = cell.getBoundingClientRect();
        }
      }
    }

    // 1. Try headers directly inside tblEl
    scanHeaders(tblEl.querySelectorAll('thead th, tr th, [role="columnheader"]'), true);

    // 2. Fallback for split-header SAPUI5 tables (sap.ui.table.Table puts header in a sibling table!)
    if (!info.docRect || !info.delivRect) {
      const scopeRoot = tblEl.closest('.sapUiTable, .sapMList, [role="application"], section, main') || document;
      scanHeaders(scopeRoot.querySelectorAll('[role="columnheader"], thead th'), false);
    }
    return info;
  }

  function extractVehicleNoFromRow(tr, colInfo) {
    if (!tr || !colInfo || (colInfo.vehIdx < 0 && !colInfo.vehRect)) return '';
    const cells = tr.querySelectorAll(':scope > td, :scope > [role="gridcell"]');
    const allCells = cells.length > 0 ? cells : tr.querySelectorAll('td, [role="gridcell"]');
    if (colInfo.vehIdx >= 0 && allCells[colInfo.vehIdx]) {
      return String(allCells[colInfo.vehIdx].textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
    }
    if (colInfo.vehRect) {
      for (let i = 0; i < allCells.length; i++) {
        const c = allCells[i];
        if (!isVisible(c) || !c.getBoundingClientRect) continue;
        if (inRectBandX(c.getBoundingClientRect(), colInfo.vehRect)) {
          return String(c.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
        }
      }
    }
    return '';
  }

  function cleanExactDocCandidate(raw) {
    const s = String(raw || '').replace(/\\u00a0/g, ' ').trim().toUpperCase();
    // STRICT standalone match: prevents concatenating adjacent table cells (PNL8127005 + 1 + 23 -> PNL8127005123!)
    const m = s.match(/^([A-Z]{2,5}\\d{5,10})$/);
    return m ? m[1] : '';
  }

  function extractDocNoFromRow(tr, colInfo) {
    if (!tr) return '';
    // 1. Strict Delivery Document column cell lookup (e.g. "Delivery D...")
    if (colInfo && colInfo.delivIdx >= 0) {
      const cells = tr.querySelectorAll(':scope > td, :scope > [role="gridcell"]');
      const cell = cells[colInfo.delivIdx] || tr.querySelectorAll('td, [role="gridcell"]')[colInfo.delivIdx];
      if (cell) {
        const directLink = cell.querySelector('a, [role="link"], span, bdi');
        const d1 = directLink ? cleanExactDocCandidate(directLink.textContent) : '';
        if (d1) return d1;
        const d2 = cleanExactDocCandidate(cell.textContent);
        if (d2) return d2;
      }
    }
    // 2. Check each individual <a> / [role="link"] / <td> / <span> separately (NEVER tr.textContent!)
    const leaves = tr.querySelectorAll('a, [role="link"], td, [role="gridcell"], span, bdi');
    for (let i = 0; i < leaves.length; i++) {
      const elNode = leaves[i];
      if (!isVisible(elNode) || (hudEl && hudEl.contains(elNode))) continue;
      if (colInfo && colInfo.delivRect && elNode.getBoundingClientRect) {
        if (!inRectBandX(elNode.getBoundingClientRect(), colInfo.delivRect)) continue;
      }
      const d = cleanExactDocCandidate(elNode.textContent);
      if (d) return d;
    }
    // 3. Final cell-by-cell standalone pass (no X-band constraint)
    for (let i = 0; i < leaves.length; i++) {
      const d = cleanExactDocCandidate(leaves[i].textContent);
      if (d) return d;
    }
    return '';
  }

  function countUniqueDocsInRow(tr) {
    const foundSet = new Set();
    const cells = tr.querySelectorAll('a, [role="link"], td, [role="gridcell"]');
    for (let i = 0; i < cells.length; i++) {
      const d = cleanExactDocCandidate(cells[i].textContent);
      if (d) foundSet.add(normDoc(d));
    }
    return foundSet.size;
  }

  function getRowTextSpaced(tr) {
    const cells = tr.querySelectorAll('td, [role="gridcell"]');
    if (cells.length === 0) return String(tr.textContent || '').replace(/\\s+/g, ' ').trim();
    const parts = [];
    for (let i = 0; i < cells.length; i++) {
      const t = String(cells[i].textContent || '').replace(/\\s+/g, ' ').trim();
      if (t) parts.push(t);
    }
    return parts.join(' | ');
  }

  function looksLikeLogLink(node) {
    const id = String(node.id || '').toLowerCase();
    const aria = String(node.getAttribute ? (node.getAttribute('aria-label') || node.getAttribute('title') || '') : '').toLowerCase();
    return /log/i.test(id) || /display\\s*log|output\\s*log/i.test(aria);
  }

  function inRectBandX(elRect, hdrRect) {
    if (!elRect || !hdrRect || hdrRect.width <= 0) return false;
    const cx = elRect.left + elRect.width / 2;
    return cx >= (hdrRect.left - 8) && cx <= (hdrRect.right + 8);
  }

  function findDisplayLinkInRow(tr, docColInfo) {
    if (!tr) return null;
    // 1. Strict header cell index match ONLY on "Document" column — NEVER "Log"!
    if (docColInfo && docColInfo.docIdx >= 0) {
      const cells = tr.querySelectorAll(':scope > td, :scope > [role="gridcell"]');
      const cell = cells[docColInfo.docIdx] || tr.querySelectorAll('td, [role="gridcell"]')[docColInfo.docIdx];
      if (cell) {
        const inner = cell.querySelector('a, button, [role="link"], [role="button"], .sapMLnk');
        if (inner && isVisible(inner) && !looksLikeLogLink(inner) && /^display$/i.test(String(inner.textContent || '').trim())) {
          return inner;
        }
      }
    }

    // 2. Collect all visible "Display" links inside the row
    const candidates = Array.from(tr.querySelectorAll('a, button, [role="link"], [role="button"], .sapMLnk')).filter((node) => {
      if (!isVisible(node) || (hudEl && hudEl.contains(node))) return false;
      const t = String(node.textContent || '').trim();
      return /^display$/i.test(t) && !looksLikeLogLink(node);
    });
    if (candidates.length === 0) return null;

    // 3. Sticky-header X-coordinate band match (strictly under Document column, rejecting Log X band)
    if (docColInfo && docColInfo.docRect) {
      for (let i = 0; i < candidates.length; i++) {
        const cRect = candidates[i].getBoundingClientRect();
        if (docColInfo.logRect && inRectBandX(cRect, docColInfo.logRect)) continue;
        if (inRectBandX(cRect, docColInfo.docRect)) return candidates[i];
      }
    }

    // 4. Safe fallback: left-to-right FIRST Display link (rejecting anything inside Log column band)
    const filtered = candidates.filter((c) => {
      if (!docColInfo || !docColInfo.logRect) return true;
      return !inRectBandX(c.getBoundingClientRect(), docColInfo.logRect);
    });
    if (filtered.length === 0) return null;
    filtered.sort((a, b) => a.getBoundingClientRect().left - b.getBoundingClientRect().left);
    return filtered[0];
  }

  function scanDeliveryOutputTable() {
    const rows = [];
    const seen = new Set();
    const tables = document.querySelectorAll('table, [role="grid"], [role="treegrid"]');
    for (let ti = 0; ti < tables.length; ti++) {
      const tbl = tables[ti];
      if (hudEl && hudEl.contains(tbl)) continue;
      if (!isVisible(tbl)) continue;
      const docColInfo = findDocumentColInfo(tbl);
      const trs = tbl.querySelectorAll('tbody tr, [role="row"]');
      for (let ri = 0; ri < trs.length; ri++) {
        const tr = trs[ri];
        if (!isVisible(tr) || (hudEl && hudEl.contains(tr))) continue;
        if (tr.querySelector('th, [role="columnheader"]')) continue;
        // Skip wrapper/parent rows containing multiple Delivery Documents!
        if (countUniqueDocsInRow(tr) > 1) continue;
        const docNo = extractDocNoFromRow(tr, docColInfo);
        if (!docNo || seen.has(normDoc(docNo))) continue;
        const dispEl = findDisplayLinkInRow(tr, docColInfo);
        if (!dispEl) continue;
        const rowTxt = getRowTextSpaced(tr);
        const isCompleted = /completed/i.test(rowTxt);
        const dateM = rowTxt.match(/\\b(\\d{2}\\.\\d{2}\\.\\d{4})\\b/);
        const shipM = rowTxt.match(/([A-Za-z0-9\\s.,/-]+\\((?:DR|POS|AG)[A-Z0-9]+\\))/i);
        const hasVehicleCol = Boolean(docColInfo && (docColInfo.vehIdx >= 0 || docColInfo.vehRect));
        const vehicleNo = hasVehicleCol ? extractVehicleNoFromRow(tr, docColInfo) : '';
        seen.add(normDoc(docNo));
        rows.push({
          docNo,
          norm: normDoc(docNo),
          status: isCompleted ? 'Completed' : 'Other',
          plannedGiDate: dateM ? dateM[1] : '',
          shipTo: shipM ? shipM[1].trim() : '',
          hasVehicleCol,
          vehicleNo,
          alreadyPrinted: isDocAlreadyPrinted(docNo),
        });
      }
    }
    scannedRows = rows;
    return rows;
  }

  function parseMoreProgress(elNode) {
    if (!elNode) return null;
    const t = String(elNode.textContent || elNode.getAttribute('aria-label') || '').replace(/\\s+/g, ' ').trim();
    const m = t.match(/\\[?\\s*(\\d+)\\s*\\/\\s*(\\d+)\\s*\\]?/);
    if (m) return { loaded: Number(m[1]) || 0, total: Number(m[2]) || 0 };
    return null;
  }

  function findMoreButton() {
    const cands = document.querySelectorAll(
      '.sapMGrowingListTrigger, [id*="triggerList"], [id*="-trigger"], button, [role="button"], [role="listitem"]'
    );
    for (let i = 0; i < cands.length; i++) {
      const node = cands[i];
      if (!node || (hudEl && hudEl.contains(node)) || !isVisible(node)) continue;
      const txt = String(node.textContent || node.getAttribute('aria-label') || '').replace(/\\s+/g, ' ').trim();
      if (!txt || txt.length > 60) continue;
      if (/show\\s+more\\s+filter|more\\s+option|adapt\\s+filter|more\\s+info/i.test(txt)) continue;
      if (node.classList && node.classList.contains('sapMGrowingListTrigger')) return node;
      if (/^more(?:\\s*\\[?\\s*\\d+\\s*\\/\\s*\\d+\\s*\\]?)?$/i.test(txt) || /^load\\s*more\\b/i.test(txt)) {
        return node;
      }
    }
    return null;
  }

  function getOutputTableRoot() {
    const tables = document.querySelectorAll('table, [role="grid"], [role="treegrid"]');
    let best = null;
    let bestRows = 0;
    for (let ti = 0; ti < tables.length; ti++) {
      const tbl = tables[ti];
      if (hudEl && hudEl.contains(tbl)) continue;
      if (!isVisible(tbl)) continue;
      const cnt = tbl.querySelectorAll('tbody tr, [role="row"]').length;
      if (cnt > bestRows) {
        bestRows = cnt;
        best = tbl;
      }
    }
    return best;
  }

  function findOutputTableScrollContainer(tblEl) {
    const tbl = tblEl || getOutputTableRoot();
    if (!tbl) return null;
    // 1. Check dedicated SAP UI5 GridTable virtual scrollbar sibling (.sapUiTableVSb)
    const uiTblWrap = tbl.closest ? tbl.closest('.sapUiTable, [data-sap-ui-table]') : null;
    if (uiTblWrap) {
      const vsb = uiTblWrap.querySelector('.sapUiTableVSb, .sapUiTableVSbExternal');
      if (vsb && vsb.scrollHeight > vsb.clientHeight + 16 && vsb.clientHeight >= 60) {
        return vsb;
      }
    }
    // 2. Walk up ancestors for scrollable DynamicPage / sap.m.Table container
    let cur = tbl.parentElement;
    for (let step = 0; step < 14 && cur && cur !== document.body && cur !== document.documentElement; step++) {
      if (hudEl && hudEl.contains(cur)) break;
      try {
        const st = window.getComputedStyle(cur);
        const ovY = String(st.overflowY || '').toLowerCase();
        if ((ovY === 'auto' || ovY === 'scroll') && cur.scrollHeight > cur.clientHeight + 24 && cur.clientHeight >= 100) {
          return cur;
        }
      } catch (e) {}
      cur = cur.parentElement;
    }
    return null;
  }

  function mergeScannedDeliveryRows(byNorm, rowsList) {
    if (!Array.isArray(rowsList)) return 0;
    let added = 0;
    for (let i = 0; i < rowsList.length; i++) {
      const r = rowsList[i];
      if (!r || !r.norm) continue;
      if (!byNorm.has(r.norm)) added += 1;
      byNorm.set(r.norm, r);
    }
    return added;
  }

  let scanAllInProgress = false;
  async function scanAllDeliveryOutputRows(statusPrefix) {
    const initial = scanDeliveryOutputTable();
    if (scanAllInProgress) return initial;
    scanAllInProgress = true;
    const byNorm = new Map();
    mergeScannedDeliveryRows(byNorm, initial);
    const label = statusPrefix || '[Scan All]';
    try {
      // 1. Expand SAP "More [N/Total]" growing list button if present (loads all rows > 10/20!)
      for (let clickIdx = 0; clickIdx < 25; clickIdx++) {
        const moreBtn = findMoreButton();
        if (!moreBtn) break;
        const prog = parseMoreProgress(moreBtn);
        const prevCount = byNorm.size;
        setStatus(label + ' Loading more Delivery Notes' + (prog && prog.total > 0 ? (' (' + prog.loaded + '/' + prog.total + ')') : '') + '...');
        try { moreBtn.scrollIntoView({ block: 'center', behavior: 'instant' }); } catch (e) {}
        sapClick(moreBtn);
        const innerTrig = moreBtn.querySelector ? moreBtn.querySelector('.sapMGrowingListTriggerText, .sapMSLITitleOnly, button, [role="button"]') : null;
        if (innerTrig && innerTrig !== moreBtn) {
          sapClick(innerTrig);
        }
        const waitStart = Date.now();
        let grew = false;
        while (Date.now() - waitStart < 6000) {
          await delay(260);
          if (isSapBusyOverlayVisible()) continue;
          const nowRows = scanDeliveryOutputTable();
          const added = mergeScannedDeliveryRows(byNorm, nowRows);
          if (added > 0) {
            grew = true;
            await delay(160);
            mergeScannedDeliveryRows(byNorm, scanDeliveryOutputTable());
            break;
          }
          if (!findMoreButton() && Date.now() - waitStart > 900) break;
        }
        if (!grew && byNorm.size === prevCount && !findMoreButton()) break;
        if (!grew && byNorm.size === prevCount) break;
      }

      // 2. Scroll through virtualized/overflow output table (sap.ui.table.Table / sap.m.Table) so off-screen rows are captured!
      const scrollBox = findOutputTableScrollContainer();
      if (scrollBox && scrollBox.scrollHeight > scrollBox.clientHeight + 24) {
        const origTop = scrollBox.scrollTop || 0;
        const maxTop = Math.max(0, scrollBox.scrollHeight - scrollBox.clientHeight);
        const stepPx = Math.max(120, Math.floor(scrollBox.clientHeight * 0.72));
        if (origTop > 0) {
          scrollBox.scrollTop = 0;
          try { scrollBox.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
          await delay(200);
          mergeScannedDeliveryRows(byNorm, scanDeliveryOutputTable());
        }
        let prevTop = scrollBox.scrollTop;
        let idleBottomHops = 0;
        for (let hop = 0; hop < 35; hop++) {
          const curMax = Math.max(0, scrollBox.scrollHeight - scrollBox.clientHeight);
          if (scrollBox.scrollTop >= curMax - 4) {
            // Brief check for growingScrollToLoad adding new rows at bottom
            const moreBottom = findMoreButton();
            if (moreBottom) {
              sapClick(moreBottom);
              await delay(450);
              const addedMore = mergeScannedDeliveryRows(byNorm, scanDeliveryOutputTable());
              if (addedMore > 0) { idleBottomHops = 0; continue; }
            }
            if (idleBottomHops >= 1) break;
            idleBottomHops += 1;
            await delay(260);
            const addedLazy = mergeScannedDeliveryRows(byNorm, scanDeliveryOutputTable());
            if (addedLazy === 0 && scrollBox.scrollHeight <= prevTop + scrollBox.clientHeight + 24) break;
            continue;
          }
          prevTop = scrollBox.scrollTop;
          scrollBox.scrollTop = Math.min(curMax, prevTop + stepPx);
          try { scrollBox.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
          await delay(240);
          if (isSapBusyOverlayVisible()) await waitForSapSettled(8000, label);
          mergeScannedDeliveryRows(byNorm, scanDeliveryOutputTable());
          if (scrollBox.scrollTop <= prevTop + 2 && scrollBox.scrollTop >= maxTop - 4) break;
        }
        // Reset cleanly back to top
        scrollBox.scrollTop = 0;
        try { scrollBox.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
        await delay(180);
        mergeScannedDeliveryRows(byNorm, scanDeliveryOutputTable());
      }
    } finally {
      scanAllInProgress = false;
    }
    const merged = Array.from(byNorm.values());
    if (merged.length > 0) scannedRows = merged;
    return scannedRows;
  }

  async function locateRowWithScrollOrMore(docNo) {
    let found = findRowForDocNo(docNo);
    if (found) return found;

    // 1. Scroll through output table container (handles virtualized rows beyond first ~10 visible!)
    const scrollBox = findOutputTableScrollContainer();
    if (scrollBox && scrollBox.scrollHeight > scrollBox.clientHeight + 24) {
      const stepPx = Math.max(120, Math.floor(scrollBox.clientHeight * 0.72));
      scrollBox.scrollTop = 0;
      try { scrollBox.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
      await delay(180);
      found = findRowForDocNo(docNo);
      if (found) return found;
      for (let hop = 0; hop < 35; hop++) {
        const curMax = Math.max(0, scrollBox.scrollHeight - scrollBox.clientHeight);
        if (scrollBox.scrollTop >= curMax - 4) break;
        const prevTop = scrollBox.scrollTop;
        scrollBox.scrollTop = Math.min(curMax, prevTop + stepPx);
        try { scrollBox.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
        await delay(220);
        if (isSapBusyOverlayVisible()) await waitForSapSettled(8000, '[Find Row]');
        found = findRowForDocNo(docNo);
        if (found) return found;
        if (scrollBox.scrollTop <= prevTop + 2) break;
      }
    }

    // 2. If still not found, expand "More" button (in case SAP reset list page size after refresh)
    for (let m = 0; m < 15; m++) {
      const moreBtn = findMoreButton();
      if (!moreBtn) break;
      try { moreBtn.scrollIntoView({ block: 'center', behavior: 'instant' }); } catch (e) {}
      sapClick(moreBtn);
      await delay(380);
      if (isSapBusyOverlayVisible()) await waitForSapSettled(8000, '[Load More]');
      found = findRowForDocNo(docNo);
      if (found) return found;
    }

    return findRowForDocNo(docNo);
  }

  function findRowForDocNo(docNo) {
    const want = normDoc(docNo);
    const tables = document.querySelectorAll('table, [role="grid"], [role="treegrid"]');
    for (let ti = 0; ti < tables.length; ti++) {
      const tbl = tables[ti];
      if (hudEl && hudEl.contains(tbl)) continue;
      if (!isVisible(tbl)) continue;
      const docColInfo = findDocumentColInfo(tbl);
      const trs = tbl.querySelectorAll('tbody tr, [role="row"]');
      for (let ri = 0; ri < trs.length; ri++) {
        const tr = trs[ri];
        if (!isVisible(tr) || (hudEl && hudEl.contains(tr))) continue;
        if (tr.querySelector('th, [role="columnheader"]')) continue;
        if (countUniqueDocsInRow(tr) > 1) continue;
        const d = extractDocNoFromRow(tr, docColInfo);
        if (d && normDoc(d) === want) {
          const dispEl = findDisplayLinkInRow(tr, docColInfo);
          const hasVehicleCol = Boolean(docColInfo && (docColInfo.vehIdx >= 0 || docColInfo.vehRect));
          const vehicleNo = hasVehicleCol ? extractVehicleNoFromRow(tr, docColInfo) : '';
          if (dispEl) return { tr, dispEl, docNo: d, docColInfo, hasVehicleCol, vehicleNo };
        }
      }
    }
    return null;
  }

  /* ---- %PDF- Byte Verification + Retry Fetch + Safe Offscreen Landscape Iframe Print ---- */
  function clearPrintTimers() {
    if (waitPdfTimer) { clearTimeout(waitPdfTimer); waitPdfTimer = null; }
    if (printWatchdogTimer) { clearTimeout(printWatchdogTimer); printWatchdogTimer = null; }
  }

  function cleanupPrintIframe(targetIframe) {
    const fr = targetIframe || printActiveIframe;
    if (fr) {
      try {
        if (fr.dataset.blobUrl) URL.revokeObjectURL(fr.dataset.blobUrl);
      } catch (e) {}
      try { fr.remove(); } catch (e) {}
      if (fr === printActiveIframe) printActiveIframe = null;
    }
  }

  async function fetchVerifiedPdfBlob(pdfUrl, docNo) {
    if (/^blob:/i.test(pdfUrl)) {
      const resp = await fetch(pdfUrl);
      const buf = await resp.arrayBuffer();
      const head = new Uint8Array(buf.slice(0, 8));
      const sig = String.fromCharCode.apply(null, Array.from(head));
      if (buf.byteLength < 600 || !sig.startsWith('%PDF-')) {
        throw new Error('Blob is not valid PDF (' + buf.byteLength + ' bytes)');
      }
      return new Blob([buf], { type: 'application/pdf' });
    }

    let lastErr = 'PDF fetch failed';
    for (let attempt = 1; attempt <= 3; attempt++) {
      if (!navigator.onLine) {
        const err = new Error('Network Offline (internet/VPN check karein)');
        err.isNetworkPause = true;
        throw err;
      }
      const ctrl = new AbortController();
      const tId = setTimeout(() => { try { ctrl.abort(); } catch (e) {} }, 16000);
      try {
        const resp = await fetch(pdfUrl, { credentials: 'include', signal: ctrl.signal });
        clearTimeout(tId);
        if (resp.status === 401 || resp.status === 403) {
          const authErr = new Error('SAP Session Expired (HTTP ' + resp.status + ') — Login/Refresh karke Resume karein');
          authErr.isSessionExpired = true;
          throw authErr;
        }
        if (!resp.ok) throw new Error('HTTP ' + resp.status);
        const buf = await resp.arrayBuffer();
        const bytes = new Uint8Array(buf.slice(0, 512));
        const headStr = String.fromCharCode.apply(null, Array.from(bytes.slice(0, 8)));
        if (headStr.startsWith('%PDF-') && buf.byteLength >= 600) {
          return new Blob([buf], { type: 'application/pdf' });
        }
        // Inspect whether SAP returned a Login / SAML HTML error page instead of PDF
        const textPeek = String.fromCharCode.apply(null, Array.from(bytes)).toLowerCase();
        if (/<!doctype|<html|saml|logon|login|session/i.test(textPeek)) {
          const sessErr = new Error('SAP Session Expired (HTML logon page received) — Login/Refresh karke Resume karein');
          sessErr.isSessionExpired = true;
          throw sessErr;
        }
        throw new Error('Invalid PDF response (' + buf.byteLength + ' bytes, header=' + headStr.slice(0, 5) + ')');
      } catch (err) {
        clearTimeout(tId);
        if (err && (err.isSessionExpired || err.isNetworkPause)) throw err;
        lastErr = String(err && err.message ? err.message : err);
        if (attempt < 3) {
          setStatus('[Network Retry ' + attempt + '/2] Reloading ' + docNo + ' PDF...');
          await delay(attempt * 1400);
        }
      }
    }
    throw new Error(lastErr);
  }

  async function printPdfUrlSilently(pdfUrl, docNo, downloadId, runId, docSeq, filename) {
    const token = String(runId || '') + ':' + String(docSeq || 0) + ':' + normDoc(docNo);
    if (!state.session || !state.session.running) return false;
    if (runId && state.session.runId && runId !== state.session.runId) return false;
    if (docSeq && state.session.docSeq && Number(docSeq) !== Number(state.session.docSeq)) return false;
    if (!state.session.reprintMode && isDocAlreadyPrinted(docNo)) {
      setStatus('Skipped already-printed ' + docNo + ' (Anti-Double-Print lock).');
      return false;
    }
    if (printedRunDocTokens.has(token)) return false;

    // Atomic background claim: guarantees ONLY 1 frame & NO duplicate URL across different PNL numbers!
    const claim = await send({ type: 'OBD_CLAIM_PRINT', runId, docSeq, docNo, url: pdfUrl, filename: filename || '' });
    if (!claim || !claim.ok) {
      const why = (claim && claim.reason) || 'blocked';
      if (why === 'filename_mismatch' || String(why).startsWith('duplicate_url_of_')) {
        if (downloadId) send({ type: 'OBD_CANCEL_DOWNLOAD', downloadId });
        await send({
          type: 'OBD_DOC_FAILED',
          docNo,
          runId,
          docSeq,
          reason: why === 'filename_mismatch'
            ? ('Wrong PDF blocked! Expected ' + docNo + ' but got ' + (claim.fileDoc || 'other'))
            : ('Duplicate PDF URL blocked for ' + docNo + ' (' + why + ')'),
          stopOnError: true,
        });
      }
      return false;
    }

    printedRunDocTokens.add(token);
    setStatus('[Fast PDF] Fetching ' + docNo + '...');

    let pdfBlob = null;
    try {
      pdfBlob = await fetchVerifiedPdfBlob(pdfUrl, docNo);
    } catch (err) {
      printedRunDocTokens.delete(token);
      send({ type: 'OBD_RELEASE_CLAIM', runId, docSeq, docNo });
      if (err && (err.isSessionExpired || err.isNetworkPause)) {
        if (downloadId) send({ type: 'OBD_CANCEL_DOWNLOAD', downloadId });
        await send({ type: 'OBD_DOC_FAILED', docNo, runId, docSeq, reason: String(err.message || err), stopOnError: true });
        return false;
      }
      // Fallback to Edge Open ONLY when fetch was blocked by CORS/opaque and network/session are fine
      if (downloadId) {
        send({ type: 'OBD_RESUME_DOWNLOAD', downloadId });
        setStatus('Direct fetch blocked (' + String(err && err.message ? err.message : err) + ') — falling back to Edge Open!');
        return false;
      }
      await send({ type: 'OBD_DOC_FAILED', docNo, runId, docSeq, reason: 'PDF load failed: ' + String(err && err.message ? err.message : err), stopOnError: true });
      return false;
    }

    // Cancel browser's "What do you want to do with Delivery Note - PNL*.pdf?" download immediately (0 files saved!)
    if (downloadId) {
      send({ type: 'OBD_CANCEL_DOWNLOAD', downloadId });
    }

    // Re-check run token before mounting iframe
    if (!state.session || !state.session.running || (runId && state.session.runId !== runId)) return false;

    const orient = (state.settings && state.settings.orientation) === 'portrait' ? 'portrait' : 'landscape';
    const orientLabel = orient === 'portrait' ? 'Portrait' : 'Landscape';
    const frameW = orient === 'portrait' ? 794 : 1123;
    const frameH = orient === 'portrait' ? 1123 : 794;
    const copies = Math.max(1, Math.min(3, Number((state.settings && state.settings.copies) || 1)));
    const blobUrl = URL.createObjectURL(pdfBlob);
    const iframe = document.createElement('iframe');
    // Bill-Print-Bot-class offscreen A4 iframe: opacity:1 ensures instant PDFium rendering in background tabs!
    iframe.style.cssText = 'position:fixed;left:-14000px;top:0;width:' + frameW + 'px;height:' + frameH + 'px;border:0;opacity:1;pointer-events:none;z-index:-1;';
    iframe.dataset.blobUrl = blobUrl;
    iframe.src = blobUrl;
    printActiveIframe = iframe;

    // Isolated 25s cleanup (exact Bill Print Bot design): NEVER destroys previous doc mid-spool!
    const cleanupIsolatedIframeLater = (frRef) => {
      setTimeout(() => {
        try { if (frRef && frRef.dataset && frRef.dataset.blobUrl) URL.revokeObjectURL(frRef.dataset.blobUrl); } catch (e) {}
        try { if (frRef && frRef.parentNode) frRef.parentNode.removeChild(frRef); } catch (e) {}
        if (frRef === printActiveIframe) printActiveIframe = null;
      }, 25000);
    };

    const loadOk = await new Promise((resolve) => {
      let settled = false;
      const done = (ok) => { if (!settled) { settled = true; resolve(ok); } };
      const tLoad = setTimeout(() => done(true), 4500);
      iframe.addEventListener('load', () => {
        clearTimeout(tLoad);
        // Fast 450ms settle (exact match to Bill Print Bot — down from 1150ms!)
        setTimeout(() => done(true), 450);
      }, { once: true });
      if (document.body) {
        document.body.appendChild(iframe);
      } else {
        clearTimeout(tLoad);
        done(false);
      }
    });

    if (!loadOk) {
      cleanupIsolatedIframeLater(iframe);
      printedRunDocTokens.delete(token);
      send({ type: 'OBD_RELEASE_CLAIM', runId, docSeq, docNo });
      await send({ type: 'OBD_DOC_FAILED', docNo, runId, docSeq, reason: 'Document body unavailable', stopOnError: true });
      return false;
    }

    if (!state.session || !state.session.running || (runId && state.session.runId !== runId)) {
      cleanupIsolatedIframeLater(iframe);
      return false;
    }

    const isKioskAuto = !state.settings || state.settings.printMode !== 'wait_dialog';
    const autoDelayMs = Math.max(800, Math.round((Number((state.settings && state.settings.autoPrintDelaySec) || 1.5)) * 1000));
    await send({ type: 'OBD_UPDATE_INFLIGHT_PHASE', docNo, runId, docSeq, phase: isKioskAuto ? 'SPOOLED' : 'WAIT_DIALOG' });
    setStatus(isKioskAuto
      ? ('[Auto · ' + orientLabel + (copies > 1 ? ' · ' + copies + '×' : '') + '] Printing ' + docNo + '...')
      : ('🖨 Print dialog (' + orientLabel + ') open for ' + docNo + ' — Print/Enter dabayein; next ke liye Alt+N'));

    let afterPrintSeen = false;
    const printFinishedPromise = new Promise((resolve) => {
      let resolved = false;
      let mql = null;
      let postPrintTimer = null;
      const onMql = (e) => {
        if (e && !e.matches) {
          afterPrintSeen = true;
          settle('mql_afterprint');
        }
      };
      const settle = (why) => {
        if (resolved) return;
        resolved = true;
        activePrintWaitCancelFn = null;
        if (postPrintTimer) { clearTimeout(postPrintTimer); postPrintTimer = null; }
        try { window.removeEventListener('afterprint', onAfter); } catch (e) {}
        try { if (mql && mql.removeEventListener) mql.removeEventListener('change', onMql); } catch (e) {}
        resolve(why);
      };
      activePrintWaitCancelFn = () => settle('manual_confirmed');
      const onAfter = () => {
        afterPrintSeen = true;
        settle('afterprint');
      };
      try { window.addEventListener('afterprint', onAfter, { once: true }); } catch (e) {}
      try {
        mql = window.matchMedia && window.matchMedia('print');
        if (mql && mql.addEventListener) mql.addEventListener('change', onMql);
      } catch (e) {}

      const fireCopies = async (cw, tryNum) => {
        try {
          if (!cw || typeof cw.print !== 'function') throw new Error('No iframe print API');
          try { cw.addEventListener('afterprint', onAfter, { once: true }); } catch (e) {}
          try {
            const cmql = cw.matchMedia && cw.matchMedia('print');
            if (cmql && cmql.addEventListener) cmql.addEventListener('change', onMql);
          } catch (e) {}
          const t0 = Date.now();
          for (let ci = 0; ci < copies; ci++) {
            if (resolved) return;
            // Do NOT call cw.focus() — keeps GaadiDispatch / active window focused!
            cw.print();
            if (ci < copies - 1) await delay(650);
          }
          const elapsed = Date.now() - t0;
          if (resolved) return;
          if (elapsed >= 700 || afterPrintSeen) {
            postPrintTimer = setTimeout(() => settle('dialog_closed'), 250);
          } else if (isKioskAuto) {
            // Bill-Print-Bot-identical silent kiosk auto-advance: PDFium skips afterprint in --kiosk-printing mode!
            postPrintTimer = setTimeout(() => settle('kiosk_spooled'), autoDelayMs);
          } else {
            // Manual Print Dialog mode: keep iframe open until afterprint or user clicks "✓ Printed → Next" / Alt+N
            printWatchdogTimer = setTimeout(() => {
              setStatus('⏳ ' + docNo + ' print ho gaya? Update & Next ke liye "✓ Printed → Next" ya Alt+N dabayein.');
            }, 9000);
          }
        } catch (err) {
          if (tryNum < 3 && !resolved) {
            setTimeout(() => fireCopies(iframe.contentWindow, tryNum + 1), 850);
            return;
          }
          settle('error:' + String(err && err.message ? err.message : err));
        }
      };

      void fireCopies(iframe.contentWindow, 1);
    });

    const outcome = await printFinishedPromise;
    clearPrintTimers();
    // Always isolate cleanup for 25s so printer spooler never truncates pages even on 🚀 1s speed!
    cleanupIsolatedIframeLater(iframe);

    if (outcome === 'manual_confirmed') {
      return true;
    }

    if (String(outcome).startsWith('error:')) {
      printedRunDocTokens.delete(token);
      send({ type: 'OBD_RELEASE_CLAIM', runId, docSeq, docNo });
      await send({ type: 'OBD_DOC_FAILED', docNo, runId, docSeq, reason: 'Iframe print error: ' + String(outcome).slice(6), stopOnError: true });
      return false;
    }

    if (!state.session || !state.session.running || (runId && state.session.runId !== runId)) return false;

    setStatus('✓ Printed (' + orientLabel + (copies > 1 ? ' · ' + copies + '×' : '') + '): ' + docNo);
    await send({ type: 'OBD_DOC_PRINT_DONE', docNo, runId, docSeq, manualConfirm: false });
    return true;
  }

  /* ---- Click Document -> Display for the Current Delivery Note ---- */
  async function runCurrentDoc(msgPayload) {
    const st = await send({ type: 'OBD_GET_STATE' });
    if (st) state = st;
    syncHookFlags();
    const sess = state.session || {};
    if (!sess.running) return;
    if (msgPayload && msgPayload.runId && sess.runId && msgPayload.runId !== sess.runId) return;

    const docNo = String(sess.currentDoc || '').trim();
    if (!docNo) return;

    if (!sess.reprintMode && isDocAlreadyPrinted(docNo)) {
      await send({ type: 'OBD_DOC_PRINT_DONE', docNo, runId: sess.runId, docSeq: sess.docSeq, manualConfirm: true });
      return;
    }

    if (!navigator.onLine) {
      await send({
        type: 'OBD_DOC_FAILED',
        docNo,
        runId: sess.runId,
        docSeq: sess.docSeq,
        reason: 'Network Disconnected — internet/VPN reconnect karke Resume dabayein',
        stopOnError: true,
      });
      return;
    }

    const token = currentDocToken();
    activePdfCapturedToken = '';
    clearPrintTimers();

    // Sync with SAP net speed first: wait until SAP isn't busy before locating row & clicking Step 1!
    await waitForSapSettled(12000, '[Sync SAP]');
    if (!state.session || !state.session.running) return;

    // Poll cleanly in case SAP UI5 table is still rendering rows, then auto-scroll / expand "More" if row is off-screen
    let found = findRowForDocNo(docNo);
    if (!found) {
      for (let w = 0; w < 6; w++) {
        await delay(400);
        found = findRowForDocNo(docNo);
        if (found) break;
      }
    }
    if (!found) {
      found = await locateRowWithScrollOrMore(docNo);
    }

    if (!found || !found.dispEl) {
      // Important: if all_frames has another frame without this table, do NOT fail — only top frame fails!
      if (!IS_TOP) return;
      await send({
        type: 'OBD_DOC_FAILED',
        docNo,
        runId: sess.runId,
        docSeq: sess.docSeq,
        reason: 'Row ' + docNo + ' ya Document -> Display link screen par nahi mila (table scroll/refresh check karein)',
        stopOnError: true,
      });
      return;
    }

    // Re-verify row exact Delivery Document number right before clicking Display!
    const verifyDoc = extractDocNoFromRow(found.tr, found.docColInfo);
    if (!verifyDoc || normDoc(verifyDoc) !== normDoc(docNo)) {
      await send({
        type: 'OBD_DOC_FAILED',
        docNo,
        runId: sess.runId,
        docSeq: sess.docSeq,
        reason: 'Row verification mismatch (wanted ' + docNo + ', found ' + (verifyDoc || 'empty') + ')',
        stopOnError: true,
      });
      return;
    }

    // Strict Vehicle No Check (only triggers if SAP table displays Vehicle column and cell is blank / NA / -)
    const hasVehColNow = Boolean(found.hasVehicleCol || (sess.currentMeta && sess.currentMeta.hasVehicleCol));
    const vehValNow = found.hasVehicleCol ? found.vehicleNo : ((sess.currentMeta && sess.currentMeta.vehicleNo) || '');
    if ((!state.settings || state.settings.requireVehicleNo !== false) && hasVehColNow && isMissingVehicleToken(vehValNow)) {
      await send({
        type: 'OBD_DOC_FAILED',
        docNo,
        runId: sess.runId,
        docSeq: sess.docSeq,
        reason: 'Vehicle No missing in SAP Delivery table (' + docNo + ') — Print blocked!',
        stopOnError: true,
      });
      return;
    }

    // Isolated 25s cleanup handles previous iframes — NEVER kill an active spool right before clicking next!
    clickedDisplayToken = token;
    syncHookFlags();
    setStatus('[Display] Clicking Document → Display for ' + docNo + '...');
    sapClick(found.dispEl);

    const waitMs = Math.max(10, Number((state.settings && state.settings.downloadWaitTimeoutSec) || 20)) * 1000;
    const expectedRunId = sess.runId;
    const expectedSeq = sess.docSeq;
    waitPdfTimer = setTimeout(() => {
      if (activePdfCapturedToken === token) return;
      if (!state.session || !state.session.running || state.session.runId !== expectedRunId || Number(state.session.docSeq) !== Number(expectedSeq)) return;
      if (state.settings && state.settings.handleMode === 'open_download') return;
      send({
        type: 'OBD_DOC_FAILED',
        docNo,
        runId: expectedRunId,
        docSeq: expectedSeq,
        reason: 'SAP se PDF response ' + Math.round(waitMs / 1000) + 's me nahi aaya (Network/Session check karein)',
        stopOnError: true,
      });
    }, waitMs);
  }

  /* ---- Listeners: Online/Offline + MAIN-world PDF URL Hook + Background Messages ---- */
  window.addEventListener('offline', () => {
    setStatus('⚠ Network Disconnected! Bot ko pause kiya ja raha hai...');
    if (state.session && state.session.running) {
      send({ type: 'OBD_STOP', reason: 'Network Offline — reconnect karke Resume dabayein', markInterrupted: true });
    }
  });
  window.addEventListener('online', () => {
    setStatus('✓ Network wapas aa gaya — ab Recovery / Resume chala sakte hain.');
  });

  window.addEventListener('message', async (ev) => {
    const d = ev.data;
    if (!d || d.source !== 'GD_OBD_PRINT_HOOK') return;
    const sess = state.session || {};
    if (!sess.running) return;
    if (d.action === 'OPENED_PDF_TAB') {
      if ((state.settings && state.settings.handleMode) !== 'open_download') return;
      const tok = currentDocToken();
      if (!tok || activePdfCapturedToken === tok) return;
      if (d.docToken && d.docToken !== tok) return;
      activePdfCapturedToken = tok;
      clearPrintTimers();
      await send({ type: 'OBD_OPENED_PDF_TAB', docNo: sess.currentDoc || '', runId: sess.runId, docSeq: sess.docSeq, url: d.url || '' });
      return;
    }
    if (d.action !== 'CAPTURED_PDF_URL') return;
    if ((state.settings && state.settings.handleMode) === 'open_download') return;
    const tok = currentDocToken();
    if (!tok || activePdfCapturedToken === tok) return;
    if (clickedDisplayToken && clickedDisplayToken !== tok) return;
    if (d.docToken && d.docToken !== tok) return;
    activePdfCapturedToken = tok;
    clearPrintTimers();
    await printPdfUrlSilently(d.url, sess.currentDoc || '', null, sess.runId, sess.docSeq, '');
  });

  chrome.runtime.onMessage.addListener((msg) => {
    if (!msg || !msg.type) return;
    if (msg.type === 'OBD_HUD_VISIBILITY') {
      state.hudOpen = Boolean(msg.open);
      renderHud();
    } else if (msg.type === 'OBD_STATE_CHANGED') {
      refreshState().then(() => {
        if (msg.note) {
          setStatus(msg.note);
        } else if (state.lastPrintedDoc && state.lastPrintedDoc !== lastObservedPrintedDoc) {
          const readyNow = getReadySortedRows();
          setStatus('✓ Last Updated: ' + state.lastPrintedDoc + ' · Next: ' + (readyNow[0] ? readyNow[0].docNo : 'Done'));
        }
        lastObservedPrintedDoc = state.lastPrintedDoc || '';
        renderHud();
      });
    } else if (msg.type === 'OBD_RUN_CURRENT_DOC') {
      runCurrentDoc(msg);
    } else if (msg.type === 'OBD_LOOP_RESCAN') {
      if (!IS_TOP) return;
      (async () => {
        const goBtn = findGoButton();
        if (goBtn) {
          sapClick(goBtn);
          setStatus('🔁 Loop #' + (msg.loopCount || 1) + ': Clicking Go & syncing SAP...');
          await waitForSapSettled(22000, '[Loop Sync]');
        }
        await scanAllDeliveryOutputRows('[Loop Scan]');
        const ready = getReadySortedRows();
        renderHud();
        await send({ type: 'OBD_CONTINUE_LOOP_QUEUE', runId: msg.runId, queue: ready });
      })();
    } else if (msg.type === 'OBD_FETCH_AND_PRINT_PDF') {
      const sess = state.session || {};
      if (!sess.running) return;
      if (msg.runId && sess.runId && msg.runId !== sess.runId) return;
      if (msg.docSeq && sess.docSeq && Number(msg.docSeq) !== Number(sess.docSeq)) return;
      const tok = currentDocToken();
      if (!tok || activePdfCapturedToken === tok) return;
      if (clickedDisplayToken && clickedDisplayToken !== tok) return;
      activePdfCapturedToken = tok;
      clearPrintTimers();
      printPdfUrlSilently(msg.url, msg.docNo || sess.currentDoc || '', msg.downloadId, sess.runId, sess.docSeq, msg.filename || '');
    }
  });

  function buildUniqueSelector(node) {
    if (node.id) return '#' + CSS.escape(node.id);
    if (node.getAttribute && node.getAttribute('data-sap-ui')) return '[data-sap-ui="' + node.getAttribute('data-sap-ui') + '"]';
    return node.tagName.toLowerCase();
  }

  document.addEventListener('click', (ev) => {
    if (!pickMode) return;
    if (hudEl && hudEl.contains(ev.target)) return;
    ev.preventDefault();
    ev.stopPropagation();
    const sel = buildUniqueSelector(ev.target);
    const key = pickMode;
    pickMode = '';
    const patch = {};
    patch[key] = sel;
    send({ type: 'OBD_SAVE_CAL', hostKey: HOST_KEY, patch }).then(() => {
      setStatus('✓ Saved calibration: ' + key + ' -> ' + sel);
      refreshState();
    });
  }, true);

  document.addEventListener('keydown', (ev) => {
    if (!IS_TOP) return;
    if (ev.key === 'Escape' && state.session && state.session.running) {
      send({ type: 'OBD_STOP', reason: 'Emergency Stop (Esc)', markInterrupted: false });
    } else if (ev.altKey && !ev.shiftKey && !ev.ctrlKey && !ev.metaKey) {
      const k = String(ev.key || '').toLowerCase();
      if (k === 'm' && state.hudOpen) {
        miniMode = !miniMode;
        renderHud();
      } else if (k === 'p' && state.hudOpen) {
        if (state.session && state.session.running) send({ type: 'OBD_STOP', reason: 'Paused (Alt+P)', markInterrupted: false });
        else startAutoPrintQueue(false);
      } else if (k === 'n' && state.session && state.session.running) {
        if (activePrintWaitCancelFn) { try { activePrintWaitCancelFn(); } catch (e) {} }
        send({ type: 'OBD_DOC_PRINT_DONE', docNo: state.session.currentDoc || '', runId: state.session.runId, docSeq: state.session.docSeq, manualConfirm: true });
      }
    }
  }, true);

  async function startAutoPrintQueue(retryFailedOnly) {
    if (!navigator.onLine) {
      setStatus('⚠ Internet / Network offline hai — connect karke Auto-Print dabayein.');
      return;
    }
    if (retryFailedOnly) {
      const fails = (state.failedDocs || []).filter((f) => f && f.docNo && !isDocAlreadyPrinted(f.docNo));
      if (fails.length === 0) {
        setStatus('No unprinted failed delivery notes left.');
        return;
      }
      await send({ type: 'OBD_START_QUEUE', queue: fails, reprintMode: false });
      return;
    }
    const all = await scanAllDeliveryOutputRows('[Auto-Print Scan]');
    const onlyComp = (state.settings && state.settings.onlyCompletedStatus !== false);
    const skipDone = (state.settings && state.settings.skipAlreadyPrinted !== false);
    const loopOn = Boolean(state.settings && state.settings.multiLoopEnabled);
    const filtered = all.filter((r) => {
      if (onlyComp && r.status !== 'Completed') return false;
      if (skipDone && isDocAlreadyPrinted(r.docNo)) return false;
      return true;
    });
    // Sort Ascending for print execution so Last Printed advances cleanly (905 -> 906 -> 907...); UI list displays DESCENDING!
    filtered.sort((a, b) => compareDocs(a.docNo, b.docNo));
    if (filtered.length === 0) {
      if (loopOn && all.length > 0) {
        setStatus('🔁 Multi Loop ON — watching for new Delivery Notes above ' + (state.lastPrintedDoc || 'None') + '...');
        await send({ type: 'OBD_START_QUEUE', queue: [], reprintMode: false, startLoopIfEmpty: true });
        return;
      }
      setStatus(all.length === 0
        ? 'Table empty — Manage Output Items for Deliveries khol kar Go + Scan dabayein.'
        : 'All visible Completed Delivery Notes <= Last Printed (' + (state.lastPrintedDoc || 'None') + ') already Printed!');
      renderHud();
      return;
    }
    setStatus((loopOn ? '🔁 Multi Loop ' : '') + 'Starting Auto-Print from ' + filtered[0].docNo + ' (' + filtered.length + ' total)...');
    await send({ type: 'OBD_START_QUEUE', queue: filtered, reprintMode: false, startLoopIfEmpty: loopOn });
  }

  function getReadySortedRows() {
    const onlyComp = (state.settings && state.settings.onlyCompletedStatus !== false);
    const skipDone = (state.settings && state.settings.skipAlreadyPrinted !== false);
    const ready = scannedRows.filter((r) => {
      if (onlyComp && r.status !== 'Completed') return false;
      if (skipDone && isDocAlreadyPrinted(r.docNo)) return false;
      return true;
    });
    ready.sort((a, b) => compareDocs(a.docNo, b.docNo));
    return ready;
  }

  async function refreshState() {
    const st = await send({ type: 'OBD_GET_STATE' });
    if (st) state = st;
    syncHookFlags();
  }

  /* ---- Floating HUD (Draggable, Zero innerHTML, Top Frame Only) ---- */
  function createHud() {
    if (hudEl || !IS_TOP) return;
    hudEl = el('div', 'position:fixed;right:14px;bottom:14px;width:352px;z-index:2147483640;font-family:system-ui,-apple-system,Segoe UI,sans-serif;background:#ffffff;border:1.5px solid #c2410c;border-radius:12px;box-shadow:0 16px 40px rgba(15,23,42,0.24);overflow:hidden;color:#0f172a;font-size:11px;');

    const hdr = el('div', 'background:#9a3412;color:#fff;padding:7px 10px;display:flex;align-items:center;justify-content:space-between;cursor:move;user-select:none;');
    const titleWrap = el('div', 'display:flex;align-items:center;gap:6px;');
    titleWrap.appendChild(el('span', 'font-weight:800;font-size:11.5px;', 'Delivery Note Print Bot'));
    titleWrap.appendChild(el('span', 'font-size:9px;font-weight:800;background:#ffedd5;color:#9a3412;padding:1px 5px;border-radius:999px;', 'v1.7'));
    hdr.appendChild(titleWrap);

    const hBtns = el('div', 'display:flex;align-items:center;gap:4px;');
    const miniBtn = makeBtn('—', 'rgba(255,255,255,0.2)', '#fff', () => { miniMode = !miniMode; renderHud(); }, 'padding:2px 6px;border-color:rgba(255,255,255,0.3);');
    const closeBtn = makeBtn('×', 'rgba(255,255,255,0.2)', '#fff', () => send({ type: 'OBD_TOGGLE_HUD', open: false }), 'padding:2px 6px;border-color:rgba(255,255,255,0.3);');
    hBtns.appendChild(miniBtn);
    hBtns.appendChild(closeBtn);
    hdr.appendChild(hBtns);
    hudEl.appendChild(hdr);

    // Simple drag support
    let dragOff = null;
    hdr.addEventListener('mousedown', (ev) => {
      if (ev.target && ev.target.tagName === 'BUTTON') return;
      const r = hudEl.getBoundingClientRect();
      dragOff = { x: ev.clientX - r.left, y: ev.clientY - r.top };
    });
    window.addEventListener('mousemove', (ev) => {
      if (!dragOff) return;
      hudEl.style.right = 'auto';
      hudEl.style.bottom = 'auto';
      hudEl.style.left = Math.max(4, Math.min(window.innerWidth - 120, ev.clientX - dragOff.x)) + 'px';
      hudEl.style.top = Math.max(4, Math.min(window.innerHeight - 50, ev.clientY - dragOff.y)) + 'px';
    });
    window.addEventListener('mouseup', () => { dragOff = null; });

    const body = el('div', 'padding:9px;display:flex;flex-direction:column;gap:6px;max-height:76vh;overflow-y:auto;');

    // Powercut / Network / Paper-Jam 2-Button Recovery Banner
    const intrBox = el('div', 'display:none;background:#fef3c7;border:1.5px solid #f59e0b;border-radius:8px;padding:7px 8px;color:#78350f;font-size:10px;flex-direction:column;gap:6px;');
    const intrTxt = el('div', 'font-weight:700;line-height:1.3;', '');
    const intrBtnRow = el('div', 'display:flex;gap:4px;');
    const intrPrintedBtn = makeBtn('✓ Print Nikal Gaya (Next)', '#166534', '#fff', () => {
      send({ type: 'OBD_RESOLVE_INTERRUPTED', resolution: 'printed_next', startNow: true });
    }, 'flex:1;font-size:9px;padding:4px 5px;');
    const intrReprintBtn = makeBtn('🔁 Nahi Nikla (Retry)', '#b45309', '#fff', () => {
      send({ type: 'OBD_RESOLVE_INTERRUPTED', resolution: 'reprint', startNow: true });
    }, 'flex:1;font-size:9px;padding:4px 5px;');
    intrBtnRow.appendChild(intrPrintedBtn);
    intrBtnRow.appendChild(intrReprintBtn);
    intrBox.appendChild(intrTxt);
    intrBox.appendChild(intrBtnRow);
    body.appendChild(intrBox);

    const statsRow = el('div', 'display:grid;grid-template-columns:1fr 1fr 0.9fr;gap:5px;');
    const lastBox = el('div', 'background:#fff7ed;border:1px solid #fed7aa;border-radius:6px;padding:4px 6px;');
    lastBox.appendChild(el('div', 'font-size:8px;color:#9a3412;font-weight:700;', 'LAST PRINTED'));
    const lastVal = el('div', 'font-family:monospace;font-size:10px;font-weight:800;color:#0f172a;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;', '—');
    lastBox.appendChild(lastVal);

    const nextBox = el('div', 'background:#ecfdf5;border:1px solid #a7f3d0;border-radius:6px;padding:4px 6px;');
    nextBox.appendChild(el('div', 'font-size:8px;color:#065f46;font-weight:700;', 'NEXT PRINT'));
    const nextVal = el('div', 'font-family:monospace;font-size:10px;font-weight:800;color:#0f766e;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;', '—');
    nextBox.appendChild(nextVal);

    const failBox = el('div', 'background:#f8fafc;border:1px solid #cbd5e1;border-radius:6px;padding:4px 6px;');
    failBox.appendChild(el('div', 'font-size:8px;color:#475569;font-weight:700;', 'READY / FAIL'));
    const scanVal = el('div', 'font-family:monospace;font-size:10px;font-weight:800;color:#0f172a;', '0 / 0');
    failBox.appendChild(scanVal);
    statsRow.appendChild(lastBox);
    statsRow.appendChild(nextBox);
    statsRow.appendChild(failBox);
    body.appendChild(statsRow);

    // Dual Mode Toggle: Silent Landscape Print vs Auto-Open Download (Edge Open)
    const modeRow = el('div', 'display:flex;gap:4px;');
    const modeSilentBtn = makeBtn('⚡ Silent (0 Save)', '#0f766e', '#fff', () => {
      send({ type: 'OBD_SAVE_SETTINGS', settings: { handleMode: 'silent' } });
    }, 'flex:1;font-size:9.5px;padding:4px 5px;');
    const modeOpenBtn = makeBtn('📂 Auto-Open PDF', '#f8fafc', '#334155', () => {
      send({ type: 'OBD_SAVE_SETTINGS', settings: { handleMode: 'open_download' } });
    }, 'flex:1;font-size:9.5px;padding:4px 5px;');
    modeRow.appendChild(modeSilentBtn);
    modeRow.appendChild(modeOpenBtn);
    body.appendChild(modeRow);

    // 1-Click Speed Presets (exact Bill Print Bot style!)
    const presetRow = el('div', 'display:grid;grid-template-columns:repeat(5,1fr);gap:3px;');
    const OBD_PRESETS = [
      { id: 'turbo1', lbl: '🚀 1s', gap: 1.0, delay: 1.0, ret: 1, mode: 'kiosk_auto', copies: 1, tip: 'Ultra-Fast 1.0s Auto (USB / fast printer)' },
      { id: 'fast15', lbl: '⚡ 1.5s', gap: 1.5, delay: 1.5, ret: 2, mode: 'kiosk_auto', copies: 1, tip: 'Balanced Fast Default (1.5s gap + auto Last Update)' },
      { id: 'safe45', lbl: '✅ 4.5s', gap: 4.5, delay: 2.5, ret: 4, mode: 'kiosk_auto', copies: 1, tip: 'Safe Network Printer (4.5s gap)' },
      { id: 'copy2', lbl: '📄 2×', gap: 2.0, delay: 1.8, ret: 2, mode: 'kiosk_auto', copies: 2, tip: '2 Copies per Delivery Note + 2.0s gap' },
      { id: 'dialog', lbl: '🖨 Dlg', gap: 1.5, delay: 1.5, ret: 2, mode: 'wait_dialog', copies: 1, tip: 'Manual Print Preview Dialog mode (Wait + Alt+N)' },
    ];
    const presetBtns = {};
    OBD_PRESETS.forEach((p) => {
      const pb = makeBtn(p.lbl, '#f8fafc', '#334155', () => {
        send({
          type: 'OBD_SAVE_SETTINGS',
          settings: {
            printMode: p.mode,
            spoolerCooldownSec: p.gap,
            autoPrintDelaySec: p.delay,
            autoReturnSec: p.ret,
            copies: p.copies,
            confirmMode: 'auto',
            migratedFastAutoV16: true,
          },
        });
      }, 'font-size:8.6px;padding:3px 2px;white-space:nowrap;');
      pb.title = p.tip;
      presetBtns[p.id] = pb;
      presetRow.appendChild(pb);
    });
    body.appendChild(presetRow);

    // Printer Safety Controls: Auto (--kiosk-printing) vs Wait Dialog + Gap + Veh Check
    const safetyRow = el('div', 'display:flex;gap:4px;align-items:center;background:#f8fafc;border:1px solid #e2e8f0;border-radius:6px;padding:4px 5px;');
    const printModeBtn = makeBtn('⚡ Fast Auto', '#0f766e', '#fff', () => {
      const next = (state.settings && state.settings.printMode) === 'wait_dialog' ? 'kiosk_auto' : 'wait_dialog';
      send({ type: 'OBD_SAVE_SETTINGS', settings: { printMode: next, migratedFastAutoV16: true } });
    }, 'flex:1.1;font-size:9px;padding:3px 4px;');
    const coolBtn = makeBtn('Gap: 1.5s', '#fff', '#334155', () => {
      const cur = Number((state.settings && state.settings.spoolerCooldownSec) || 1.5);
      const next = cur < 1.2 ? 1.5 : (cur < 2.2 ? 2.5 : (cur < 4 ? 4.5 : 1.0));
      send({ type: 'OBD_SAVE_SETTINGS', settings: { spoolerCooldownSec: next, autoPrintDelaySec: Math.min(2.5, Math.max(1.0, next)) } });
    }, 'font-size:9px;padding:3px 5px;');
    const vehCheckBtn = makeBtn('🚛 Veh: ON', '#0f766e', '#fff', () => {
      const nextVal = !(state.settings && state.settings.requireVehicleNo !== false);
      send({ type: 'OBD_SAVE_SETTINGS', settings: { requireVehicleNo: nextVal } });
    }, 'font-size:9px;padding:3px 5px;');
    vehCheckBtn.title = 'ON: Agar SAP Delivery table me Vehicle column blank ho to print rok dega (column hidden hone par safe skip)';
    safetyRow.appendChild(printModeBtn);
    safetyRow.appendChild(coolBtn);
    safetyRow.appendChild(vehCheckBtn);
    body.appendChild(safetyRow);

    // Orientation (Landscape / Portrait) + Multi Loop Auto-Print Controls
    const loopRow = el('div', 'display:flex;gap:4px;align-items:center;background:#fff7ed;border:1px solid #fed7aa;border-radius:6px;padding:4px 5px;');
    const orientBtn = makeBtn('↔ Landscape', '#9a3412', '#fff', () => {
      const next = (state.settings && state.settings.orientation) === 'portrait' ? 'landscape' : 'portrait';
      send({ type: 'OBD_SAVE_SETTINGS', settings: { orientation: next } });
    }, 'flex:1;font-size:9px;padding:3px 5px;');
    orientBtn.title = 'Print Layout Orientation (A4 Landscape / A4 Portrait). Note: Edge Print Preview me bhi wahi Layout choose rakhein.';
    const multiLoopBtn = makeBtn('🔁 Multi Loop: OFF', '#e2e8f0', '#334155', () => {
      const next = !(state.settings && state.settings.multiLoopEnabled);
      send({ type: 'OBD_SAVE_SETTINGS', settings: { multiLoopEnabled: next } });
    }, 'flex:1.25;font-size:9px;padding:3px 5px;');
    multiLoopBtn.title = 'ON: Batch khatam hone par har cycle me Go + Scan karke naye Delivery Notes apne aap print karega!';
    const loopSecBtn = makeBtn('10s', '#fff', '#9a3412', () => {
      const cur = Number((state.settings && state.settings.multiLoopSec) || 10);
      const next = cur <= 5 ? 10 : (cur <= 10 ? 15 : (cur <= 15 ? 30 : (cur <= 30 ? 60 : 5)));
      send({ type: 'OBD_SAVE_SETTINGS', settings: { multiLoopSec: next } });
    }, 'font-size:9px;padding:3px 5px;white-space:nowrap;');
    loopSecBtn.title = 'Multi Loop rescan interval (5s / 10s / 15s / 30s / 60s)';
    loopRow.appendChild(orientBtn);
    loopRow.appendChild(multiLoopBtn);
    loopRow.appendChild(loopSecBtn);
    body.appendChild(loopRow);

    const modeHint = el('div', 'font-size:9.5px;color:#475569;background:#f8fafc;border:1px solid #e2e8f0;border-radius:5px;padding:4px 6px;', '');
    body.appendChild(modeHint);

    // Primary Actions
    const actRow = el('div', 'display:flex;gap:5px;');
    const scanBtn = makeBtn('🔍 Go + Scan', '#e2e8f0', '#0f172a', async () => {
      const goBtn = findGoButton();
      if (goBtn) {
        sapClick(goBtn);
        setStatus('Clicked Go — SAP net speed sync wait...');
        await waitForSapSettled(22000, '[Sync SAP]');
      }
      const list = await scanAllDeliveryOutputRows('[Sync All]');
      const pending = getReadySortedRows();
      setStatus('Synced: ' + list.length + ' rows · Next: ' + (pending[0] ? pending[0].docNo : 'None') + ' (' + pending.length + ' ready)');
      renderHud();
    }, 'flex:1;');
    const runBtn = makeBtn('▶ Auto-Print', '#c2410c', '#fff', () => {
      if (state.session && state.session.running) send({ type: 'OBD_STOP', reason: 'Stopped by user', markInterrupted: false });
      else startAutoPrintQueue(false);
    }, 'flex:1.1;');
    const afterCurBtn = makeBtn('⏹ After 1', '#fef3c7', '#92400e', () => {
      send({ type: 'OBD_STOP_AFTER_CURRENT' });
    }, 'font-size:9.5px;padding:4px 6px;display:none;');
    actRow.appendChild(scanBtn);
    actRow.appendChild(runBtn);
    actRow.appendChild(afterCurBtn);
    body.appendChild(actRow);

    // Secondary row: Retry Failed + Mark Printed + Pick Go
    const subRow = el('div', 'display:flex;gap:4px;');
    const retryBtn = makeBtn('Retry Failed', '#fef2f2', '#991b1b', () => startAutoPrintQueue(true), 'flex:1;font-size:9.5px;padding:4px;');
    const markBtn = makeBtn('✓ Mark Current', '#ecfdf5', '#065f46', () => {
      if (state.session && state.session.running && state.session.currentDoc) {
        if (activePrintWaitCancelFn) { try { activePrintWaitCancelFn(); } catch (e) {} }
        send({ type: 'OBD_DOC_PRINT_DONE', docNo: state.session.currentDoc, runId: state.session.runId, docSeq: state.session.docSeq, manualConfirm: true });
        return;
      }
      const nextReady = getReadySortedRows()[0];
      if (nextReady && nextReady.docNo) {
        send({ type: 'OBD_MARK_MANUAL_PRINTED', docNo: nextReady.docNo, meta: nextReady }).then(async (r) => {
          await refreshState();
          const lastNow = (r && r.updated && r.updated.lastPrintedDoc) || state.lastPrintedDoc || nextReady.docNo;
          setStatus('✓ Marked Printed: ' + nextReady.docNo + ' · Last: ' + lastNow);
          renderHud();
        });
      } else {
        setStatus('All visible rows already marked Printed (Last: ' + (state.lastPrintedDoc || 'None') + ').');
      }
    }, 'flex:1;font-size:9.5px;padding:4px;');
    const pickGoBtn = makeBtn('Pick Go', '#f8fafc', '#334155', () => {
      pickMode = 'goSel';
      setStatus('CLICK "Go" button inside SAP now...');
    }, 'font-size:9px;padding:4px 5px;');
    subRow.appendChild(retryBtn);
    subRow.appendChild(markBtn);
    subRow.appendChild(pickGoBtn);
    body.appendChild(subRow);

    // Manual Cutoff Override (Set Last Printed PNL... so Next Print starts strictly above it!)
    const setLastRow = el('div', 'display:flex;gap:4px;align-items:center;');
    const lastInp = el('input', 'flex:1;min-width:0;border:1px solid #cbd5e1;border-radius:5px;padding:3px 6px;font-size:9.5px;font-family:monospace;text-transform:uppercase;');
    lastInp.placeholder = 'Set Last PNL (e.g. PNL8126905)';
    const setLastBtn = makeBtn('Set Last', '#fff7ed', '#9a3412', () => {
      const v = String(lastInp.value || '').trim().toUpperCase();
      if (!v) return;
      send({ type: 'OBD_SET_LAST_DOC', docNo: v }).then(async () => {
        lastInp.value = '';
        await refreshState();
        scanDeliveryOutputTable();
        const ready = getReadySortedRows();
        setStatus('✓ Last=' + v + ' · Next=' + (ready[0] ? ready[0].docNo : 'None'));
        renderHud();
      });
    }, 'font-size:9px;padding:3px 7px;');
    setLastRow.appendChild(lastInp);
    setLastRow.appendChild(setLastBtn);
    body.appendChild(setLastRow);

    // Progress + Queue List
    const progTxt = el('div', 'font-size:10px;font-weight:700;color:#9a3412;display:none;', '');
    body.appendChild(progTxt);

    const queueBox = el('div', 'max-height:130px;overflow-y:auto;border:1px solid #e2e8f0;border-radius:6px;background:#f8fafc;padding:4px;display:flex;flex-direction:column;gap:3px;');
    body.appendChild(queueBox);

    // Footer status
    const status = el('div', 'font-size:9.5px;color:#334155;background:#f1f5f9;border-radius:6px;padding:5px 7px;line-height:1.35;', lastStatusText);
    body.appendChild(status);

    const footRow = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:6px;font-size:8.5px;color:#64748b;');
    footRow.appendChild(el('span', 'white-space:nowrap;overflow:hidden;text-overflow:ellipsis;', 'Alt+Shift+D · Alt+P · Alt+N Next · Esc'));
    const resetLink = makeBtn('Clear Memory', 'transparent', '#b91c1c', () => {
      send({ type: 'OBD_CLEAR_HISTORY' });
      printedRunDocTokens.clear();
      lastObservedPrintedDoc = '';
      setStatus('Printed memory cleared.');
    }, 'border:0;padding:1px 3px;font-size:8.5px;text-decoration:underline;white-space:nowrap;flex-shrink:0;');
    footRow.appendChild(resetLink);
    body.appendChild(footRow);

    hudEl.appendChild(body);
    document.body.appendChild(hudEl);
    ui = {
      body, intrBox, intrTxt, lastVal, nextVal, scanVal,
      modeSilentBtn, modeOpenBtn, presetBtns, OBD_PRESETS, printModeBtn, coolBtn, vehCheckBtn, orientBtn, multiLoopBtn, loopSecBtn, modeHint,
      runBtn, afterCurBtn, retryBtn, markBtn, progTxt, queueBox, status
    };
  }

  function renderHud() {
    if (!IS_TOP) return;
    if (!state.hudOpen) {
      if (hudEl) hudEl.style.display = 'none';
      return;
    }
    createHud();
    hudEl.style.display = 'block';
    ui.body.style.display = miniMode ? 'none' : 'flex';
    hudEl.style.width = miniMode ? '230px' : '352px';

    ui.lastVal.textContent = state.lastPrintedDoc || 'None';
    const readyList = getReadySortedRows();
    const unprintedFails = (state.failedDocs || []).filter((f) => f && !isDocAlreadyPrinted(f.docNo));
    const sess = state.session || {};
    ui.nextVal.textContent = (sess.running && sess.currentDoc) ? sess.currentDoc : (readyList[0] ? readyList[0].docNo : 'Done');
    ui.scanVal.textContent = readyList.length + ' / ' + unprintedFails.length;
    ui.retryBtn.textContent = 'Retry Failed (' + unprintedFails.length + ')';

    const isSilent = (state.settings && state.settings.handleMode) !== 'open_download';
    ui.modeSilentBtn.style.background = isSilent ? '#0f766e' : '#f8fafc';
    ui.modeSilentBtn.style.color = isSilent ? '#fff' : '#334155';
    ui.modeOpenBtn.style.background = !isSilent ? '#1d4ed8' : '#f8fafc';
    ui.modeOpenBtn.style.color = !isSilent ? '#fff' : '#334155';

    const isKioskAuto = !state.settings || state.settings.printMode !== 'wait_dialog';
    const coolSec = Number((state.settings && state.settings.spoolerCooldownSec) || 1.5);
    const copiesNow = Math.max(1, Number((state.settings && state.settings.copies) || 1));
    ui.printModeBtn.textContent = isKioskAuto ? '⚡ Fast Auto (--kiosk)' : '🖨 Wait Print Dialog';
    ui.printModeBtn.style.background = isKioskAuto ? '#0f766e' : '#1d4ed8';
    ui.coolBtn.textContent = 'Gap: ' + coolSec + 's';
    if (ui.presetBtns && Array.isArray(ui.OBD_PRESETS)) {
      ui.OBD_PRESETS.forEach((p) => {
        const b = ui.presetBtns[p.id];
        if (!b) return;
        const active = p.mode === (isKioskAuto ? 'kiosk_auto' : 'wait_dialog') &&
          (p.mode === 'wait_dialog' || (Math.abs(p.gap - coolSec) < 0.15 && p.copies === copiesNow));
        b.style.background = active ? (p.mode === 'wait_dialog' ? '#1d4ed8' : '#0f766e') : '#f8fafc';
        b.style.color = active ? '#fff' : '#334155';
        b.style.borderColor = active ? (p.mode === 'wait_dialog' ? '#1e40af' : '#0f766e') : 'rgba(15,23,42,0.14)';
      });
    }
    if (ui.vehCheckBtn) {
      const vehOn = !state.settings || state.settings.requireVehicleNo !== false;
      ui.vehCheckBtn.textContent = vehOn ? '🚛 Veh: ON' : '🚛 Veh: OFF';
      ui.vehCheckBtn.style.background = vehOn ? '#0f766e' : '#e2e8f0';
      ui.vehCheckBtn.style.color = vehOn ? '#fff' : '#475569';
    }
    if (ui.orientBtn) {
      const isPort = (state.settings && state.settings.orientation) === 'portrait';
      ui.orientBtn.textContent = isPort ? '↕ Portrait' : '↔ Landscape';
      ui.orientBtn.style.background = isPort ? '#4338ca' : '#9a3412';
      ui.orientBtn.style.color = '#fff';
    }
    if (ui.multiLoopBtn) {
      const mlOn = Boolean(state.settings && state.settings.multiLoopEnabled);
      ui.multiLoopBtn.textContent = mlOn ? '🔁 Multi Loop: ON' : '🔁 Multi Loop: OFF';
      ui.multiLoopBtn.style.background = mlOn ? '#0f766e' : '#e2e8f0';
      ui.multiLoopBtn.style.color = mlOn ? '#fff' : '#334155';
    }
    if (ui.loopSecBtn) {
      const ls = Math.max(5, Number((state.settings && state.settings.multiLoopSec) || 10));
      ui.loopSecBtn.textContent = ls + 's';
    }

    const orientTxt = (state.settings && state.settings.orientation) === 'portrait' ? 'Portrait' : 'Landscape';
    const loopTxt = (state.settings && state.settings.multiLoopEnabled) ? (' · Loop ' + (Number(state.settings.multiLoopSec) || 10) + 's') : '';
    ui.modeHint.textContent = isSilent
      ? (isKioskAuto
        ? 'Fast Auto (' + orientTxt + (copiesNow > 1 ? ' · ' + copiesNow + '×' : '') + '): Zero manual Next · ' + coolSec + 's gap' + loopTxt
        : 'Manual Dialog (' + orientTxt + '): Print Preview open rahega. Next ke liye Alt+N' + loopTxt)
      : 'Auto-Open Mode (' + orientTxt + '): Opens PDF & auto-marks Last Printed' + loopTxt;

    const intr = state.interruptedInfo;
    if (intr && intr.docNo) {
      ui.intrBox.style.display = 'flex';
      const remCnt = Array.isArray(intr.remainingQueue) ? intr.remainingQueue.length : 0;
      ui.intrTxt.textContent = '⚠ Interrupted on ' + intr.docNo + ' (' + intr.reason + '). Printer/paper check karein (+ ' + remCnt + ' pending):';
    } else {
      ui.intrBox.style.display = 'none';
    }

    if (sess.running) {
      ui.runBtn.textContent = '⏹ Stop';
      ui.runBtn.style.background = '#dc2626';
      ui.afterCurBtn.style.display = 'inline-block';
      ui.afterCurBtn.textContent = sess.stopAfterCurrent ? '✓ Stopping After' : '⏹ After 1';
      ui.afterCurBtn.style.background = sess.stopAfterCurrent ? '#b45309' : '#fef3c7';
      ui.afterCurBtn.style.color = sess.stopAfterCurrent ? '#fff' : '#92400e';
      ui.markBtn.textContent = (sess.phase === 'WAIT_DIALOG' || sess.phase === 'WAIT_MANUAL_CONFIRM') ? '✓ Printed → Next' : '✓ Mark Current';
      ui.markBtn.style.background = (sess.phase === 'WAIT_MANUAL_CONFIRM' || sess.phase === 'WAIT_DIALOG') ? '#166534' : '#ecfdf5';
      ui.markBtn.style.color = (sess.phase === 'WAIT_MANUAL_CONFIRM' || sess.phase === 'WAIT_DIALOG') ? '#fff' : '#065f46';
      ui.progTxt.style.display = 'block';
      if (sess.phase === 'LOOP_WAIT') {
        ui.progTxt.textContent = '🔁 Loop #' + (sess.loopCount || 1) + ' waiting for new Delivery Notes... (' + (Number(sess.sessionPrintedCount) || 0) + ' printed)';
      } else {
        ui.progTxt.textContent = 'L' + (sess.loopCount || 1) + ' · Running ' + ((Number(sess.idx) || 0) + 1) + '/' + ((sess.queue || []).length) + ' · ' + (sess.currentDoc || '') + ' (' + (sess.phase || '') + ')';
      }
    } else {
      const mlOn = Boolean(state.settings && state.settings.multiLoopEnabled);
      ui.runBtn.textContent = mlOn ? '▶ Multi-Loop' : '▶ Auto-Print';
      ui.runBtn.style.background = mlOn ? '#0f766e' : '#c2410c';
      ui.afterCurBtn.style.display = 'none';
      ui.markBtn.textContent = '✓ Mark Current';
      ui.markBtn.style.background = '#ecfdf5';
      ui.markBtn.style.color = '#065f46';
      ui.progTxt.style.display = 'none';
    }

    while (ui.queueBox.firstChild) ui.queueBox.removeChild(ui.queueBox.firstChild);
    // DESCENDING order so newest/highest Delivery No (e.g. PNL8127495) appears at the TOP!
    const displayRows = scannedRows.slice().sort((a, b) => compareDocs(b.docNo, a.docNo));
    const listToShow = displayRows.slice(0, 150);
    if (listToShow.length === 0) {
      ui.queueBox.appendChild(el('div', 'font-size:9.5px;color:#64748b;padding:4px;', 'Click "Go + Scan" on Manage Output Items for Deliveries.'));
    } else {
      listToShow.forEach((r) => {
        const done = isDocAlreadyPrinted(r.docNo);
        const isCur = sess.running && normDoc(sess.currentDoc) === r.norm;
        const isNext = !sess.running && readyList[0] && readyList[0].norm === r.norm;
        const row = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;padding:3px 5px;border-radius:4px;font-size:9.5px;background:' + (isCur ? '#ffedd5' : (isNext ? '#ecfdf5' : '#fff')) + ';border:1px solid ' + (isCur ? '#fb923c' : (isNext ? '#34d399' : '#e2e8f0')) + ';');
        const vehMiss = Boolean(r.hasVehicleCol && isMissingVehicleToken(r.vehicleNo));
        const left = el('div', 'min-width:0;flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-family:monospace;font-size:9.3px;');
        left.textContent = r.docNo + (r.vehicleNo ? ' · ' + r.vehicleNo : '') + (r.plannedGiDate ? ' · ' + r.plannedGiDate : '');
        row.appendChild(left);
        const rightWrap = el('div', 'display:flex;align-items:center;gap:3px;flex-shrink:0;');
        const badgeTxt = isCur ? 'PRINTING' : (isNext ? 'NEXT' : (vehMiss ? 'NO VEH' : (done ? 'PRINTED' : r.status.toUpperCase())));
        const tag = el('span', 'font-weight:800;font-size:8.2px;padding:1px 4px;border-radius:4px;background:' + (isCur ? '#fed7aa' : (isNext ? '#a7f3d0' : (vehMiss ? '#fee2e2' : (done ? '#dcfce7' : (r.status === 'Completed' ? '#ffedd5' : '#e2e8f0'))))) + ';color:' + (isCur ? '#9a3412' : (isNext ? '#065f46' : (vehMiss ? '#991b1b' : (done ? '#166534' : (r.status === 'Completed' ? '#9a3412' : '#475569'))))) + ';', badgeTxt);
        rightWrap.appendChild(tag);
        if (!done) {
          const quickMark = makeBtn('✓', '#dcfce7', '#166534', () => {
            send({ type: 'OBD_MARK_MANUAL_PRINTED', docNo: r.docNo, meta: r }).then(async (res) => {
              await refreshState();
              const lastNow = (res && res.updated && res.updated.lastPrintedDoc) || state.lastPrintedDoc || r.docNo;
              setStatus('✓ Marked Printed: ' + r.docNo + ' · Last: ' + lastNow);
              renderHud();
            });
          }, 'padding:0px 4px;font-size:8.5px;border-radius:3px;border-color:#86efac;');
          quickMark.title = r.docNo + ' ko PRINTED mark karein & Last Printed update karein';
          rightWrap.appendChild(quickMark);
        }
        row.appendChild(rightWrap);
        ui.queueBox.appendChild(row);
      });
      if (displayRows.length > 150) {
        ui.queueBox.appendChild(el('div', 'font-size:9px;color:#64748b;text-align:center;padding:2px;', '+' + (displayRows.length - 150) + ' older rows'));
      }
    }
    ui.status.textContent = lastStatusText;
  }

  refreshState().then(() => {
    lastObservedPrintedDoc = state.lastPrintedDoc || '';
    if (IS_TOP && state.hudOpen) renderHud();
  });
})();
`;

const EXT_OBD_README_TXT = `GAADIDISPATCH — SAP FIORI DELIVERY NOTE PRINT BOT v1.7
=========================================================
Target SAP App: Manage Output Items for Deliveries (#OutboundDelivery-manageOutputItems)

SETUP:
1. Unzip this folder to a permanent location (e.g. D:\\GaadiDispatch_DeliveryPrint_Bot_v1_7).
2. Open edge://extensions (or chrome://extensions) -> Turn ON Developer mode -> Remove old version -> Load unpacked -> select v1.7 folder.
3. For zero-click silent printing, launch Edge/Chrome with the --kiosk-printing shortcut (included in app Setup Modal).
4. Open SAP S/4HANA Cloud -> Manage Output Items for Deliveries and press Alt+Shift+D.

v1.7 10+ OBD SCROLL & "MORE" COMPLETE-SCAN FIX:
- Auto-expands SAP "More [N/Total]" growing lists and scrolls virtualized/overflow tables during Go+Scan, Auto-Print & Multi Loop so earlier OBDs are never skipped on 10+ OBD batches.
- Auto-scrolls / loads "More" when locating any off-screen Delivery Note before clicking Display.

v1.6 FAST AUTO ENGINE (PRESERVED):
- Default Fast Auto Mode (kiosk_auto + 1.5s gap + auto Last Printed update — NO manual Next!).
- 1-Click Speed Presets: 🚀 1s · ⚡ 1.5s · ✅ 4.5s · 📄 2× Copies · 🖨 Dlg (Manual Print Preview).
- Fast Isolated Iframe Engine: opacity:1, 450ms onload settle, 3× print retry, isolated 25s cleanup (zero page truncation).
- Fast SAP busy barrier (140ms pass when idle) & faster Multi Loop polling (5s / 10s / 15s / 30s / 60s).
- Preserved: Last Printed Mark Fix, Landscape/Portrait Toggle, Descending Delivery No List, Vehicle-No Guard & Powercut Recovery.
`;

export type DeliveryPrintBotVersionId = '1.7' | '1.6';

export interface DeliveryPrintBotVersionMeta {
  id: DeliveryPrintBotVersionId;
  semver: string;
  label: string;
  tag: string;
  note: string;
  fileName: string;
}

export const DELIVERY_PRINT_BOT_VERSIONS: readonly DeliveryPrintBotVersionMeta[] = [
  {
    id: '1.7',
    semver: '1.7.0',
    label: 'v1.7',
    tag: 'Latest',
    note: '10+ OBD auto "More" & table-scroll complete scan (no skipped early OBDs)',
    fileName: 'GaadiDispatch_Fiori_DeliveryPrint_Bot_v1_7.zip',
  },
  {
    id: '1.6',
    semver: '1.6.0',
    label: 'v1.6',
    tag: 'Previous',
    note: 'Fast Auto Engine (1s/1.5s/4.5s/2×/Dlg) + Multi Loop + Landscape/Portrait',
    fileName: 'GaadiDispatch_Fiori_DeliveryPrint_Bot_v1_6.zip',
  },
];

const EXT_OBD_README_V1_6 = `GAADIDISPATCH — SAP FIORI DELIVERY NOTE PRINT BOT v1.6
=========================================================
Target SAP App: Manage Output Items for Deliveries (#OutboundDelivery-manageOutputItems)

SETUP:
1. Unzip this folder to a permanent location (e.g. D:\\GaadiDispatch_DeliveryPrint_Bot_v1_6).
2. Open edge://extensions (or chrome://extensions) -> Turn ON Developer mode -> Load unpacked -> select folder.
3. For zero-click silent printing, launch Edge/Chrome with the --kiosk-printing shortcut (included in app Setup Modal).
4. Open SAP S/4HANA Cloud -> Manage Output Items for Deliveries and press Alt+Shift+D.

v1.6 FAST AUTO ENGINE (BILL PRINT BOT SPEED):
- Default Fast Auto Mode (kiosk_auto + 1.5s gap + auto Last Printed update — NO manual Next!).
- 1-Click Speed Presets: 🚀 1s · ⚡ 1.5s · ✅ 4.5s · 📄 2× Copies · 🖨 Dlg (Manual Print Preview).
- Fast Isolated Iframe Engine: opacity:1, 450ms onload settle, 3× print retry, isolated 25s cleanup (zero page truncation).
- Fast SAP busy barrier (140ms pass when idle) & faster Multi Loop polling (5s / 10s / 15s / 30s / 60s).
- Preserved: Last Printed Mark Fix, Landscape/Portrait Toggle, Descending Delivery No List, Vehicle-No Guard & Powercut Recovery.
`;

function replaceObdExactOnce(src: string, target: string, replacement: string, label: string): string {
  const idx = src.indexOf(target);
  if (idx === -1) {
    throw new Error(`Delivery Print rollback anchor missing: ${label}`);
  }
  return src.slice(0, idx) + replacement + src.slice(idx + target.length);
}

function buildRollbackObdContentV16(contentV17: string): string {
  let c = contentV17;
  c = replaceObdExactOnce(c, 'Deliveries Print Bot v1.7', 'Deliveries Print Bot v1.6', 'v16 header');
  c = replaceObdExactOnce(c, "'v1.7'", "'v1.6'", 'v16 hud badge');
  c = replaceObdExactOnce(
    c,
    `  function parseMoreProgress(elNode) {
    if (!elNode) return null;
    const t = String(elNode.textContent || elNode.getAttribute('aria-label') || '').replace(/\\s+/g, ' ').trim();
    const m = t.match(/\\[?\\s*(\\d+)\\s*\\/\\s*(\\d+)\\s*\\]?/);
    if (m) return { loaded: Number(m[1]) || 0, total: Number(m[2]) || 0 };
    return null;
  }

  function findMoreButton() {
    const cands = document.querySelectorAll(
      '.sapMGrowingListTrigger, [id*="triggerList"], [id*="-trigger"], button, [role="button"], [role="listitem"]'
    );
    for (let i = 0; i < cands.length; i++) {
      const node = cands[i];
      if (!node || (hudEl && hudEl.contains(node)) || !isVisible(node)) continue;
      const txt = String(node.textContent || node.getAttribute('aria-label') || '').replace(/\\s+/g, ' ').trim();
      if (!txt || txt.length > 60) continue;
      if (/show\\s+more\\s+filter|more\\s+option|adapt\\s+filter|more\\s+info/i.test(txt)) continue;
      if (node.classList && node.classList.contains('sapMGrowingListTrigger')) return node;
      if (/^more(?:\\s*\\[?\\s*\\d+\\s*\\/\\s*\\d+\\s*\\]?)?$/i.test(txt) || /^load\\s*more\\b/i.test(txt)) {
        return node;
      }
    }
    return null;
  }

  function getOutputTableRoot() {
    const tables = document.querySelectorAll('table, [role="grid"], [role="treegrid"]');
    let best = null;
    let bestRows = 0;
    for (let ti = 0; ti < tables.length; ti++) {
      const tbl = tables[ti];
      if (hudEl && hudEl.contains(tbl)) continue;
      if (!isVisible(tbl)) continue;
      const cnt = tbl.querySelectorAll('tbody tr, [role="row"]').length;
      if (cnt > bestRows) {
        bestRows = cnt;
        best = tbl;
      }
    }
    return best;
  }

  function findOutputTableScrollContainer(tblEl) {
    const tbl = tblEl || getOutputTableRoot();
    if (!tbl) return null;
    // 1. Check dedicated SAP UI5 GridTable virtual scrollbar sibling (.sapUiTableVSb)
    const uiTblWrap = tbl.closest ? tbl.closest('.sapUiTable, [data-sap-ui-table]') : null;
    if (uiTblWrap) {
      const vsb = uiTblWrap.querySelector('.sapUiTableVSb, .sapUiTableVSbExternal');
      if (vsb && vsb.scrollHeight > vsb.clientHeight + 16 && vsb.clientHeight >= 60) {
        return vsb;
      }
    }
    // 2. Walk up ancestors for scrollable DynamicPage / sap.m.Table container
    let cur = tbl.parentElement;
    for (let step = 0; step < 14 && cur && cur !== document.body && cur !== document.documentElement; step++) {
      if (hudEl && hudEl.contains(cur)) break;
      try {
        const st = window.getComputedStyle(cur);
        const ovY = String(st.overflowY || '').toLowerCase();
        if ((ovY === 'auto' || ovY === 'scroll') && cur.scrollHeight > cur.clientHeight + 24 && cur.clientHeight >= 100) {
          return cur;
        }
      } catch (e) {}
      cur = cur.parentElement;
    }
    return null;
  }

  function mergeScannedDeliveryRows(byNorm, rowsList) {
    if (!Array.isArray(rowsList)) return 0;
    let added = 0;
    for (let i = 0; i < rowsList.length; i++) {
      const r = rowsList[i];
      if (!r || !r.norm) continue;
      if (!byNorm.has(r.norm)) added += 1;
      byNorm.set(r.norm, r);
    }
    return added;
  }

  let scanAllInProgress = false;
  async function scanAllDeliveryOutputRows(statusPrefix) {
    const initial = scanDeliveryOutputTable();
    if (scanAllInProgress) return initial;
    scanAllInProgress = true;
    const byNorm = new Map();
    mergeScannedDeliveryRows(byNorm, initial);
    const label = statusPrefix || '[Scan All]';
    try {
      // 1. Expand SAP "More [N/Total]" growing list button if present (loads all rows > 10/20!)
      for (let clickIdx = 0; clickIdx < 25; clickIdx++) {
        const moreBtn = findMoreButton();
        if (!moreBtn) break;
        const prog = parseMoreProgress(moreBtn);
        const prevCount = byNorm.size;
        setStatus(label + ' Loading more Delivery Notes' + (prog && prog.total > 0 ? (' (' + prog.loaded + '/' + prog.total + ')') : '') + '...');
        try { moreBtn.scrollIntoView({ block: 'center', behavior: 'instant' }); } catch (e) {}
        sapClick(moreBtn);
        const innerTrig = moreBtn.querySelector ? moreBtn.querySelector('.sapMGrowingListTriggerText, .sapMSLITitleOnly, button, [role="button"]') : null;
        if (innerTrig && innerTrig !== moreBtn) {
          sapClick(innerTrig);
        }
        const waitStart = Date.now();
        let grew = false;
        while (Date.now() - waitStart < 6000) {
          await delay(260);
          if (isSapBusyOverlayVisible()) continue;
          const nowRows = scanDeliveryOutputTable();
          const added = mergeScannedDeliveryRows(byNorm, nowRows);
          if (added > 0) {
            grew = true;
            await delay(160);
            mergeScannedDeliveryRows(byNorm, scanDeliveryOutputTable());
            break;
          }
          if (!findMoreButton() && Date.now() - waitStart > 900) break;
        }
        if (!grew && byNorm.size === prevCount && !findMoreButton()) break;
        if (!grew && byNorm.size === prevCount) break;
      }

      // 2. Scroll through virtualized/overflow output table (sap.ui.table.Table / sap.m.Table) so off-screen rows are captured!
      const scrollBox = findOutputTableScrollContainer();
      if (scrollBox && scrollBox.scrollHeight > scrollBox.clientHeight + 24) {
        const origTop = scrollBox.scrollTop || 0;
        const maxTop = Math.max(0, scrollBox.scrollHeight - scrollBox.clientHeight);
        const stepPx = Math.max(120, Math.floor(scrollBox.clientHeight * 0.72));
        if (origTop > 0) {
          scrollBox.scrollTop = 0;
          try { scrollBox.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
          await delay(200);
          mergeScannedDeliveryRows(byNorm, scanDeliveryOutputTable());
        }
        let prevTop = scrollBox.scrollTop;
        let idleBottomHops = 0;
        for (let hop = 0; hop < 35; hop++) {
          const curMax = Math.max(0, scrollBox.scrollHeight - scrollBox.clientHeight);
          if (scrollBox.scrollTop >= curMax - 4) {
            // Brief check for growingScrollToLoad adding new rows at bottom
            const moreBottom = findMoreButton();
            if (moreBottom) {
              sapClick(moreBottom);
              await delay(450);
              const addedMore = mergeScannedDeliveryRows(byNorm, scanDeliveryOutputTable());
              if (addedMore > 0) { idleBottomHops = 0; continue; }
            }
            if (idleBottomHops >= 1) break;
            idleBottomHops += 1;
            await delay(260);
            const addedLazy = mergeScannedDeliveryRows(byNorm, scanDeliveryOutputTable());
            if (addedLazy === 0 && scrollBox.scrollHeight <= prevTop + scrollBox.clientHeight + 24) break;
            continue;
          }
          prevTop = scrollBox.scrollTop;
          scrollBox.scrollTop = Math.min(curMax, prevTop + stepPx);
          try { scrollBox.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
          await delay(240);
          if (isSapBusyOverlayVisible()) await waitForSapSettled(8000, label);
          mergeScannedDeliveryRows(byNorm, scanDeliveryOutputTable());
          if (scrollBox.scrollTop <= prevTop + 2 && scrollBox.scrollTop >= maxTop - 4) break;
        }
        // Reset cleanly back to top
        scrollBox.scrollTop = 0;
        try { scrollBox.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
        await delay(180);
        mergeScannedDeliveryRows(byNorm, scanDeliveryOutputTable());
      }
    } finally {
      scanAllInProgress = false;
    }
    const merged = Array.from(byNorm.values());
    if (merged.length > 0) scannedRows = merged;
    return scannedRows;
  }

  async function locateRowWithScrollOrMore(docNo) {
    let found = findRowForDocNo(docNo);
    if (found) return found;

    // 1. Scroll through output table container (handles virtualized rows beyond first ~10 visible!)
    const scrollBox = findOutputTableScrollContainer();
    if (scrollBox && scrollBox.scrollHeight > scrollBox.clientHeight + 24) {
      const stepPx = Math.max(120, Math.floor(scrollBox.clientHeight * 0.72));
      scrollBox.scrollTop = 0;
      try { scrollBox.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
      await delay(180);
      found = findRowForDocNo(docNo);
      if (found) return found;
      for (let hop = 0; hop < 35; hop++) {
        const curMax = Math.max(0, scrollBox.scrollHeight - scrollBox.clientHeight);
        if (scrollBox.scrollTop >= curMax - 4) break;
        const prevTop = scrollBox.scrollTop;
        scrollBox.scrollTop = Math.min(curMax, prevTop + stepPx);
        try { scrollBox.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
        await delay(220);
        if (isSapBusyOverlayVisible()) await waitForSapSettled(8000, '[Find Row]');
        found = findRowForDocNo(docNo);
        if (found) return found;
        if (scrollBox.scrollTop <= prevTop + 2) break;
      }
    }

    // 2. If still not found, expand "More" button (in case SAP reset list page size after refresh)
    for (let m = 0; m < 15; m++) {
      const moreBtn = findMoreButton();
      if (!moreBtn) break;
      try { moreBtn.scrollIntoView({ block: 'center', behavior: 'instant' }); } catch (e) {}
      sapClick(moreBtn);
      await delay(380);
      if (isSapBusyOverlayVisible()) await waitForSapSettled(8000, '[Load More]');
      found = findRowForDocNo(docNo);
      if (found) return found;
    }

    return findRowForDocNo(docNo);
  }\n\n`,
    '',
    'v16 scroll helpers'
  );
  c = replaceObdExactOnce(
    c,
    `    // Poll cleanly in case SAP UI5 table is still rendering rows, then auto-scroll / expand "More" if row is off-screen
    let found = findRowForDocNo(docNo);
    if (!found) {
      for (let w = 0; w < 6; w++) {
        await delay(400);
        found = findRowForDocNo(docNo);
        if (found) break;
      }
    }
    if (!found) {
      found = await locateRowWithScrollOrMore(docNo);
    }`,
    `    // Poll cleanly in case SAP UI5 table is still rendering rows
    let found = findRowForDocNo(docNo);
    if (!found) {
      for (let w = 0; w < 10; w++) {
        await delay(500);
        found = findRowForDocNo(docNo);
        if (found) break;
      }
    }`,
    'v16 runCurrentDoc'
  );
  c = replaceObdExactOnce(c, "await scanAllDeliveryOutputRows('[Loop Scan]');", 'scanDeliveryOutputTable();', 'v16 loop');
  c = replaceObdExactOnce(c, "const all = await scanAllDeliveryOutputRows('[Auto-Print Scan]');", 'const all = scanDeliveryOutputTable();', 'v16 startAuto');
  c = replaceObdExactOnce(c, "const list = await scanAllDeliveryOutputRows('[Sync All]');", 'const list = scanDeliveryOutputTable();', 'v16 scanBtn');
  return c;
}

export function buildFioriDeliveryPrintExtensionFiles(version: DeliveryPrintBotVersionId = '1.7'): {
  fileName: string;
  files: Array<{ path: string; data: string | Uint8Array }>;
} {
  let manifestJson = EXT_OBD_MANIFEST_JSON;
  let backgroundJs = EXT_OBD_BACKGROUND_JS;
  let pageHookJs = EXT_OBD_PAGE_HOOK_JS;
  let popupHtml = EXT_OBD_POPUP_HTML;
  let contentJs = EXT_OBD_CONTENT_JS;
  let readmeTxt = EXT_OBD_README_TXT;
  let fileName = 'GaadiDispatch_Fiori_DeliveryPrint_Bot_v1_7.zip';

  if (version === '1.6') {
    contentJs = buildRollbackObdContentV16(contentJs);
    manifestJson = JSON.stringify(
      {
        ...JSON.parse(EXT_OBD_MANIFEST_JSON),
        version: '1.6.0',
        description:
          'Edge & Chrome SAP S/4HANA Cloud Manage Output Items for Deliveries Auto-Print Bot v1.6: Bill-Print-Bot Fast Auto Engine (1s/1.5s/4.5s/2x Presets), Zero Manual Next, Multi Loop, Landscape/Portrait, Descending List & Vehicle-No Guard.',
      },
      null,
      2
    );
    backgroundJs = backgroundJs.replace('Delivery Note Print Bot v1.7', 'Delivery Note Print Bot v1.6');
    pageHookJs = pageHookJs.replace('Delivery Note Print Bot v1.7', 'Delivery Note Print Bot v1.6');
    popupHtml = popupHtml.replace('v1.7', 'v1.6');
    readmeTxt = EXT_OBD_README_V1_6;
    fileName = 'GaadiDispatch_Fiori_DeliveryPrint_Bot_v1_6.zip';
  }

  return {
    fileName,
    files: [
      { path: 'manifest.json', data: manifestJson },
      { path: 'background.js', data: backgroundJs },
      { path: 'page_hook.js', data: pageHookJs },
      { path: 'popup.html', data: EXT_OBD_POPUP_HTML === popupHtml ? EXT_OBD_POPUP_HTML : popupHtml },
      { path: 'popup.css', data: EXT_OBD_POPUP_CSS },
      { path: 'popup.js', data: EXT_OBD_POPUP_JS },
      { path: 'content.js', data: contentJs },
      { path: 'icon.png', data: base64ToUint8ArrayObd(EXT_OBD_ICON_B64) },
      { path: 'README_SETUP.txt', data: readmeTxt },
    ],
  };
}

export async function downloadFioriDeliveryPrintExtensionZip(
  version: DeliveryPrintBotVersionId = '1.7'
): Promise<string> {
  const { fileName, files } = buildFioriDeliveryPrintExtensionFiles(version);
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
