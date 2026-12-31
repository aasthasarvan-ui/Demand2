import { createZipArchiveBlob } from './simpleZip';

export type SapSyncReportType = 'pending_orders' | 'fg_stock' | 'billing_obd';

export interface SapSyncDatasetPayload {
  batchId: string;
  reportType: SapSyncReportType;
  reportLabel: string;
  sourceTitle?: string;
  sourceUrl?: string;
  capturedAtIso: string;
  headers: string[];
  rows: string[][];
  rowCount: number;
  colCount: number;
}

export interface SapSyncBotLiveStatus {
  app: 'SAP_SYNC';
  version?: string;
  scanning: boolean;
  phase: string;
  scheduleMinutes?: number;
  nextRunAt?: number;
  lastCycleMsg?: string;
  lastReportType?: SapSyncReportType | string;
  lastRowCount?: number;
  lastSyncedAt?: string;
  capturedSlots?: {
    pending_orders?: number;
    fg_stock?: number;
    billing_obd?: number;
  };
  updatedAt?: number;
}

export const SAP_SYNC_PAYLOAD_KEY = 'gd_sap_sync_bot_payload_v1';
export const SAP_SYNC_LIVE_STATUS_KEY = 'gd_sync_bot_live_status_v1';

const csvEscapeCell = (value: unknown): string => {
  const s = String(value === null || value === undefined ? '' : value);
  if (/[",\r\n]/.test(s)) {
    return '"' + s.replace(/"/g, '""') + '"';
  }
  return s;
};

export function buildCsvFileFromSapSyncPayload(payload: SapSyncDatasetPayload): File {
  const headerLine = (payload.headers || []).map(csvEscapeCell).join(',');
  const bodyLines = (payload.rows || []).map((row) =>
    (Array.isArray(row) ? row : []).map(csvEscapeCell).join(',')
  );
  const csvContent = '\uFEFF' + [headerLine, ...bodyLines].join('\r\n');
  const prefix =
    payload.reportType === 'fg_stock'
      ? 'SAP_MB52_AutoSync'
      : payload.reportType === 'billing_obd'
      ? 'SAP_VL06O_AutoSync'
      : 'SAP_VA05_AutoSync';
  const stamp = new Date().toISOString().slice(0, 19).replace(/[:T]/g, '-');
  return new File([csvContent], `${prefix}_${stamp}.csv`, {
    type: 'text/csv;charset=utf-8',
  });
}

const EXT_SYNC_ICON_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAQklEQVR4nO3XwQ0AEBREQR046kFxjtqnBhK+yGzy7nPdlEsdkaV3AL3dDQAAYAWwOwAAAAAAgH8ARwIAAHjvnAY1AVMmv1Fzj3tHAAAAAElFTkSuQmCC';

function base64ToUint8ArraySync(b64: string): Uint8Array {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

const EXT_SYNC_MANIFEST_JSON = JSON.stringify(
  {
    manifest_version: 3,
    name: 'GaadiDispatch SAP Fiori Auto-Sync Bot (VA05/MB52/VL06O)',
    version: '1.4.0',
    description:
      'Edge & Chrome SAP HANA Fiori Auto-Sync Bot v1.4: Smart Dual-Tab Cycle (Stock Multiple Material stock.xlsx + Pending Order va05.xlsx) with AI Studio/Iframe Direct Sync + Filter-Safe Smart Go + Export Overflow Support.',
    icons: {
      '32': 'icon.png',
      '48': 'icon.png',
      '128': 'icon.png',
    },
    permissions: ['storage', 'tabs', 'activeTab', 'scripting', 'notifications', 'alarms', 'downloads'],
    host_permissions: ['<all_urls>'],
    background: {
      service_worker: 'background.js',
    },
    action: {
      default_title: 'GaadiDispatch SAP Auto-Sync Bot v1.4 (Alt+Shift+Y)',
      default_popup: 'popup.html',
    },
    commands: {
      'toggle-sync-hud': {
        suggested_key: {
          default: 'Alt+Shift+Y',
          mac: 'Alt+Shift+Y',
        },
        description: 'Open or close SAP Auto-Sync Bot panel',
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

const EXT_SYNC_BACKGROUND_JS = `// GaadiDispatch SAP Fiori Auto-Sync Bot v1.4 — Service Worker
const KEY_SLOTS = 'gd_sync_slots_v1';
const KEY_SETTINGS = 'gd_sync_settings_v1';
const KEY_HUD_TABS = 'gd_sync_hud_tabs_v1';
const KEY_LIVE_STATUS = 'gd_sync_live_status_v1';
const KEY_PENDING_PUSH = 'gd_sync_pending_push_v1';
const KEY_LAST_SYNCED_IDS = 'gd_sync_synced_batch_ids_v1';
const KEY_CAL = 'gd_sync_calibration_v1';
const KEY_SCHEDULE = 'gd_sync_schedule_v1';
const KEY_EXPORT_WIN = 'gd_sync_export_window_v1';
const ALARM_HOURLY = 'gd_sap_hourly_sync_alarm_v1';

const DEFAULT_SETTINGS = {
  theme: 'light',
  density: 'compact',
  opacity: 100,
  dockSide: 'right',
  miniMode: false,
  hudWidth: 440,
  hudHeight: 0,
};

const DEFAULT_SCHEDULE = {
  intervalMinutes: 0, // 0 = off, 15, 30, 60
  postGoWaitSec: 13, // 10 - 20s wait after clicking Go before opening Excel Export dropdown
  reloadBeforeGo: false, // false = Smart Mode (click Go directly if already loaded so filters stay intact; only reload if Go missing)
  // Job 1: Pending Order (VA05)
  targetTabId: 0,
  targetUrlHint: '',
  targetTitle: '',
  overwriteFilename: 'va05.xlsx',
  // Job 2: Stock - Multiple Materials (MB52 / F1595)
  stockTabId: 0,
  stockUrlHint: '',
  stockTitle: '',
  stockFilename: 'stock.xlsx',
  // Common
  subfolder: 'SAP_Sync',
  autoExportClick: true,
  autoDirectSync: true,
  nextRunAt: 0,
  lastRunAt: 0,
  lastCycleMsg: '',
};

let activeExportWindowMem = null;

function sanitizeSubfolder(raw) {
  if (raw === '' || raw === null) return '';
  const s = String(raw || '')
    .replace(/[\\\\:*?"<>|.]+/g, '_')
    .replace(/^\\/+|\\/+$/g, '')
    .trim();
  return s;
}

function sanitizeFileName(raw, fallback) {
  let s = String(raw || fallback || 'va05.xlsx')
    .replace(/[\\\\/:*?"<>|]+/g, '_')
    .trim();
  if (!s) s = fallback || 'va05.xlsx';
  if (!/\\.(xlsx|xls|csv)$/i.test(s)) {
    s = s + '.xlsx';
  }
  return s;
}

function getSyncState(cb) {
  chrome.storage.local.get(
    [KEY_SLOTS, KEY_SETTINGS, KEY_HUD_TABS, KEY_LIVE_STATUS, KEY_PENDING_PUSH, KEY_LAST_SYNCED_IDS, KEY_CAL, KEY_SCHEDULE],
    (res) => {
      cb({
        slots: res[KEY_SLOTS] && typeof res[KEY_SLOTS] === 'object' ? res[KEY_SLOTS] : {},
        settings: Object.assign({}, DEFAULT_SETTINGS, res[KEY_SETTINGS] || {}),
        hudTabs: res[KEY_HUD_TABS] || {},
        liveStatus: res[KEY_LIVE_STATUS] || null,
        pendingPush: Array.isArray(res[KEY_PENDING_PUSH]) ? res[KEY_PENDING_PUSH] : [],
        syncedIds: res[KEY_LAST_SYNCED_IDS] || {},
        calibration: res[KEY_CAL] && typeof res[KEY_CAL] === 'object' ? res[KEY_CAL] : {},
        schedule: Object.assign({}, DEFAULT_SCHEDULE, res[KEY_SCHEDULE] || {}),
      });
    }
  );
}

function buildSyncLiveStatus(st, overrides) {
  const slots = st.slots || {};
  const sch = st.schedule || DEFAULT_SCHEDULE;
  const base = {
    app: 'SAP_SYNC',
    version: '1.4.0',
    scanning: false,
    phase: 'IDLE',
    scheduleMinutes: Number(sch.intervalMinutes) || 0,
    nextRunAt: Number(sch.nextRunAt) || 0,
    lastCycleMsg: sch.lastCycleMsg || '',
    lastReportType: (st.liveStatus && st.liveStatus.lastReportType) || '',
    lastRowCount: (st.liveStatus && st.liveStatus.lastRowCount) || 0,
    lastSyncedAt: (st.liveStatus && st.liveStatus.lastSyncedAt) || '',
    capturedSlots: {
      pending_orders: slots.pending_orders ? slots.pending_orders.rowCount || 0 : 0,
      fg_stock: slots.fg_stock ? slots.fg_stock.rowCount || 0 : 0,
      billing_obd: slots.billing_obd ? slots.billing_obd.rowCount || 0 : 0,
    },
    updatedAt: Date.now(),
  };
  return Object.assign(base, overrides || {});
}

function broadcastToTabs(payload) {
  chrome.tabs.query({}, (tabs) => {
    for (let i = 0; i < tabs.length; i++) {
      const t = tabs[i];
      if (!t || !t.id) continue;
      if (t.url && /^(chrome|edge|about):/i.test(t.url)) continue;
      chrome.tabs.sendMessage(t.id, payload, () => {
        void chrome.runtime.lastError;
      });
    }
  });
}

function broadcastLiveStatus(overrides) {
  getSyncState((st) => {
    const status = buildSyncLiveStatus(st, overrides);
    chrome.storage.local.set({ [KEY_LIVE_STATUS]: status }, () => {
      broadcastToTabs({ type: 'GD_SYNC_PUSH_LIVE_STATUS', status });
    });
  });
}

function updateSchedulePatch(patch, cb) {
  getSyncState((st) => {
    const nextSch = Object.assign({}, st.schedule, patch || {});
    chrome.storage.local.set({ [KEY_SCHEDULE]: nextSch }, () => {
      broadcastToTabs({ type: 'GD_SYNC_SCHEDULE_UPDATED', schedule: nextSch });
      broadcastLiveStatus({
        scheduleMinutes: Number(nextSch.intervalMinutes) || 0,
        nextRunAt: Number(nextSch.nextRunAt) || 0,
        lastCycleMsg: nextSch.lastCycleMsg || '',
      });
      if (cb) cb(nextSch);
    });
  });
}

function applyAlarmForSchedule(sch) {
  chrome.alarms.clear(ALARM_HOURLY, () => {
    const mins = Number(sch.intervalMinutes) || 0;
    if (mins > 0) {
      chrome.alarms.create(ALARM_HOURLY, { periodInMinutes: mins });
    }
  });
}

// Re-sync Chrome Download overwrite for SAP Excel Export
chrome.downloads.onDeterminingFilename.addListener((downloadItem, suggest) => {
  const checkAndSuggest = (win) => {
    if (!win || !win.expiresAt || Date.now() > win.expiresAt) {
      suggest();
      return;
    }
    const rawName = String(downloadItem.filename || '').toLowerCase();
    const mime = String(downloadItem.mime || '').toLowerCase();
    const isSpreadsheet =
      /\\.(xlsx?|csv)$/.test(rawName) ||
      mime.includes('spreadsheet') ||
      mime.includes('excel') ||
      mime.includes('csv') ||
      mime.includes('octet-stream');
    if (!isSpreadsheet) {
      suggest();
      return;
    }
    const folder = sanitizeSubfolder(win.subfolder);
    let targetName = sanitizeFileName(win.filename, 'VA05_Pending.xlsx');
    if (rawName.endsWith('.csv') && targetName.toLowerCase().endsWith('.xlsx')) {
      targetName = targetName.replace(/\\.xlsx$/i, '.csv');
    } else if (rawName.endsWith('.xls') && targetName.toLowerCase().endsWith('.xlsx')) {
      targetName = targetName.replace(/\\.xlsx$/i, '.xls');
    }
    const finalPath = folder ? folder + '/' + targetName : targetName;
    activeExportWindowMem = null;
    chrome.storage.local.remove(KEY_EXPORT_WIN);
    updateSchedulePatch({
      lastCycleMsg: 'File overwritten: ' + finalPath + ' (' + new Date().toLocaleTimeString() + ')',
    });
    suggest({ filename: finalPath, conflictAction: 'overwrite' });
  };

  if (activeExportWindowMem && activeExportWindowMem.expiresAt > Date.now()) {
    checkAndSuggest(activeExportWindowMem);
    return true;
  }

  chrome.storage.local.get([KEY_EXPORT_WIN], (res) => {
    const win = res && res[KEY_EXPORT_WIN];
    checkAndSuggest(win);
  });
  return true;
});

function sleepMs(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function isNonSapOrAppTab(tab) {
  if (!tab || !tab.url) return true;
  const u = String(tab.url || '');
  const t = String(tab.title || '');
  if (/^(chrome|edge|about|devtools|chrome-extension|extension):/i.test(u)) return true;
  if (/gaadidispatch|run\\.app|localhost|127\\.0\\.0\\.1|aistudio\\.google\\.com|firebaseapp\\.com|web\\.app/i.test(u + ' ' + t)) {
    return !/s4hana|sap\\.com|sap\\.corp/i.test(u);
  }
  return false;
}

function isLikelySapTab(tab) {
  if (!tab || !tab.url || isNonSapOrAppTab(tab)) return false;
  return /s4hana|sap\\.com|sap\\.corp|fiori|webgui|nwbc/i.test((tab.url || '') + ' ' + (tab.title || ''));
}

function resolveJobTab(tabIdPref, urlHintPref, fallbackRegex, excludeTabId) {
  return new Promise((resolve) => {
    const tryById = Number(tabIdPref) || 0;
    const findByPattern = () => {
      chrome.tabs.query({}, (tabs) => {
        const hint = String(urlHintPref || '').toLowerCase();
        if (hint && hint.length >= 6 && !/^#?shell-home$/i.test(hint)) {
          const hit = tabs.find(
            (t) =>
              t &&
              t.id !== excludeTabId &&
              !isNonSapOrAppTab(t) &&
              t.url &&
              t.url.toLowerCase().includes(hint)
          );
          if (hit) {
            resolve(hit);
            return;
          }
        }
        if (fallbackRegex) {
          const sapHit = tabs.find(
            (t) =>
              t &&
              t.id !== excludeTabId &&
              !isNonSapOrAppTab(t) &&
              t.url &&
              fallbackRegex.test((t.url || '') + ' ' + (t.title || ''))
          );
          if (sapHit) {
            resolve(sapHit);
            return;
          }
        }
        resolve(null);
      });
    };

    if (tryById > 0 && tryById !== excludeTabId) {
      chrome.tabs.get(tryById, (tab) => {
        if (chrome.runtime.lastError || !tab || isNonSapOrAppTab(tab)) {
          findByPattern();
        } else {
          resolve(tab);
        }
      });
    } else {
      findByPattern();
    }
  });
}

function reloadTabAndWait(tabId) {
  return new Promise((resolve) => {
    let finished = false;
    const done = (ok) => {
      if (finished) return;
      finished = true;
      chrome.tabs.onUpdated.removeListener(onUpd);
      resolve(ok);
    };
    const onUpd = (id, info) => {
      if (id === tabId && info.status === 'complete') {
        done(true);
      }
    };
    chrome.tabs.onUpdated.addListener(onUpd);
    chrome.tabs.reload(tabId, { bypassCache: false }, () => {
      if (chrome.runtime.lastError) {
        done(false);
      }
    });
    setTimeout(() => done(false), 42000);
  });
}

function pingFramesInTab(tabId, msgType, extra, waitMs) {
  return new Promise((resolve) => {
    const reqId = 'p_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6);
    const hits = [];
    const listener = (msg) => {
      if (msg && msg.type === 'FRAME_STEP_ACK' && msg.reqId === reqId) {
        hits.push(msg);
      }
    };
    chrome.runtime.onMessage.addListener(listener);
    chrome.tabs.sendMessage(
      tabId,
      Object.assign({ type: msgType, reqId }, extra || {}),
      () => {
        void chrome.runtime.lastError;
      }
    );
    setTimeout(() => {
      chrome.runtime.onMessage.removeListener(listener);
      resolve(hits);
    }, waitMs || 550);
  });
}

function pushPayloadsToApp(payloads) {
  return new Promise((resolve) => {
    if (!Array.isArray(payloads) || payloads.length === 0) {
      resolve(false);
      return;
    }
    getSyncState((st) => {
      const orderRank = { fg_stock: 1, pending_orders: 2, billing_obd: 3 };
      const sorted = payloads.slice().sort((a, b) => (orderRank[a.reportType] || 9) - (orderRank[b.reportType] || 9));
      const nowIso = new Date().toISOString();
      const nextSlots = Object.assign({}, st.slots);
      for (const p of sorted) nextSlots[p.reportType] = p;
      chrome.storage.local.set(
        {
          [KEY_SLOTS]: nextSlots,
          [KEY_PENDING_PUSH]: sorted,
        },
        () => {
          const last = sorted[sorted.length - 1];
          broadcastLiveStatus({
            scanning: false,
            phase: 'SYNCED',
            lastReportType: last.reportType,
            lastRowCount: last.rowCount || 0,
            lastSyncedAt: nowIso,
          });
          broadcastToTabs({ type: 'GD_SYNC_SLOTS_UPDATED', slots: nextSlots });
          broadcastToTabs({ type: 'GD_SYNC_DELIVER_TO_APP', payloads: sorted });
          resolve(true);
        }
      );
    });
  });
}

async function executeSingleSapJob(jobSpec, sch) {
  const { label, reportType, tabId, filename, fallbackFilename, goCal, exportCal } = jobSpec;
  const calObj = { goBtn: goCal || null, exportBtn: exportCal || null };

  // Smart mode: first check if SAP tab is already loaded & Go button is live (keeps Fiori Plant/SLoc filters intact!)
  let goReady = false;
  if (!sch.reloadBeforeGo) {
    updateSchedulePatch({
      lastCycleMsg: '[' + label + '] 1/5 SAP tab check ho raha hai (Smart Go)...',
    });
    const quickHits = await pingFramesInTab(tabId, 'FRAME_PING_READY', { cal: calObj }, 650);
    goReady = quickHits.some((h) => h.goFound);
    if (quickHits.some((h) => h.dismissedError)) {
      await sleepMs(1400);
      const retryHits = await pingFramesInTab(tabId, 'FRAME_PING_READY', { cal: calObj }, 650);
      goReady = retryHits.some((h) => h.goFound);
    }
  }

  if (sch.reloadBeforeGo || !goReady) {
    updateSchedulePatch({
      lastCycleMsg: '[' + label + '] 1/5 SAP tab reload ho raha hai...',
    });
    broadcastLiveStatus({ scanning: true, phase: 'RELOADING_TAB' });

    await reloadTabAndWait(tabId);
    await sleepMs(2200);

    for (let attempt = 0; attempt < 35; attempt++) {
      const hits = await pingFramesInTab(tabId, 'FRAME_PING_READY', { cal: calObj }, 600);
      if (hits.some((h) => h.goFound)) {
        goReady = true;
        break;
      }
      if (hits.some((h) => h.dismissedError)) await sleepMs(1200);
      else await sleepMs(750);
    }

    if (!goReady) {
      await reloadTabAndWait(tabId);
      await sleepMs(3000);
      const finalPing = await pingFramesInTab(tabId, 'FRAME_PING_READY', { cal: calObj }, 650);
      goReady = finalPing.some((h) => h.goFound);
    }
  }

  const waitSec = Math.max(8, Math.min(25, Number(sch.postGoWaitSec) || 13));
  updateSchedulePatch({ lastCycleMsg: '[' + label + '] 2/5 Go click + ' + waitSec + 's load wait...' });
  broadcastLiveStatus({ scanning: true, phase: 'CLICKING_GO' });

  const goClicks = await pingFramesInTab(tabId, 'FRAME_CLICK_GO', { cal: calObj }, 650);
  const clickedGo = goClicks.some((h) => h.clicked);

  const minWaitMs = (clickedGo ? waitSec : 3) * 1000;
  const waitStart = Date.now();
  while (true) {
    const elapsed = Date.now() - waitStart;
    const busyHits = await pingFramesInTab(tabId, 'FRAME_CHECK_BUSY', {}, 450);
    const anyBusy = busyHits.some((h) => h.busy);
    if (elapsed >= minWaitMs && (!anyBusy || elapsed >= minWaitMs + 12000)) {
      break;
    }
    await sleepMs(1000);
  }
  await sleepMs(500);

  let syncedRowsCount = 0;
  if (sch.autoDirectSync) {
    updateSchedulePatch({ lastCycleMsg: '[' + label + '] 3/5 Table scan -> GaadiDispatch live sync...' });
    broadcastLiveStatus({ scanning: true, phase: 'SCROLL_SCAN' });
    const best = await scanTabAllFrames(tabId, true, reportType);
    if (best && best.rowCount > 0) {
      syncedRowsCount = best.rowCount;
      await pushPayloadsToApp([best]);
    }
  }

  let exportTriggered = false;
  let exportConfirmed = false;
  const targetFolder = sanitizeSubfolder(sch.subfolder);
  const targetFile = sanitizeFileName(filename, fallbackFilename);
  const displayPath = targetFolder ? targetFolder + '/' + targetFile : targetFile;

  if (sch.autoExportClick) {
    updateSchedulePatch({
      lastCycleMsg: '[' + label + '] 4/5 Excel Export click -> ' + displayPath,
    });
    broadcastLiveStatus({ scanning: true, phase: 'EXPORTING' });
    const expWin = {
      subfolder: targetFolder,
      filename: targetFile,
      expiresAt: Date.now() + 45000,
    };
    activeExportWindowMem = expWin;
    await new Promise((r) => chrome.storage.local.set({ [KEY_EXPORT_WIN]: expWin }, r));

    const expHits = await pingFramesInTab(tabId, 'FRAME_CLICK_EXPORT', { cal: calObj }, 850);
    exportTriggered = expHits.some((h) => h.clicked);

    if (exportTriggered) {
      let menuClicked = false;
      let dialogAlreadyOpen = false;
      for (let mTry = 0; mTry < 8; mTry++) {
        if (!activeExportWindowMem) break; // direct download already intercepted!
        await sleepMs(400);
        const menuHits = await pingFramesInTab(tabId, 'FRAME_CLICK_EXPORT_AS_MENU', {}, 450);
        if (menuHits.some((h) => h.clickedMenu)) {
          menuClicked = true;
          break;
        }
        if (menuHits.some((h) => h.dialogAlreadyOpen)) {
          dialogAlreadyOpen = true;
          break;
        }
      }

      if (menuClicked || dialogAlreadyOpen) {
        updateSchedulePatch({
          lastCycleMsg: '[' + label + '] 5/5 Export confirm -> ' + displayPath,
        });
        for (let dTry = 0; dTry < 10; dTry++) {
          if (!activeExportWindowMem) {
            exportConfirmed = true;
            break;
          }
          await sleepMs(450);
          const dlgHits = await pingFramesInTab(tabId, 'FRAME_CLICK_EXPORT_CONFIRM', {}, 500);
          if (dlgHits.some((h) => h.clicked)) {
            exportConfirmed = true;
            break;
          }
        }
      }

      // Wait up to 7s for download handoff before starting next job so filenames never collide
      for (let dlW = 0; dlW < 14; dlW++) {
        if (!activeExportWindowMem) {
          exportConfirmed = true;
          break;
        }
        await sleepMs(500);
      }
    }

    if (activeExportWindowMem && activeExportWindowMem.filename === targetFile) {
      activeExportWindowMem = null;
      chrome.storage.local.remove(KEY_EXPORT_WIN);
    }
  }

  return {
    label,
    displayPath,
    goReady,
    clickedGo,
    syncedRowsCount,
    exportTriggered,
    exportConfirmed,
  };
}

let cycleRunning = false;

async function runFullSyncCycle(tabIdOverride) {
  if (cycleRunning) return { ok: false, error: 'Cycle already running' };
  cycleRunning = true;
  try {
    const st = await new Promise((res) => getSyncState(res));
    const sch = st.schedule || DEFAULT_SCHEDULE;
    const cal = st.calibration || {};
    const mins = Number(sch.intervalMinutes) || 0;
    const nextRunAt = mins > 0 ? Date.now() + mins * 60000 : 0;

    updateSchedulePatch({ lastRunAt: Date.now(), nextRunAt });

    const jobs = [];
    let stockTab = await resolveJobTab(
      sch.stockTabId,
      sch.stockUrlHint,
      /materialstock|multiple.?material|mb52|managestock|mmbe|stock\\s*-\\s*multiple/i,
      0
    );
    let pendingTab = await resolveJobTab(
      sch.targetTabId,
      sch.targetUrlHint,
      /va05|pending.?order|salesorder|list.?of.?sales/i,
      stockTab ? stockTab.id : 0
    );

    if (!stockTab && !pendingTab && tabIdOverride > 0) {
      const candidateTab = await new Promise((res) =>
        chrome.tabs.get(tabIdOverride, (tab) => res(chrome.runtime.lastError ? null : tab))
      );
      if (candidateTab && candidateTab.id && !isNonSapOrAppTab(candidateTab)) {
        const isStockTab = /stock|multiple.?material|mb52|managestock|mmbe/i.test(
          (candidateTab.url || '') + ' ' + (candidateTab.title || '')
        );
        if (isStockTab) stockTab = candidateTab;
        else pendingTab = candidateTab;
      }
    }

    if (!stockTab && !pendingTab) {
      // Auto-fallback: check any open SAP Fiori tab in browser
      const allTabs = await new Promise((res) => chrome.tabs.query({}, (tabs) => res(tabs || [])));
      const anySap = allTabs.filter(isLikelySapTab);
      for (const stTab of anySap) {
        const metaStr = (stTab.url || '') + ' ' + (stTab.title || '');
        if (!stockTab && /stock|multiple.?material|mb52|managestock|mmbe/i.test(metaStr)) {
          stockTab = stTab;
        } else if (!pendingTab) {
          pendingTab = stTab;
        }
      }
    }

    // Keep newly discovered/reassigned tab IDs fresh in schedule
    const idPatch = {};
    if (stockTab && stockTab.id && stockTab.id !== sch.stockTabId) {
      idPatch.stockTabId = stockTab.id;
      idPatch.stockTitle = stockTab.title || sch.stockTitle || '';
    }
    if (pendingTab && pendingTab.id && pendingTab.id !== sch.targetTabId) {
      idPatch.targetTabId = pendingTab.id;
      idPatch.targetTitle = pendingTab.title || sch.targetTitle || '';
    }
    if (Object.keys(idPatch).length > 0) {
      updateSchedulePatch(idPatch);
    }

    if (stockTab && stockTab.id) {
      jobs.push({
        label: 'Stock',
        reportType: 'fg_stock',
        tabId: stockTab.id,
        filename: sch.stockFilename || 'stock.xlsx',
        fallbackFilename: 'stock.xlsx',
        goCal: cal.stockGoBtn || cal.goBtn,
        exportCal: cal.stockExportBtn || cal.exportBtn,
      });
    }
    if (pendingTab && pendingTab.id) {
      jobs.push({
        label: 'VA05',
        reportType: 'pending_orders',
        tabId: pendingTab.id,
        filename: sch.overwriteFilename || 'va05.xlsx',
        fallbackFilename: 'va05.xlsx',
        goCal: cal.goBtn,
        exportCal: cal.exportBtn,
      });
    }

    if (jobs.length === 0) {
      const msg = 'Koi SAP Fiori tab open/pin nahi mila — Chrome/Edge me Stock/VA05 khol kar Pin dabayein.';
      updateSchedulePatch({ lastCycleMsg: msg });
      broadcastLiveStatus({ scanning: false, phase: 'ERR_NO_TAB', lastCycleMsg: msg });
      return { ok: false, error: msg };
    }

    const parts = [];
    let anySuccess = false;
    for (let i = 0; i < jobs.length; i++) {
      const r = await executeSingleSapJob(jobs[i], sch);
      if (r.syncedRowsCount > 0 || r.exportConfirmed) anySuccess = true;
      const rowPart = r.syncedRowsCount > 0
        ? r.syncedRowsCount + 'r synced'
        : r.clickedGo
        ? '0 rows captured'
        : r.goReady
        ? 'Go click fail'
        : 'Go btn nahi mila';
      const expPart = r.exportConfirmed
        ? ' -> ' + r.displayPath
        : r.exportTriggered
        ? ' (Export clicked)'
        : '';
      parts.push(r.label + ': ' + rowPart + expPart);
      if (i < jobs.length - 1) await sleepMs(1400);
    }

    const summaryMsg = 'Done (' + new Date().toLocaleTimeString() + '): ' + parts.join(' | ');
    updateSchedulePatch({ nextRunAt, lastCycleMsg: summaryMsg });
    broadcastLiveStatus({
      scanning: false,
      phase: anySuccess ? 'SYNCED' : 'NO_DATA',
      nextRunAt,
      lastCycleMsg: summaryMsg,
    });
    return { ok: anySuccess, summaryMsg };
  } catch (err) {
    const errMsg = 'Cycle error: ' + (err && err.message ? err.message : String(err));
    updateSchedulePatch({ lastCycleMsg: errMsg });
    broadcastLiveStatus({ scanning: false, phase: 'ERROR', lastCycleMsg: errMsg });
    return { ok: false, error: errMsg };
  } finally {
    cycleRunning = false;
  }
}

const pendingFanOut = {};

function scanTabAllFrames(tabId, autoScroll, preferredType) {
  return new Promise((resolve) => {
    const reqId = 'scan_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7);
    pendingFanOut[reqId] = {
      results: [],
      timer: null,
      respond: (best) => {
        delete pendingFanOut[reqId];
        resolve(best);
      },
    };
    chrome.tabs.sendMessage(
      tabId,
      {
        type: 'FRAME_SCAN_TABLE',
        reqId,
        autoScroll: Boolean(autoScroll),
        preferredType: preferredType || 'auto',
      },
      () => {
        void chrome.runtime.lastError;
      }
    );
    pendingFanOut[reqId].timer = setTimeout(() => {
      const entry = pendingFanOut[reqId];
      if (!entry) return;
      entry.respond(selectBestCandidate(entry.results));
    }, autoScroll ? 18000 : 900);
  });
}

chrome.alarms.onAlarm.addListener((alarm) => {
  if (alarm && alarm.name === ALARM_HOURLY) {
    void runFullSyncCycle(0);
  }
});

chrome.runtime.onStartup.addListener(() => {
  getSyncState((st) => applyAlarmForSchedule(st.schedule));
});

chrome.runtime.onInstalled.addListener(() => {
  getSyncState((st) => applyAlarmForSchedule(st.schedule));
});

chrome.commands.onCommand.addListener((command) => {
  if (command === 'toggle-sync-hud') {
    chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
      const tab = tabs && tabs[0];
      if (!tab || !tab.id) return;
      getSyncState((st) => {
        const nextOpen = !Boolean(st.hudTabs[String(tab.id)]);
        const nextHud = Object.assign({}, st.hudTabs, { [String(tab.id)]: nextOpen });
        chrome.storage.local.set({ [KEY_HUD_TABS]: nextHud }, () => {
          chrome.tabs.sendMessage(tab.id, { type: 'SET_SYNC_HUD_OPEN', open: nextOpen }, () => {
            void chrome.runtime.lastError;
          });
        });
      });
    });
  }
});

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (!msg || typeof msg !== 'object') return false;

  if (msg.type === 'GET_SYNC_STATE') {
    const tabId = sender && sender.tab && sender.tab.id ? String(sender.tab.id) : '';
    getSyncState((st) => {
      sendResponse({
        ok: true,
        slots: st.slots,
        settings: st.settings,
        calibration: st.calibration,
        schedule: st.schedule,
        hudOpen: tabId ? Boolean(st.hudTabs[tabId]) : false,
        liveStatus: buildSyncLiveStatus(st),
        pendingPushCount: st.pendingPush.length,
      });
    });
    return true;
  }

  if (msg.type === 'SET_SYNC_HUD_OPEN') {
    const targetTabId = msg.tabId || (sender && sender.tab && sender.tab.id);
    if (!targetTabId) {
      sendResponse({ ok: false });
      return false;
    }
    getSyncState((st) => {
      const nextHud = Object.assign({}, st.hudTabs, { [String(targetTabId)]: Boolean(msg.open) });
      chrome.storage.local.set({ [KEY_HUD_TABS]: nextHud }, () => {
        chrome.tabs.sendMessage(targetTabId, { type: 'SET_SYNC_HUD_OPEN', open: Boolean(msg.open) }, () => {
          void chrome.runtime.lastError;
        });
        sendResponse({ ok: true, open: Boolean(msg.open) });
      });
    });
    return true;
  }

  if (msg.type === 'SET_SYNC_SETTINGS') {
    getSyncState((st) => {
      const nextSettings = Object.assign({}, st.settings, msg.patch || {});
      chrome.storage.local.set({ [KEY_SETTINGS]: nextSettings }, () => {
        broadcastToTabs({ type: 'GD_SYNC_SETTINGS_UPDATED', settings: nextSettings });
        sendResponse({ ok: true, settings: nextSettings });
      });
    });
    return true;
  }

  if (msg.type === 'SAVE_SYNC_CALIBRATION') {
    getSyncState((st) => {
      const nextCal = Object.assign({}, st.calibration);
      if (msg.role && msg.entry) nextCal[msg.role] = msg.entry;
      else if (msg.clear) Object.keys(nextCal).forEach((k) => delete nextCal[k]);
      chrome.storage.local.set({ [KEY_CAL]: nextCal }, () => {
        broadcastToTabs({ type: 'GD_SYNC_CAL_UPDATED', calibration: nextCal });
        sendResponse({ ok: true, calibration: nextCal });
      });
    });
    return true;
  }

  if (msg.type === 'SET_SYNC_SCHEDULE') {
    const patch = Object.assign({}, msg.patch || {});
    if (msg.pinCurrentSenderTab && sender && sender.tab && sender.tab.id) {
      const rawUrl = String(sender.tab.url || '');
      const hashIdx = rawUrl.indexOf('#');
      const hint = hashIdx >= 0 ? rawUrl.slice(hashIdx).split('?')[0].slice(0, 60) : rawUrl.split('?')[0].slice(0, 60);
      if (msg.pinRole === 'stock') {
        patch.stockTabId = sender.tab.id;
        patch.stockTitle = sender.tab.title || '';
        patch.stockUrlHint = hint;
      } else {
        patch.targetTabId = sender.tab.id;
        patch.targetTitle = sender.tab.title || '';
        patch.targetUrlHint = hint;
      }
    }
    const mins = patch.intervalMinutes !== undefined ? Number(patch.intervalMinutes) || 0 : undefined;
    if (mins !== undefined) {
      patch.nextRunAt = mins > 0 ? Date.now() + mins * 60000 : 0;
    }
    updateSchedulePatch(patch, (nextSch) => {
      applyAlarmForSchedule(nextSch);
      sendResponse({ ok: true, schedule: nextSch });
    });
    return true;
  }

  if (msg.type === 'RUN_FULL_HOURLY_CYCLE_NOW') {
    const tabId = msg.tabId !== undefined ? Number(msg.tabId) || 0 : (sender && sender.tab && sender.tab.id) || 0;
    void runFullSyncCycle(tabId).then((res) => sendResponse(res));
    return true;
  }

  if (msg.type === 'REQUEST_TAB_SCAN') {
    const tabId = msg.tabId || (sender && sender.tab && sender.tab.id);
    if (!tabId) {
      sendResponse({ ok: false, error: 'No active tab' });
      return false;
    }
    broadcastLiveStatus({ scanning: true, phase: msg.autoScroll ? 'SCROLL_SCAN' : 'SCANNING' });
    void scanTabAllFrames(tabId, Boolean(msg.autoScroll), msg.preferredType || 'auto').then((best) => {
      broadcastLiveStatus({
        scanning: false,
        phase: best ? 'CAPTURED' : 'IDLE',
        lastReportType: best ? best.reportType : '',
        lastRowCount: best ? best.rowCount : 0,
      });
      sendResponse({ ok: true, best });
    });
    return true;
  }

  if (msg.type === 'FRAME_SCAN_RESULT' && msg.reqId && pendingFanOut[msg.reqId]) {
    const entry = pendingFanOut[msg.reqId];
    if (msg.candidate && msg.candidate.rowCount > 0) {
      entry.results.push(msg.candidate);
      if (msg.completeNow) {
        setTimeout(() => {
          const cur = pendingFanOut[msg.reqId];
          if (!cur) return;
          if (cur.timer) clearTimeout(cur.timer);
          cur.respond(selectBestCandidate(cur.results));
        }, 260);
      }
    }
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'STOP_TAB_SCAN') {
    const tabId = msg.tabId || (sender && sender.tab && sender.tab.id);
    if (tabId) {
      chrome.tabs.sendMessage(tabId, { type: 'STOP_FRAME_SCROLL' }, () => {
        void chrome.runtime.lastError;
      });
    }
    broadcastLiveStatus({ scanning: false, phase: 'STOPPED' });
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'SAVE_CAPTURED_SLOT' && msg.payload) {
    const p = msg.payload;
    const rt = p.reportType;
    getSyncState((st) => {
      const nextSlots = Object.assign({}, st.slots, { [rt]: p });
      chrome.storage.local.set({ [KEY_SLOTS]: nextSlots }, () => {
        broadcastLiveStatus({
          scanning: false,
          phase: 'CAPTURED',
          lastReportType: rt,
          lastRowCount: p.rowCount || 0,
        });
        broadcastToTabs({ type: 'GD_SYNC_SLOTS_UPDATED', slots: nextSlots });
        sendResponse({ ok: true, slots: nextSlots });
      });
    });
    return true;
  }

  if (msg.type === 'CLEAR_SLOT') {
    getSyncState((st) => {
      const nextSlots = Object.assign({}, st.slots);
      if (msg.reportType) delete nextSlots[msg.reportType];
      else Object.keys(nextSlots).forEach((k) => delete nextSlots[k]);
      chrome.storage.local.set({ [KEY_SLOTS]: nextSlots }, () => {
        broadcastLiveStatus({ phase: 'IDLE' });
        broadcastToTabs({ type: 'GD_SYNC_SLOTS_UPDATED', slots: nextSlots });
        sendResponse({ ok: true, slots: nextSlots });
      });
    });
    return true;
  }

  if (msg.type === 'PUSH_PAYLOADS_TO_APP' && Array.isArray(msg.payloads)) {
    void pushPayloadsToApp(msg.payloads).then((ok) => sendResponse({ ok, count: msg.payloads.length }));
    return true;
  }

  if (msg.type === 'ACK_PENDING_PUSH') {
    const batchIds = Array.isArray(msg.batchIds) ? msg.batchIds : [];
    getSyncState((st) => {
      const nextSynced = Object.assign({}, st.syncedIds);
      for (const id of batchIds) {
        if (id) nextSynced[id] = Date.now();
      }
      const keys = Object.keys(nextSynced);
      if (keys.length > 100) {
        keys
          .sort((a, b) => nextSynced[a] - nextSynced[b])
          .slice(0, keys.length - 100)
          .forEach((k) => delete nextSynced[k]);
      }
      const remaining = (st.pendingPush || []).filter((p) => p && !nextSynced[p.batchId]);
      chrome.storage.local.set(
        { [KEY_PENDING_PUSH]: remaining, [KEY_LAST_SYNCED_IDS]: nextSynced },
        () => sendResponse({ ok: true, remaining: remaining.length })
      );
    });
    return true;
  }

  if (msg.type === 'APP_PULL_PENDING_PUSH') {
    getSyncState((st) => {
      const pending = (st.pendingPush || []).filter((p) => p && p.batchId && !st.syncedIds[p.batchId]);
      sendResponse({
        ok: true,
        payloads: pending,
        liveStatus: buildSyncLiveStatus(st),
      });
    });
    return true;
  }

  if (msg.type === 'SYNC_HOTKEY_FORWARD') {
    const tabId = sender && sender.tab && sender.tab.id;
    if (tabId) {
      chrome.tabs.sendMessage(tabId, { type: 'SYNC_HOTKEY_ACTION', action: msg.action }, () => {
        void chrome.runtime.lastError;
      });
    }
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'SYNC_ESC_FORWARD') {
    const tabId = sender && sender.tab && sender.tab.id;
    if (tabId) {
      chrome.tabs.sendMessage(tabId, { type: 'STOP_FRAME_SCROLL' }, () => {
        void chrome.runtime.lastError;
      });
    }
    broadcastLiveStatus({ scanning: false, phase: 'STOPPED' });
    sendResponse({ ok: true });
    return false;
  }

  return false;
});

function selectBestCandidate(list) {
  if (!Array.isArray(list) || list.length === 0) return null;
  let best = list[0];
  for (let i = 1; i < list.length; i++) {
    const cur = list[i];
    if (!cur) continue;
    const scoreA = (best.score || 0) + (best.rowCount || 0) * 10;
    const scoreB = (cur.score || 0) + (cur.rowCount || 0) * 10;
    if (scoreB > scoreA) best = cur;
  }
  return best;
}
`;

const EXT_SYNC_POPUP_HTML = `<!doctype html>
<html>
  <head>
    <meta charset="utf-8" />
    <title>GD SAP Sync Bot v1.4</title>
    <link rel="stylesheet" href="popup.css" />
  </head>
  <body>
    <div class="wrap">
      <div class="hdr">
        <div class="title">GD · SAP Fiori Auto-Sync Bot v1.4</div>
        <div class="sub">Dual-Tab: VA05 Pending (va05.xlsx) + Stock Multi-Mat (stock.xlsx)</div>
      </div>
      <div id="statusBox" class="card">Loading extension state...</div>
      <div class="actions">
        <button id="toggleHudBtn" class="btn primary">Open / Close HUD on Tab (Alt+Shift+Y)</button>
        <button id="runCycleBtn" class="btn teal">Run Go -> Sync -> Export Now</button>
        <button id="clearSlotsBtn" class="btn secondary">Clear Captured Slots</button>
      </div>
      <div class="hint">
        Shortcuts jab HUD open ho: <b>Alt+P</b> Scan · <b>Alt+N</b> Sync→App · <b>Alt+M</b> Mini-Pill · <b>Esc</b> Stop
      </div>
    </div>
    <script src="popup.js"></script>
  </body>
</html>
`;

const EXT_SYNC_POPUP_CSS = `body {
  margin: 0;
  padding: 0;
  width: 318px;
  font-family: 'Segoe UI', -apple-system, BlinkMacSystemFont, sans-serif;
  background: #f8fafc;
  color: #0f172a;
}
.wrap { padding: 12px; display: flex; flex-direction: column; gap: 10px; }
.hdr { background: #0f172a; color: #f8fafc; padding: 10px 12px; border-radius: 8px; }
.title { font-size: 13px; font-weight: 700; }
.sub { font-size: 10.5px; color: #94a3b8; margin-top: 2px; }
.card { background: #ffffff; border: 1px solid #cbd5e1; border-radius: 8px; padding: 9px 10px; font-size: 11px; line-height: 1.5; }
.actions { display: flex; flex-direction: column; gap: 6px; }
.btn { border: none; border-radius: 7px; padding: 8px 10px; font-size: 11.5px; font-weight: 700; cursor: pointer; }
.btn.primary { background: #0369a1; color: #ffffff; }
.btn.primary:hover { background: #075985; }
.btn.teal { background: #0f766e; color: #ffffff; }
.btn.teal:hover { background: #115e59; }
.btn.secondary { background: #e2e8f0; color: #1e293b; }
.btn.secondary:hover { background: #cbd5e1; }
.hint { font-size: 10px; color: #475569; text-align: center; }
`;

const EXT_SYNC_POPUP_JS = `function setLines(box, lines) {
  while (box.firstChild) box.removeChild(box.firstChild);
  lines.forEach((line) => {
    const div = document.createElement('div');
    div.textContent = line;
    box.appendChild(div);
  });
}

document.addEventListener('DOMContentLoaded', () => {
  const statusBox = document.getElementById('statusBox');
  const toggleBtn = document.getElementById('toggleHudBtn');
  const runCycleBtn = document.getElementById('runCycleBtn');
  const clearBtn = document.getElementById('clearSlotsBtn');

  function refresh() {
    chrome.storage.local.get(['gd_sync_slots_v1', 'gd_sync_live_status_v1', 'gd_sync_schedule_v1'], (res) => {
      const slots = (res && res.gd_sync_slots_v1) || {};
      const sch = (res && res.gd_sync_schedule_v1) || {};
      const va05 = slots.pending_orders ? slots.pending_orders.rowCount + ' rows' : 'Empty';
      const mb52 = slots.fg_stock ? slots.fg_stock.rowCount + ' rows' : 'Empty';
      const vl06o = slots.billing_obd ? slots.billing_obd.rowCount + ' rows' : 'Empty';
      const st = (res && res.gd_sync_live_status_v1) || {};
      const mins = Number(sch.intervalMinutes) || 0;
      const folderTxt = sch.subfolder ? sch.subfolder + '/' : '';
      setLines(statusBox, [
        'Phase: ' + (st.phase || 'IDLE') + (mins > 0 ? ' · Auto ' + mins + 'm ON' : ' · Timer OFF'),
        'Files: ' + folderTxt + (sch.overwriteFilename || 'va05.xlsx') + ' & ' + (sch.stockFilename || 'stock.xlsx'),
        'VA05: ' + va05 + ' | MB52: ' + mb52 + ' | VL06O: ' + vl06o,
      ]);
    });
  }

  refresh();

  toggleBtn.addEventListener('click', () => {
    chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
      const tab = tabs && tabs[0];
      if (!tab || !tab.id) return;
      chrome.storage.local.get(['gd_sync_hud_tabs_v1'], (res) => {
        const hudTabs = (res && res.gd_sync_hud_tabs_v1) || {};
        const nextOpen = !Boolean(hudTabs[String(tab.id)]);
        chrome.runtime.sendMessage({ type: 'SET_SYNC_HUD_OPEN', tabId: tab.id, open: nextOpen }, () => {
          window.close();
        });
      });
    });
  });

  runCycleBtn.addEventListener('click', () => {
    chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
      const tab = tabs && tabs[0];
      chrome.runtime.sendMessage({ type: 'RUN_FULL_HOURLY_CYCLE_NOW', tabId: tab ? tab.id : 0 }, () => {
        window.close();
      });
    });
  });

  clearBtn.addEventListener('click', () => {
    chrome.runtime.sendMessage({ type: 'CLEAR_SLOT' }, () => refresh());
  });
});
`;

const EXT_SYNC_CONTENT_JS = `(() => {
  if (window.__GD_SAP_SYNC_BOT_V1_4__) return;
  window.__GD_SAP_SYNC_BOT_V1_4__ = true;

  const IS_TOP = window === window.top;
  const HOST_KEY = (() => {
    try { return String(window.location.host || 'default'); } catch (e) { return 'default'; }
  })();
  const IS_SAP_HOST = /s4hana|sap\\.com|sap\\.corp/i.test(HOST_KEY);
  const CAN_BRIDGE_APP = !IS_SAP_HOST && (
    IS_TOP ||
    /run\\.app|localhost|127\\.0\\.0\\.1|gaadidispatch|firebaseapp\\.com|web\\.app|pages\\.dev|vercel\\.app|netlify\\.app|github\\.io/i.test(HOST_KEY) ||
    /GaadiDispatch/i.test(String(document.title || '')) ||
    Boolean(typeof document !== 'undefined' && document.querySelector('[data-gd-app-root], .gd-main-viewport'))
  );
  const KEY_APP_PAYLOAD = 'gd_sap_sync_bot_payload_v1';
  const KEY_APP_STATUS = 'gd_sync_bot_live_status_v1';

  let hudOpen = false;
  let hudRoot = null;
  let dragState = null;
  let stopScrollRequested = false;
  let isScanning = false;
  let currentCandidate = null;
  let selectedMode = 'auto';
  let slotsState = {};
  let calibration = {};
  let pickRole = '';
  let pickHighlightEl = null;
  let schedule = {
    intervalMinutes: 0,
    postGoWaitSec: 13,
    reloadBeforeGo: false,
    targetTabId: 0,
    targetUrlHint: '',
    targetTitle: '',
    overwriteFilename: 'va05.xlsx',
    stockTabId: 0,
    stockUrlHint: '',
    stockTitle: '',
    stockFilename: 'stock.xlsx',
    subfolder: 'SAP_Sync',
    autoExportClick: true,
    autoDirectSync: true,
    nextRunAt: 0,
    lastRunAt: 0,
    lastCycleMsg: '',
  };
  let settings = {
    theme: 'light',
    density: 'compact',
    opacity: 100,
    dockSide: 'right',
    miniMode: false,
    hudWidth: 440,
    hudHeight: 0,
  };

  const THEME_PALETTES = {
    light: { bg: '#ffffff', card: '#f8fafc', hdr: '#0f172a', hdrTxt: '#f8fafc', text: '#0f172a', muted: '#475569', bdr: '#cbd5e1', btnBg: '#ffffff', btnTxt: '#0f172a', accent: '#0369a1' },
    dark: { bg: '#0f172a', card: '#1e293b', hdr: '#020617', hdrTxt: '#f8fafc', text: '#f1f5f9', muted: '#94a3b8', bdr: '#334155', btnBg: '#1e293b', btnTxt: '#f1f5f9', accent: '#0284c7' },
    fiori: { bg: '#f5f7f9', card: '#ffffff', hdr: '#354a5f', hdrTxt: '#ffffff', text: '#1d2d3e', muted: '#556b82', bdr: '#d9dfe6', btnBg: '#ffffff', btnTxt: '#0a6ed1', accent: '#0a6ed1' },
    contrast: { bg: '#000000', card: '#111111', hdr: '#000000', hdrTxt: '#ffff00', text: '#ffffff', muted: '#e2e8f0', bdr: '#ffff00', btnBg: '#111111', btnTxt: '#ffffff', accent: '#00d1ff' },
  };

  const THEMES_ORDER = ['light', 'dark', 'fiori', 'contrast'];

  function cleanText(raw) {
    return String(raw || '').replace(/[\\u00a0\\r\\n\\t]+/g, ' ').replace(/\\s+/g, ' ').trim();
  }

  function normHdr(raw) {
    return cleanText(raw).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  }

  function normalizeSapNumericToken(txt) {
    const s = cleanText(txt);
    if (!s) return '';
    const m = /^([\\d.,]+)-$/.exec(s);
    if (m) return '-' + m[1].replace(/,/g, '');
    if (/^-?[\\d,]+(?:\\.\\d+)?$/.test(s)) return s.replace(/,/g, '');
    return s;
  }

  function isAppPage() {
    try {
      if (IS_SAP_HOST) return false;
      const h = (location.hostname || '').toLowerCase();
      const t = (document.title || '').toLowerCase();
      if (t.includes('gaadidispatch') || Boolean(document.querySelector('[data-gd-app-root], .gd-main-viewport'))) {
        return true;
      }
      if (location.protocol === 'file:' && Boolean(document.getElementById('root'))) {
        return true;
      }
      return (
        h === 'localhost' ||
        h === '127.0.0.1' ||
        h.includes('.run.app') ||
        h.includes('.web.app') ||
        h.includes('.firebaseapp.com') ||
        h.includes('.pages.dev') ||
        h.includes('.vercel.app') ||
        h.includes('.netlify.app') ||
        h.includes('.github.io')
      );
    } catch {
      return false;
    }
  }

  function publishStatusToAppDom(st) {
    if (!CAN_BRIDGE_APP || !isAppPage() || !st) return;
    try {
      localStorage.setItem(KEY_APP_STATUS, JSON.stringify(st));
    } catch { /* ignore */ }
    try {
      window.postMessage({ source: 'GD_SYNC_BOT_LIVE_STATUS', status: st }, '*');
    } catch { /* ignore */ }
  }

  function deliverPayloadsToAppDom(payloads) {
    if (!CAN_BRIDGE_APP || !isAppPage() || !Array.isArray(payloads) || payloads.length === 0) return;
    try {
      localStorage.setItem(KEY_APP_PAYLOAD, JSON.stringify({ payloads, ts: Date.now() }));
    } catch { /* ignore */ }
    try {
      window.postMessage({ source: 'GD_SYNC_BOT_PUSH_PAYLOAD', payloads }, '*');
    } catch { /* ignore */ }
    const batchIds = payloads.map((p) => p && p.batchId).filter(Boolean);
    if (batchIds.length > 0 && document.querySelector('[data-gd-app-root], .gd-main-viewport')) {
      chrome.runtime.sendMessage({ type: 'ACK_PENDING_PUSH', batchIds }, () => {
        void chrome.runtime.lastError;
      });
    }
  }

  function pullPendingForAppPage() {
    if (!CAN_BRIDGE_APP || !isAppPage()) return;
    chrome.runtime.sendMessage({ type: 'APP_PULL_PENDING_PUSH' }, (res) => {
      void chrome.runtime.lastError;
      if (!res || !res.ok) return;
      if (res.liveStatus) publishStatusToAppDom(res.liveStatus);
      if (Array.isArray(res.payloads) && res.payloads.length > 0) {
        deliverPayloadsToAppDom(res.payloads);
      }
    });
  }

  function isElementVisible(elNode) {
    if (!elNode) return false;
    const r = elNode.getBoundingClientRect();
    return r.width > 12 && r.height > 12;
  }

  function realClickElement(target) {
    if (!target) return false;
    try {
      target.focus();
    } catch { /* ignore */ }
    const rect = target.getBoundingClientRect();
    const cx = rect.left + rect.width / 2;
    const cy = rect.top + rect.height / 2;
    const opts = { bubbles: true, cancelable: true, view: window, clientX: cx, clientY: cy };
    try {
      target.dispatchEvent(new PointerEvent('pointerdown', opts));
      target.dispatchEvent(new MouseEvent('mousedown', opts));
      target.dispatchEvent(new PointerEvent('pointerup', opts));
      target.dispatchEvent(new MouseEvent('mouseup', opts));
      target.dispatchEvent(new MouseEvent('click', opts));
      if (typeof target.click === 'function') target.click();
      return true;
    } catch {
      return false;
    }
  }

  function buildCalEntry(node) {
    if (!node) return null;
    const id = node.id ? String(node.id) : '';
    const title = node.getAttribute('title') || '';
    const aria = node.getAttribute('aria-label') || '';
    const text = cleanText(node.textContent || '');
    let selector = '';
    if (id && !/[\\s:]/.test(id)) selector = '#' + id;
    else if (aria) selector = node.tagName.toLowerCase() + '[aria-label="' + aria.replace(/"/g, '') + '"]';
    else if (title) selector = node.tagName.toLowerCase() + '[title="' + title.replace(/"/g, '') + '"]';
    return { id, title, aria, text: text.slice(0, 40), selector };
  }

  function findByCalibrationEntry(entry) {
    if (!entry) return null;
    if (entry.id) {
      const byId = document.getElementById(entry.id);
      if (byId && isElementVisible(byId)) return byId;
    }
    if (entry.selector) {
      try {
        const q = document.querySelector(entry.selector);
        if (q && isElementVisible(q)) return q;
      } catch { /* ignore */ }
    }
    if (entry.text) {
      const btns = document.querySelectorAll('button, [role="button"], a.sapMBtnBase');
      for (let i = 0; i < btns.length; i++) {
        if (cleanText(btns[i].textContent) === entry.text && isElementVisible(btns[i])) return btns[i];
      }
    }
    return null;
  }

  function findSapGoButton(calMap) {
    if (calMap && calMap.goBtn) {
      const c = findByCalibrationEntry(calMap.goBtn);
      if (c) return c;
    }
    const candidates = Array.from(
      document.querySelectorAll(
        'button[id*="btnGo"], button[id*="-btnBasicSearch"], button[id$="-go"], button, [role="button"], .sapMBtn'
      )
    );
    for (const b of candidates) {
      if (hudRoot && hudRoot.contains(b)) continue;
      if (!isElementVisible(b)) continue;
      const id = (b.id || '').toLowerCase();
      const txt = normHdr(b.textContent || '');
      const title = normHdr((b.getAttribute('title') || '') + ' ' + (b.getAttribute('aria-label') || ''));
      if (id.includes('btngo') || txt === 'go' || txt === 'execute' || title === 'go' || title === 'execute') {
        return b;
      }
    }
    return null;
  }

  function resolveSplitArrowIfPresent(node) {
    if (!node) return null;
    const isArrow =
      (node.classList && (node.classList.contains('sapMSBArrow') || node.classList.contains('sapMBtnArrow'))) ||
      /arrowbutton$/i.test(node.id || '');
    if (isArrow) return node;
    const splitWrap = node.closest('.sapMSB');
    if (splitWrap) {
      const arrowBtn = splitWrap.querySelector('.sapMSBArrow, button[id$="-arrowButton"], [role="button"][id$="-arrowButton"]');
      if (arrowBtn && isElementVisible(arrowBtn)) return arrowBtn;
    }
    return node;
  }

  function findSapExportButton(calMap) {
    if (calMap && calMap.exportBtn) {
      const c = findByCalibrationEntry(calMap.exportBtn);
      if (c) return resolveSplitArrowIfPresent(c);
    }
    const candidates = Array.from(
      document.querySelectorAll(
        '.sapMSBArrow, button[id$="-arrowButton"], button[id*="Export"], button[id*="export"], button[title*="Export"], button[aria-label*="Export"], [role="button"][aria-haspopup="menu"], button, [role="button"]'
      )
    );
    for (const b of candidates) {
      if (hudRoot && hudRoot.contains(b)) continue;
      if (!isElementVisible(b)) continue;
      const splitWrap = b.closest('.sapMSB');
      const wrapId = splitWrap ? (splitWrap.id || '').toLowerCase() : '';
      const wrapMeta = splitWrap ? normHdr((splitWrap.getAttribute('title') || '') + ' ' + (splitWrap.getAttribute('aria-label') || '')) : '';
      const id = (b.id || '').toLowerCase();
      const txt = normHdr(b.textContent || '');
      const meta = normHdr((b.getAttribute('title') || '') + ' ' + (b.getAttribute('aria-label') || ''));
      const hasExcelIcon = Boolean(
        b.querySelector('[data-sap-ui-icon-content], .sapUiIcon') ||
          (splitWrap && splitWrap.querySelector('[data-sap-ui-icon-content], .sapUiIcon'))
      );
      if (
        id.includes('excelexport') ||
        id.includes('btnexport') ||
        wrapId.includes('export') ||
        txt === 'export' ||
        txt === 'export to spreadsheet' ||
        meta.includes('export') ||
        wrapMeta.includes('export') ||
        meta.includes('spreadsheet') ||
        wrapMeta.includes('spreadsheet') ||
        (hasExcelIcon && (id.includes('export') || meta.includes('excel') || wrapMeta.includes('excel') || id.includes('download')))
      ) {
        return resolveSplitArrowIfPresent(b);
      }
    }
    // Fallback for Data Analysis toolbar (Filter | Sort | Hierarchy | Navigate To | [Export Arrow v])
    const toolbars = Array.from(document.querySelectorAll('.sapMTB, [role="toolbar"]'));
    for (const tb of toolbars) {
      if ((hudRoot && hudRoot.contains(tb)) || !isElementVisible(tb)) continue;
      const tbTxt = normHdr(tb.textContent || '');
      if (tbTxt.includes('filter') && (tbTxt.includes('hierarchy') || tbTxt.includes('navigate'))) {
        const rightArrows = Array.from(tb.querySelectorAll('.sapMSBArrow, button[id$="-arrowButton"], button[aria-haspopup="menu"]')).filter((x) => isElementVisible(x));
        if (rightArrows.length > 0) {
          return rightArrows[rightArrows.length - 1];
        }
      }
    }
    // OverflowToolbar fallback: if Export icon collapsed under "..." on smaller browser windows
    const overflowPopups = Array.from(document.querySelectorAll('.sapMOTAPopover, .sapMPopover')).filter(isElementVisible);
    for (const pop of overflowPopups) {
      const popBtns = Array.from(pop.querySelectorAll('button, [role="button"], [role="menuitem"]')).filter(isElementVisible);
      for (const pb of popBtns) {
        const pTxt = normHdr(pb.textContent || '');
        const pMeta = normHdr((pb.getAttribute('title') || '') + ' ' + (pb.getAttribute('aria-label') || '') + ' ' + (pb.id || ''));
        if (pTxt.includes('export') || pMeta.includes('export') || pMeta.includes('spreadsheet')) {
          return resolveSplitArrowIfPresent(pb);
        }
      }
    }
    const overflowBtns = Array.from(document.querySelectorAll('button[id$="-overflowButton"], button[title*="Overflow" i], button[aria-label*="More" i]'));
    for (const ob of overflowBtns) {
      if ((hudRoot && hudRoot.contains(ob)) || !isElementVisible(ob)) continue;
      const tb = ob.closest('.sapMTB, [role="toolbar"]');
      if (tb) return ob;
    }
    return null;
  }

  function clickExportAsMenuItemIfPresent() {
    // 1. Check if dropdown/overflow menu is open: prefer "Export As...", fallback to "Export" / "Spreadsheet"
    const popups = Array.from(document.querySelectorAll('.sapMPopover, .sapUiMnu, .sapMMenu, [role="menu"], [role="listbox"]'));
    let fallbackExportItem = null;
    for (const pop of popups) {
      if (!isElementVisible(pop)) continue;
      const items = Array.from(pop.querySelectorAll('[role="menuitem"], .sapUiMnuItm, .sapMMenuItem, .sapMSLI, li, [role="option"], button'));
      for (const it of items) {
        if (!isElementVisible(it)) continue;
        const txt = normHdr(it.textContent || '').replace(/\\.+$/, '').trim();
        const meta = normHdr((it.getAttribute('title') || '') + ' ' + (it.getAttribute('aria-label') || ''));
        if (txt === 'export as' || txt.startsWith('export as')) {
          return { clickedMenu: realClickElement(it), dialogAlreadyOpen: false };
        }
        if (!fallbackExportItem && (txt === 'export' || txt === 'export to spreadsheet' || txt === 'spreadsheet' || meta.includes('export to spreadsheet'))) {
          fallbackExportItem = it;
        }
      }
    }
    if (fallbackExportItem) {
      return { clickedMenu: realClickElement(fallbackExportItem), dialogAlreadyOpen: false };
    }
    // 2. Fallback: if "Export As" dialog opened directly without menu
    const dlgs = Array.from(document.querySelectorAll('.sapMDialog, [role="dialog"]'));
    for (const d of dlgs) {
      if (!isElementVisible(d) || (hudRoot && hudRoot.contains(d))) continue;
      const dt = normHdr(d.textContent || '');
      if (dt.includes('export as') || (dt.includes('file settings') && dt.includes('spreadsheet settings'))) {
        return { clickedMenu: false, dialogAlreadyOpen: true };
      }
    }
    return { clickedMenu: false, dialogAlreadyOpen: false };
  }

  function clickFioriExportConfirmIfPresent() {
    // Handles Fiori "Export As" dialog: clicks the solid blue "Export" button in dialog footer
    const dlgs = Array.from(document.querySelectorAll('.sapMDialog, [role="dialog"]'));
    for (const d of dlgs) {
      if (!isElementVisible(d) || (hudRoot && hudRoot.contains(d))) continue;
      const dt = normHdr(d.textContent || '');
      if (dt.includes('export') || dt.includes('file settings') || dt.includes('spreadsheet settings')) {
        const btns = Array.from(d.querySelectorAll('.sapMDialogFooter button, button, [role="button"]'));
        const emphasized = btns.find((b) => isElementVisible(b) && normHdr(b.textContent || '') === 'export' && b.classList.contains('sapMBtnEmphasized'));
        if (emphasized) return realClickElement(emphasized);
        const exact = btns.find((b) => isElementVisible(b) && normHdr(b.textContent || '') === 'export');
        if (exact) return realClickElement(exact);
        const okBtn = btns.find((b) => isElementVisible(b) && normHdr(b.textContent || '') === 'ok');
        if (okBtn) return realClickElement(okBtn);
      }
    }
    return false;
  }

  function dismissExpiredSessionModalIfPresent() {
    const dialogs = Array.from(document.querySelectorAll('.sapMDialog, .sapMMessageBox, [role="dialog"]'));
    for (const d of dialogs) {
      if (!isElementVisible(d)) continue;
      const fullTxt = normHdr(d.textContent || '');
      if (/session|timed out|expired|reload|communication error|failed to load/.test(fullTxt)) {
        const btns = Array.from(d.querySelectorAll('button, [role="button"]'));
        for (const b of btns) {
          const bt = normHdr(b.textContent || '');
          if (bt === 'ok' || bt === 'reload' || bt === 'refresh' || bt === 'close' || bt === 'restart') {
            realClickElement(b);
            return true;
          }
        }
      }
    }
    return false;
  }

  function isSapBusyNow() {
    const busies = document.querySelectorAll('.sapUiLocalBusyIndicator, .sapMBusyDialog, [aria-busy="true"], .urWaitCursor');
    for (let i = 0; i < busies.length; i++) {
      if (isElementVisible(busies[i])) return true;
    }
    return false;
  }

  function detectReportTypeFromContext(headers) {
    const hdrList = (headers || []).map(normHdr);
    const hdrJoined = ' ' + hdrList.join(' | ') + ' ';
    let urlAndTitle = '';
    try {
      urlAndTitle = ((location.href || '') + ' ' + (document.title || '')).toLowerCase();
      const shellTitle = document.querySelector('#shellAppTitle, .sapUshellShellHeadTitle, [id*="ShellAppTitle"], .urTBarTitle, .lsTBarTitle');
      if (shellTitle) urlAndTitle += ' ' + cleanText(shellTitle.textContent).toLowerCase();
    } catch { /* ignore */ }

    let scorePending = 0;
    let scoreFg = 0;
    let scoreVl06o = 0;

    if (/va05|pending\\s*order|list\\s*of\\s*sales\\s*order/.test(urlAndTitle)) scorePending += 8;
    if (/mb52|warehouse\\s*stock|stock\\s*overview|fg\\s*stock|multiple\\s*material|manage\\s*stock|materialstock/.test(urlAndTitle)) scoreFg += 8;
    if (/vl06o|vl06|outbound\\s*deliver|delivery\\s*monitor|goods\\s*issue/.test(urlAndTitle)) scoreVl06o += 8;

    if (/sales\\s*(doc|order)|vbeln|so\\s*no/.test(hdrJoined)) scorePending += 5;
    if (/open\\s*(qty|quantity|deliv)|still\\s*to\\s*be\\s*delivered|order\\s*(qty|quantity)/.test(hdrJoined)) scorePending += 5;
    if (/sold\\s*to|customer|party/.test(hdrJoined)) scorePending += 3;

    if (/unrestricted|stock\\s*(qty|type)|in\\s*quality|blocked|valuated/.test(hdrJoined)) scoreFg += 7;
    if (/storage\\s*location|sloc|lgort|batch|charg/.test(hdrJoined)) scoreFg += 3;

    if (/outbound\\s*delivery|delivery(\\s*doc|\\s*no|\\s*number)?\\b/.test(hdrJoined)) scoreVl06o += 6;
    if (/billing\\s*doc|goods\\s*(issue|movement)|picking\\s*status|total\\s*gds/.test(hdrJoined)) scoreVl06o += 5;
    if (/delivery\\s*quantity|actual\\s*gi|picking\\s*qty/.test(hdrJoined)) scoreVl06o += 4;

    if (scoreVl06o >= scorePending && scoreVl06o >= scoreFg && scoreVl06o >= 5) return 'billing_obd';
    if (scoreFg >= scorePending && scoreFg >= scoreVl06o && scoreFg >= 5) return 'fg_stock';
    if (scorePending >= 4) return 'pending_orders';
    if (/unrestricted/.test(hdrJoined)) return 'fg_stock';
    if (/delivery/.test(hdrJoined)) return 'billing_obd';
    return 'pending_orders';
  }

  function reportTypeLabel(rt) {
    if (rt === 'fg_stock') return 'MB52 · FG Stock';
    if (rt === 'billing_obd') return 'VL06O · Outbound Delivery';
    return 'VA05 · Pending Orders';
  }

  function isGarbageHeader(text) {
    const t = normHdr(text);
    if (!t) return true;
    return /^(select|select all|chk|check|sel|row|actions?|status icon)$/.test(t);
  }

  function isSummaryRow(cells) {
    if (!cells || cells.length === 0) return true;
    const joined = cells.map(cleanText).filter(Boolean).join(' ').toLowerCase();
    if (!joined) return true;
    if (/^(total|grand total|subtotal|sum|result|\\*+)$/i.test(cleanText(cells[0]))) return true;
    if (cells.length >= 2 && /^(total|grand total|subtotal|sum|\\*\\s*)$/i.test(cleanText(cells[1]))) return true;
    return false;
  }

  function readCellDisplayText(cell) {
    if (!cell) return '';
    const inp = cell.querySelector('input:not([type="checkbox"]):not([type="radio"]):not([type="hidden"]), textarea');
    if (inp && typeof inp.value === 'string' && cleanText(inp.value)) {
      return normalizeSapNumericToken(inp.value);
    }
    const clone = cell.cloneNode(true);
    const hidden = clone.querySelectorAll('.sapUiInvisibleText, [aria-hidden="true"].sapUiIcon, .urSTImg, img');
    for (let i = 0; i < hidden.length; i++) hidden[i].remove();
    return normalizeSapNumericToken(clone.textContent || '');
  }

  function findScrollableContainer(root) {
    if (!root) return null;
    const selectors = [
      '.sapUiTableVSb',
      '.sapUiTableScr',
      '.sapMListTbl',
      '.urSTScrl',
      '.lsScrollContainer',
      '[class*="VSb"]',
    ];
    for (const sel of selectors) {
      const cand = root.querySelector(sel);
      if (cand && cand.scrollHeight > cand.clientHeight + 25) return cand;
    }
    let cur = root;
    for (let i = 0; i < 6 && cur; i++) {
      if (cur.scrollHeight > cur.clientHeight + 40) {
        const st = getComputedStyle(cur);
        if (st && (st.overflowY === 'auto' || st.overflowY === 'scroll')) return cur;
      }
      cur = cur.parentElement;
    }
    const allScrolls = root.querySelectorAll('div');
    for (let i = 0; i < allScrolls.length && i < 60; i++) {
      const d = allScrolls[i];
      if (d.scrollHeight > d.clientHeight + 40 && d.clientHeight > 100) return d;
    }
    return null;
  }

  function collectTableSnapshot(containerEl) {
    if (containerEl.classList && containerEl.classList.contains('sapUiTable')) {
      const fixedHdrs = Array.from(
        containerEl.querySelectorAll('.sapUiTableColHdrFixed .sapUiTableCol, .sapUiTableColHdrFixed [role="columnheader"]')
      );
      const mainHdrs = Array.from(
        containerEl.querySelectorAll('.sapUiTableColHdr .sapUiTableCol, .sapUiTableColHdr [role="columnheader"]')
      );
      const combinedHdrEls = (fixedHdrs.length > 0 || mainHdrs.length > 0)
        ? fixedHdrs.concat(mainHdrs)
        : Array.from(containerEl.querySelectorAll('.sapUiTableColHdrCnt .sapUiTableCol, .sapUiTableColHdrCnt [role="columnheader"]'));
      const seenHdr = new Set();
      const rawHeaders = [];
      const keepIndices = [];
      let colPos = 0;
      for (let i = 0; i < combinedHdrEls.length; i++) {
        const hc = combinedHdrEls[i];
        if (!hc || seenHdr.has(hc)) continue;
        seenHdr.add(hc);
        if (hc.classList.contains('sapUiTableRowSelectionHeader') || hc.classList.contains('sapUiTableRowActionHeader')) {
          continue;
        }
        const txt = cleanText(hc.textContent || '');
        if (!isGarbageHeader(txt)) {
          rawHeaders.push(txt);
          keepIndices.push(colPos);
        }
        colPos += 1;
      }

      const fixedRows = Array.from(containerEl.querySelectorAll('.sapUiTableCCntFixed .sapUiTableTr, .sapUiTableCtrlFixed tbody tr'));
      const mainRows = Array.from(containerEl.querySelectorAll('.sapUiTableCCnt .sapUiTableTr, .sapUiTableCtrlMain tbody tr, .sapUiTableCtrl tbody tr'));
      const rowCount = Math.max(fixedRows.length, mainRows.length);
      const rows = [];
      for (let r = 0; r < rowCount; r++) {
        const fr = fixedRows[r];
        const mr = mainRows[r];
        const fCells = fr ? Array.from(fr.querySelectorAll('td, [role="gridcell"]')).filter((c) => !c.classList.contains('sapUiTableRowSelectionCell')) : [];
        const mCells = mr ? Array.from(mr.querySelectorAll('td, [role="gridcell"]')).filter((c) => !c.classList.contains('sapUiTableRowSelectionCell')) : [];
        const combined = fCells.concat(mCells);
        if (combined.length === 0) continue;
        const vals = (keepIndices.length > 0 ? keepIndices : combined.map((_, idx) => idx)).map((cIdx) =>
          readCellDisplayText(combined[cIdx])
        );
        if (vals.every((v) => !v)) continue;
        if (isSummaryRow(vals)) continue;
        const ariaIdx = (mr && mr.getAttribute('aria-rowindex')) || (fr && fr.getAttribute('aria-rowindex')) || '';
        rows.push({ ariaIdx, vals });
      }
      return { headers: rawHeaders, rows };
    }

    const hdrRowEls = Array.from(
      containerEl.querySelectorAll('thead tr, tr.sapMListTblHeader, tr[rr="0"], tr[role="row"]')
    );
    let headerCells = [];
    for (const tr of hdrRowEls) {
      const ths = Array.from(tr.querySelectorAll('th, [role="columnheader"]'));
      if (ths.length >= 2) {
        headerCells = ths;
        break;
      }
    }
    if (headerCells.length < 2) {
      const directCols = Array.from(containerEl.querySelectorAll('[role="columnheader"], th'));
      if (directCols.length >= 2) headerCells = directCols;
    }

    const rawHeaders = [];
    const keepIndices = [];
    headerCells.forEach((hc, idx) => {
      const txt = cleanText(hc.textContent || '');
      if (!isGarbageHeader(txt)) {
        rawHeaders.push(txt);
        keepIndices.push(idx);
      }
    });

    const bodyRows = Array.from(containerEl.querySelectorAll('tbody tr, [role="row"]')).filter((tr) => {
      if (tr.closest('thead')) return false;
      if (tr.classList.contains('sapMListTblHeader') || tr.classList.contains('sapMListTblSubRow')) return false;
      const thCount = tr.querySelectorAll('th, [role="columnheader"]').length;
      const tdCount = tr.querySelectorAll('td, [role="gridcell"]').length;
      return tdCount >= 2 && thCount === 0;
    });

    let startRowIdx = 0;
    if (rawHeaders.length === 0 && bodyRows.length >= 2) {
      const firstCells = Array.from(bodyRows[0].querySelectorAll('td, [role="gridcell"]'));
      firstCells.forEach((c, idx) => {
        const txt = cleanText(c.textContent || '');
        if (!isGarbageHeader(txt)) {
          rawHeaders.push(txt);
          keepIndices.push(idx);
        }
      });
      startRowIdx = 1;
    }

    const rows = [];
    for (let r = startRowIdx; r < bodyRows.length; r++) {
      const tr = bodyRows[r];
      const cells = Array.from(tr.querySelectorAll('td, [role="gridcell"]'));
      if (cells.length === 0) continue;
      const vals = (keepIndices.length > 0 ? keepIndices : cells.map((_, idx) => idx)).map((cIdx) =>
        readCellDisplayText(cells[cIdx])
      );
      if (vals.every((v) => !v)) continue;
      if (isSummaryRow(vals)) continue;
      const ariaIdx = tr.getAttribute('aria-rowindex') || tr.getAttribute('rr') || '';
      rows.push({ ariaIdx, vals });
    }
    return { headers: rawHeaders, rows };
  }

  function findBestSapTableElement() {
    const candidates = [];
    const seen = new Set();
    const pushEl = (node) => {
      if (!node || seen.has(node) || !isElementVisible(node)) return;
      if (hudRoot && hudRoot.contains(node)) return;
      seen.add(node);
      candidates.push(node);
    };

    document.querySelectorAll('.sapUiTable').forEach(pushEl);
    document.querySelectorAll('[role="grid"]').forEach((node) => {
      if (!node.closest('.sapUiTable')) pushEl(node);
    });
    document.querySelectorAll('table').forEach((node) => {
      if (!node.closest('.sapUiTable') && !node.closest('[role="grid"]')) pushEl(node);
    });

    let best = null;
    let bestScore = -1;
    for (const node of candidates) {
      const snap = collectTableSnapshot(node);
      if (snap.headers.length < 2 || snap.rows.length === 0) continue;
      const hdrJoined = snap.headers.map(normHdr).join(' ');
      let sapBonus = 0;
      if (/material|sales|delivery|stock|unrestricted|quantity|sold|plant|sloc|location|order/.test(hdrJoined)) {
        sapBonus += 250;
      }
      const score = snap.rows.length * Math.min(snap.headers.length, 15) + sapBonus;
      if (score > bestScore) {
        bestScore = score;
        best = { element: node, snap, score };
      }
    }
    return best;
  }

  async function scanCurrentFrame(opts) {
    const best = findBestSapTableElement();
    if (!best) return null;

    const mapRows = new Map();
    const addBatch = (snapRows) => {
      let added = 0;
      for (const r of snapRows) {
        const sig = (r.ariaIdx ? r.ariaIdx + '::' : '') + r.vals.join('\\u241f');
        if (!mapRows.has(sig)) {
          mapRows.set(sig, r.vals);
          added += 1;
        }
      }
      return added;
    };

    addBatch(best.snap.rows);

    if (opts && opts.autoScroll) {
      // Expand Fiori Growing List "More" button up to 10 pages if present before virtual scroll
      for (let g = 0; g < 10 && !stopScrollRequested; g++) {
        const moreBtn = Array.from(
          document.querySelectorAll('.sapMGrowingListTrigger, [id$="-trigger"].sapMSLI, button[id$="-trigger"]')
        ).find((n) => isElementVisible(n));
        if (!moreBtn) break;
        realClickElement(moreBtn);
        await new Promise((r) => setTimeout(r, 650));
        const afterGrow = collectTableSnapshot(best.element);
        if (addBatch(afterGrow.rows) === 0 && g > 0) break;
      }

      const scroller = findScrollableContainer(best.element);
      if (scroller) {
        const origTop = scroller.scrollTop;
        try {
          scroller.scrollTop = 0;
          await new Promise((r) => setTimeout(r, 180));
          addBatch(collectTableSnapshot(best.element).rows);

          let staleSteps = 0;
          const stepPx = Math.max(180, Math.floor((scroller.clientHeight || 300) * 0.72));
          for (let step = 0; step < 90 && !stopScrollRequested; step++) {
            const prevTop = scroller.scrollTop;
            const maxTop = Math.max(0, scroller.scrollHeight - scroller.clientHeight);
            if (prevTop >= maxTop - 4) break;
            scroller.scrollTop = Math.min(maxTop, prevTop + stepPx);
            scroller.dispatchEvent(new Event('scroll', { bubbles: true }));
            await new Promise((r) => setTimeout(r, 230));
            const snap = collectTableSnapshot(best.element);
            const added = addBatch(snap.rows);
            if (added === 0 && scroller.scrollTop === prevTop) {
              staleSteps += 1;
            } else {
              staleSteps = 0;
            }
            if (staleSteps >= 3) break;
          }
        } finally {
          scroller.scrollTop = origTop;
        }
      }
    }

    const headers = best.snap.headers;
    const rows = Array.from(mapRows.values());
    const detectedType =
      opts && opts.preferredType && opts.preferredType !== 'auto'
        ? opts.preferredType
        : detectReportTypeFromContext(headers);

    return {
      batchId: 'sync_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 6),
      reportType: detectedType,
      reportLabel: reportTypeLabel(detectedType),
      sourceTitle: cleanText(document.title || ''),
      sourceUrl: location.href,
      capturedAtIso: new Date().toISOString(),
      headers,
      rows,
      rowCount: rows.length,
      colCount: headers.length,
      score: best.score,
    };
  }

  // ---- Safe DOM Builders ----
  function el(tag, styles, text, attrs) {
    const node = document.createElement(tag);
    if (styles) Object.assign(node.style, styles);
    if (text !== undefined && text !== null) node.textContent = String(text);
    if (attrs) {
      Object.keys(attrs).forEach((k) => {
        if (k === 'onClick') node.addEventListener('click', attrs[k]);
        else if (k === 'onChange') node.addEventListener('change', attrs[k]);
        else if (k === 'onInput') node.addEventListener('input', attrs[k]);
        else if (k === 'value') node.value = attrs[k];
        else if (k === 'checked') node.checked = Boolean(attrs[k]);
        else if (k === 'title') node.title = attrs[k];
        else node.setAttribute(k, attrs[k]);
      });
    }
    return node;
  }

  function clearNode(node) {
    while (node && node.firstChild) node.removeChild(node.firstChild);
  }

  function downloadCsvFromCandidate(cand) {
    if (!cand || !cand.rows || cand.rows.length === 0) return;
    const esc = (v) => {
      const s = String(v == null ? '' : v);
      return /[",\\r\\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
    };
    const lines = [cand.headers.map(esc).join(','), ...cand.rows.map((r) => r.map(esc).join(','))];
    const blob = new Blob(['\\uFEFF' + lines.join('\\r\\n')], { type: 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'SAP_' + cand.reportType + '_' + new Date().toISOString().slice(0, 16).replace(/[:T]/g, '-') + '.csv';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1200);
  }

  // Element Picker across frames
  document.addEventListener(
    'mouseover',
    (ev) => {
      if (!pickRole) return;
      const t = ev.target;
      if (!t || (hudRoot && hudRoot.contains(t))) return;
      if (pickHighlightEl && pickHighlightEl !== t) {
        pickHighlightEl.style.outline = '';
      }
      pickHighlightEl = t;
      t.style.outline = '2px solid #0284c7';
    },
    true
  );

  document.addEventListener(
    'click',
    (ev) => {
      if (!pickRole) return;
      const t = ev.target;
      if (hudRoot && hudRoot.contains(t)) return;
      ev.preventDefault();
      ev.stopPropagation();
      if (pickHighlightEl) {
        pickHighlightEl.style.outline = '';
        pickHighlightEl = null;
      }
      const clickable = t.closest('button, [role="button"], a') || t;
      const entry = buildCalEntry(clickable);
      const roleSaved = pickRole;
      pickRole = '';
      if (entry) {
        chrome.runtime.sendMessage({ type: 'SAVE_SYNC_CALIBRATION', role: roleSaved, entry });
      }
    },
    true
  );

  let uiRefs = {};

  function buildHud() {
    if (!IS_TOP || hudRoot) return;
    const pal = THEME_PALETTES[settings.theme] || THEME_PALETTES.light;
    hudRoot = el('div', {
      position: 'fixed',
      top: '14px',
      right: settings.dockSide === 'left' ? 'auto' : '14px',
      left: settings.dockSide === 'left' ? '14px' : 'auto',
      width: (settings.hudWidth || 440) + 'px',
      maxWidth: 'calc(100vw - 24px)',
      maxHeight: settings.hudHeight > 120 ? settings.hudHeight + 'px' : '88vh',
      zIndex: '2147483646',
      background: pal.bg,
      color: pal.text,
      border: '1px solid ' + pal.bdr,
      borderRadius: '10px',
      boxShadow: '0 14px 36px rgba(15,23,42,0.22)',
      fontFamily: "'Segoe UI', -apple-system, BlinkMacSystemFont, sans-serif",
      fontSize: '12px',
      display: hudOpen ? 'flex' : 'none',
      flexDirection: 'column',
      overflow: 'hidden',
      opacity: String((settings.opacity || 100) / 100),
    });

    const hdr = el('div', {
      background: pal.hdr,
      color: pal.hdrTxt,
      padding: '8px 10px',
      display: 'flex',
      alignItems: 'center',
      justifyContent: 'space-between',
      gap: '6px',
      cursor: 'move',
      userSelect: 'none',
      flexShrink: '0',
    });
    const titleSpan = el('span', { fontWeight: '700', fontSize: '12px', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }, 'GD · SAP Sync Bot v1.4');
    const hdrBtns = el('div', { display: 'flex', alignItems: 'center', gap: '4px', flexShrink: '0' });

    const makeHdrBtn = (label, title, onClick) =>
      el(
        'button',
        {
          background: 'rgba(255,255,255,0.14)',
          color: pal.hdrTxt,
          border: '1px solid rgba(255,255,255,0.22)',
          borderRadius: '5px',
          padding: '2px 6px',
          fontSize: '10.5px',
          fontWeight: '700',
          cursor: 'pointer',
        },
        label,
        { type: 'button', title, onClick }
      );

    hdrBtns.appendChild(
      makeHdrBtn('Theme', 'Theme badlein (Light / Dark / Fiori / Contrast)', () => {
        const nextIdx = (THEMES_ORDER.indexOf(settings.theme) + 1) % THEMES_ORDER.length;
        saveSettingsPatch({ theme: THEMES_ORDER[nextIdx] });
      })
    );
    hdrBtns.appendChild(
      makeHdrBtn(settings.dockSide === 'left' ? 'Dock R' : 'Dock L', 'Left ya Right dock karein', () => {
        saveSettingsPatch({ dockSide: settings.dockSide === 'left' ? 'right' : 'left' });
      })
    );
    hdrBtns.appendChild(
      makeHdrBtn(settings.miniMode ? '+' : '—', 'Mini-Pill Collapse / Expand (Alt+M)', () => {
        saveSettingsPatch({ miniMode: !settings.miniMode });
      })
    );
    hdrBtns.appendChild(
      makeHdrBtn('×', 'Close HUD (Alt+Shift+Y)', () => {
        chrome.runtime.sendMessage({ type: 'SET_SYNC_HUD_OPEN', open: false });
      })
    );

    hdr.appendChild(titleSpan);
    hdr.appendChild(hdrBtns);

    hdr.addEventListener('mousedown', (ev) => {
      if (ev.target && ev.target.tagName === 'BUTTON') return;
      const rect = hudRoot.getBoundingClientRect();
      dragState = { dx: ev.clientX - rect.left, dy: ev.clientY - rect.top };
    });

    const body = el('div', {
      padding: '10px',
      display: settings.miniMode ? 'none' : 'flex',
      flexDirection: 'column',
      gap: '8px',
      overflowY: 'auto',
    });

    // Report Type Selector Bar
    const modeRow = el('div', { display: 'flex', flexWrap: 'wrap', gap: '4px' });
    const modeDefs = [
      { id: 'auto', label: 'Auto Detect' },
      { id: 'pending_orders', label: 'VA05 Pending' },
      { id: 'fg_stock', label: 'MB52 Stock' },
      { id: 'billing_obd', label: 'VL06O Monitor' },
    ];
    const modeBtns = {};
    modeDefs.forEach((md) => {
      const btn = el(
        'button',
        {
          flex: '1',
          padding: '5px 6px',
          borderRadius: '6px',
          fontSize: '10.5px',
          fontWeight: '700',
          cursor: 'pointer',
          border: '1px solid ' + pal.bdr,
          background: pal.btnBg,
          color: pal.btnTxt,
          whiteSpace: 'nowrap',
        },
        md.label,
        {
          type: 'button',
          onClick: () => {
            selectedMode = md.id;
            if (currentCandidate && md.id !== 'auto') {
              currentCandidate.reportType = md.id;
              currentCandidate.reportLabel = reportTypeLabel(md.id);
              chrome.runtime.sendMessage({ type: 'SAVE_CAPTURED_SLOT', payload: currentCandidate });
            }
            syncHud();
          },
        }
      );
      modeBtns[md.id] = btn;
      modeRow.appendChild(btn);
    });

    // Primary Scan Actions
    const actRow = el('div', { display: 'flex', flexWrap: 'wrap', gap: '6px' });
    const scanBtn = el(
      'button',
      {
        flex: '1',
        padding: '7px 8px',
        borderRadius: '7px',
        border: 'none',
        background: '#0369a1',
        color: '#ffffff',
        fontWeight: '700',
        fontSize: '11.5px',
        cursor: 'pointer',
      },
      'Scan Visible (Alt+P)',
      { type: 'button', onClick: () => void triggerScan(false) }
    );
    const scrollScanBtn = el(
      'button',
      {
        flex: '1',
        padding: '7px 8px',
        borderRadius: '7px',
        border: 'none',
        background: '#0f766e',
        color: '#ffffff',
        fontWeight: '700',
        fontSize: '11.5px',
        cursor: 'pointer',
      },
      'Scan + Scroll All',
      { type: 'button', onClick: () => void triggerScan(true) }
    );
    const syncAppBtn = el(
      'button',
      {
        flex: '1',
        padding: '7px 8px',
        borderRadius: '7px',
        border: 'none',
        background: '#15803d',
        color: '#ffffff',
        fontWeight: '700',
        fontSize: '11.5px',
        cursor: 'pointer',
      },
      'Sync → App (Alt+N)',
      { type: 'button', onClick: () => syncCurrentOrAllToApp(false) }
    );
    actRow.appendChild(scanBtn);
    actRow.appendChild(scrollScanBtn);
    actRow.appendChild(syncAppBtn);

    // Hourly Dual-Tab Auto-Schedule Card (VA05 Pending + Stock Multiple Material)
    const schedCard = el('div', {
      background: pal.card,
      border: '1px solid ' + pal.bdr,
      borderRadius: '7px',
      padding: '8px 9px',
      display: 'flex',
      flexDirection: 'column',
      gap: '6px',
    });
    const schedHdr = el('div', { display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '6px' });
    schedHdr.appendChild(el('span', { fontWeight: '700', fontSize: '11px' }, 'Hourly Auto-Refresh (Pending + Stock Multi-Mat)'));

    // Interval Buttons (OFF, 15m, 30m, 60m)
    const intRow = el('div', { display: 'flex', alignItems: 'center', gap: '4px' });
    const intBtns = {};
    [
      { m: 0, lbl: 'OFF' },
      { m: 15, lbl: '15m' },
      { m: 30, lbl: '30m' },
      { m: 60, lbl: '1 Hr (60m)' },
    ].forEach((opt) => {
      const b = el(
        'button',
        {
          flex: '1',
          padding: '4px 6px',
          borderRadius: '5px',
          border: '1px solid ' + pal.bdr,
          background: pal.btnBg,
          color: pal.btnTxt,
          fontSize: '10.5px',
          fontWeight: '700',
          cursor: 'pointer',
        },
        opt.lbl,
        {
          type: 'button',
          onClick: () => {
            chrome.runtime.sendMessage({
              type: 'SET_SYNC_SCHEDULE',
              patch: { intervalMinutes: opt.m },
            });
          },
        }
      );
      intBtns[opt.m] = b;
      intRow.appendChild(b);
    });

    // Post-Go Wait (10-20s) + Smart/Reload toggle + Shared Subfolder Path
    const waitPathRow = el('div', { display: 'flex', alignItems: 'center', gap: '4px', flexWrap: 'wrap' });
    waitPathRow.appendChild(el('span', { fontSize: '10px', color: pal.muted, whiteSpace: 'nowrap' }, 'Wait Go:'));
    const waitBtns = {};
    [10, 13, 15, 20].forEach((sec) => {
      const wb = el(
        'button',
        {
          padding: '2px 6px',
          borderRadius: '4px',
          border: '1px solid ' + pal.bdr,
          background: pal.btnBg,
          color: pal.btnTxt,
          fontSize: '10px',
          fontWeight: '700',
          cursor: 'pointer',
        },
        sec + 's',
        {
          type: 'button',
          title: 'Go click ke itne sec baad Export trigger hoga',
          onClick: () => {
            chrome.runtime.sendMessage({ type: 'SET_SYNC_SCHEDULE', patch: { postGoWaitSec: sec } });
          },
        }
      );
      waitBtns[sec] = wb;
      waitPathRow.appendChild(wb);
    });
    const reloadModeBtn = el(
      'button',
      {
        padding: '2px 6px',
        borderRadius: '4px',
        border: '1px solid ' + pal.bdr,
        background: pal.btnBg,
        color: pal.btnTxt,
        fontSize: '10px',
        fontWeight: '700',
        cursor: 'pointer',
        whiteSpace: 'nowrap',
      },
      'Reload: Smart',
      {
        type: 'button',
        title: 'Smart = Go button live hai to bina page reload Go dabaye (filters safe). Always = har baar F5 reload kare.',
        onClick: () => {
          chrome.runtime.sendMessage({ type: 'SET_SYNC_SCHEDULE', patch: { reloadBeforeGo: !Boolean(schedule.reloadBeforeGo) } });
        },
      }
    );
    waitPathRow.appendChild(reloadModeBtn);
    waitPathRow.appendChild(el('span', { fontSize: '10px', color: pal.muted, marginLeft: '2px' }, 'Folder:'));
    const folderInput = el('input', {
      flex: '1',
      minWidth: '72px',
      padding: '3px 6px',
      borderRadius: '5px',
      border: '1px solid ' + pal.bdr,
      background: pal.bg,
      color: pal.text,
      fontSize: '10.5px',
      fontFamily: 'Consolas, monospace',
    }, null, {
      type: 'text',
      placeholder: 'SAP_Sync (ya blank)',
      title: 'Subfolder inside Chrome Default Downloads (agar DL folder D:\\SAP_Sync hai to blank rakhein)',
      onChange: (ev) => {
        chrome.runtime.sendMessage({ type: 'SET_SYNC_SCHEDULE', patch: { subfolder: ev.target.value.trim() } });
      },
    });
    waitPathRow.appendChild(folderInput);

    // Helper for small calibration/pin buttons
    const makeMiniBtn = (txt, title, onClick) =>
      el(
        'button',
        {
          padding: '3px 6px',
          borderRadius: '4px',
          border: '1px solid ' + pal.bdr,
          background: pal.btnBg,
          color: pal.btnTxt,
          fontSize: '10px',
          fontWeight: '700',
          cursor: 'pointer',
          whiteSpace: 'nowrap',
        },
        txt,
        { type: 'button', title, onClick }
      );

    // Job Row 1: Pending Order (va05.xlsx)
    const vaRow = el('div', { display: 'flex', alignItems: 'center', gap: '4px' });
    const pinVaBtn = makeMiniBtn('Pin VA05', 'Is current tab ko Pending Order (VA05) ke liye pin karein', () => {
      chrome.runtime.sendMessage({ type: 'SET_SYNC_SCHEDULE', pinCurrentSenderTab: true, pinRole: 'pending', patch: {} }, () => {
        if (uiRefs.statusBanner) uiRefs.statusBanner.textContent = 'Pending Order tab pin ho gaya!';
      });
    });
    const pickGoBtn = makeMiniBtn('Go', 'Pending Order screen par blue Go button sikhayein', () => {
      pickRole = 'goBtn';
      if (uiRefs.statusBanner) uiRefs.statusBanner.textContent = 'Pending Order tab par "Go" button par click karein...';
    });
    const pickExportBtn = makeMiniBtn('Exp v', 'Pending Order screen par Excel dropdown arrow (v) sikhayein', () => {
      pickRole = 'exportBtn';
      if (uiRefs.statusBanner) uiRefs.statusBanner.textContent = 'Pending Order Excel icon ke arrow (v) par click karein...';
    });
    const nameInput = el('input', {
      flex: '1',
      minWidth: '75px',
      padding: '3px 6px',
      borderRadius: '5px',
      border: '1px solid ' + pal.bdr,
      background: pal.bg,
      color: pal.text,
      fontSize: '10.5px',
      fontFamily: 'Consolas, monospace',
    }, null, {
      type: 'text',
      placeholder: 'va05.xlsx',
      title: 'Pending Order overwrite filename (.xlsx auto add hoga)',
      onChange: (ev) => {
        chrome.runtime.sendMessage({ type: 'SET_SYNC_SCHEDULE', patch: { overwriteFilename: ev.target.value || 'va05.xlsx' } });
      },
    });
    vaRow.appendChild(pinVaBtn);
    vaRow.appendChild(pickGoBtn);
    vaRow.appendChild(pickExportBtn);
    vaRow.appendChild(nameInput);

    // Job Row 2: Stock - Multiple Materials (stock.xlsx)
    const stRow = el('div', { display: 'flex', alignItems: 'center', gap: '4px' });
    const pinStBtn = makeMiniBtn('Pin Stock', 'Is current tab ko Stock - Multiple Materials ke liye pin karein', () => {
      chrome.runtime.sendMessage({ type: 'SET_SYNC_SCHEDULE', pinCurrentSenderTab: true, pinRole: 'stock', patch: {} }, () => {
        if (uiRefs.statusBanner) uiRefs.statusBanner.textContent = 'Stock Multiple Material tab pin ho gaya!';
      });
    });
    const pickStGoBtn = makeMiniBtn('Go', 'Stock screen par Go button sikhayein', () => {
      pickRole = 'stockGoBtn';
      if (uiRefs.statusBanner) uiRefs.statusBanner.textContent = 'Stock Multiple Material tab par "Go" button par click karein...';
    });
    const pickStExpBtn = makeMiniBtn('Exp', 'Stock screen par Excel Export button/arrow sikhayein', () => {
      pickRole = 'stockExportBtn';
      if (uiRefs.statusBanner) uiRefs.statusBanner.textContent = 'Stock Multiple Material Excel Export icon par click karein...';
    });
    const stockNameInput = el('input', {
      flex: '1',
      minWidth: '75px',
      padding: '3px 6px',
      borderRadius: '5px',
      border: '1px solid ' + pal.bdr,
      background: pal.bg,
      color: pal.text,
      fontSize: '10.5px',
      fontFamily: 'Consolas, monospace',
    }, null, {
      type: 'text',
      placeholder: 'stock.xlsx',
      title: 'Stock Multiple Material overwrite filename (.xlsx auto add hoga)',
      onChange: (ev) => {
        chrome.runtime.sendMessage({ type: 'SET_SYNC_SCHEDULE', patch: { stockFilename: ev.target.value || 'stock.xlsx' } });
      },
    });
    stRow.appendChild(pinStBtn);
    stRow.appendChild(pickStGoBtn);
    stRow.appendChild(pickStExpBtn);
    stRow.appendChild(stockNameInput);

    // Run Full Dual Cycle Button
    const calRow = el('div', { display: 'flex', gap: '4px' });
    const runCycleNowBtn = el(
      'button',
      {
        flex: '1',
        padding: '5px 8px',
        borderRadius: '5px',
        border: 'none',
        background: '#b45309',
        color: '#ffffff',
        fontSize: '10.5px',
        fontWeight: '700',
        cursor: 'pointer',
      },
      'Run Auto Cycle Now (Stock + VA05)',
      {
        type: 'button',
        title: 'Pinned tabs (Stock + Pending Order) par Reload -> Go -> 13s -> Export Overwrite turant chalayein',
        onClick: () => {
          if (uiRefs.statusBanner) uiRefs.statusBanner.textContent = 'Auto Cycle chal raha hai (Stock + Pending Order)...';
          chrome.runtime.sendMessage({ type: 'RUN_FULL_HOURLY_CYCLE_NOW', tabId: 0 });
        },
      }
    );
    calRow.appendChild(runCycleNowBtn);

    const schedInfo = el('div', { fontSize: '10px', color: pal.muted, lineHeight: '1.35' }, 'Timer OFF · Pin VA05 aur/ya Pin Stock dabayein');

    schedCard.appendChild(schedHdr);
    schedCard.appendChild(intRow);
    schedCard.appendChild(waitPathRow);
    schedCard.appendChild(vaRow);
    schedCard.appendChild(stRow);
    schedCard.appendChild(calRow);
    schedCard.appendChild(schedInfo);

    // Status Banner
    const statusBanner = el(
      'div',
      {
        background: pal.card,
        border: '1px solid ' + pal.bdr,
        borderRadius: '7px',
        padding: '7px 9px',
        fontSize: '11px',
        lineHeight: '1.45',
      },
      'Ready — SAP VA05, MB52 ya VL06O report open karke Scan ya Run Cycle dabayein.'
    );

    const previewCard = el('div', {
      background: pal.card,
      border: '1px solid ' + pal.bdr,
      borderRadius: '7px',
      padding: '6px 8px',
      fontSize: '10.5px',
      display: 'none',
      flexDirection: 'column',
      gap: '4px',
      maxHeight: '125px',
      overflowY: 'auto',
    });

    const slotsCard = el('div', {
      background: pal.card,
      border: '1px solid ' + pal.bdr,
      borderRadius: '7px',
      padding: '7px 9px',
      display: 'flex',
      flexDirection: 'column',
      gap: '5px',
    });
    const slotsHdr = el('div', { display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '6px' });
    slotsHdr.appendChild(el('span', { fontWeight: '700', fontSize: '11px' }, 'Captured SAP Slots (FG → VA05 → VL06O)'));
    const syncAllRow = el('div', { display: 'flex', gap: '4px' });
    const syncAllBtn = el(
      'button',
      {
        padding: '3px 8px',
        borderRadius: '5px',
        border: 'none',
        background: '#1d4ed8',
        color: '#ffffff',
        fontSize: '10.5px',
        fontWeight: '700',
        cursor: 'pointer',
      },
      'Sync All',
      { type: 'button', onClick: () => syncCurrentOrAllToApp(true) }
    );
    const csvBtn = el(
      'button',
      {
        padding: '3px 7px',
        borderRadius: '5px',
        border: '1px solid ' + pal.bdr,
        background: pal.btnBg,
        color: pal.btnTxt,
        fontSize: '10.5px',
        fontWeight: '700',
        cursor: 'pointer',
      },
      'CSV',
      { type: 'button', onClick: () => downloadCsvFromCandidate(currentCandidate) }
    );
    const clrBtn = el(
      'button',
      {
        padding: '3px 7px',
        borderRadius: '5px',
        border: '1px solid ' + pal.bdr,
        background: pal.btnBg,
        color: pal.muted,
        fontSize: '10.5px',
        fontWeight: '700',
        cursor: 'pointer',
      },
      'Clear',
      {
        type: 'button',
        onClick: () => {
          currentCandidate = null;
          chrome.runtime.sendMessage({ type: 'CLEAR_SLOT' });
        },
      }
    );
    syncAllRow.appendChild(syncAllBtn);
    syncAllRow.appendChild(csvBtn);
    syncAllRow.appendChild(clrBtn);
    slotsHdr.appendChild(syncAllRow);
    const slotsBody = el('div', { display: 'flex', flexDirection: 'column', gap: '3px', fontSize: '10.5px' });
    slotsCard.appendChild(slotsHdr);
    slotsCard.appendChild(slotsBody);

    const miniBar = el('div', {
      padding: '5px 10px',
      display: settings.miniMode ? 'flex' : 'none',
      alignItems: 'center',
      justifyContent: 'space-between',
      gap: '8px',
      fontSize: '11px',
    });
    const miniLbl = el('span', { fontWeight: '700' }, 'Idle');
    const miniSyncBtn = el(
      'button',
      {
        padding: '3px 8px',
        borderRadius: '5px',
        border: 'none',
        background: '#0369a1',
        color: '#ffffff',
        fontWeight: '700',
        fontSize: '10.5px',
        cursor: 'pointer',
      },
      'Scan & Sync',
      { type: 'button', onClick: () => void triggerScan(false) }
    );
    miniBar.appendChild(miniLbl);
    miniBar.appendChild(miniSyncBtn);

    const footer = el(
      'div',
      {
        fontSize: '10px',
        color: pal.muted,
        display: 'flex',
        justifyContent: 'space-between',
        alignItems: 'center',
      },
      'Hotkeys: Alt+P Scan · Alt+N Sync→App · Alt+M Mini · Esc Stop'
    );

    body.appendChild(modeRow);
    body.appendChild(actRow);
    body.appendChild(schedCard);
    body.appendChild(statusBanner);
    body.appendChild(previewCard);
    body.appendChild(slotsCard);
    body.appendChild(footer);

    hudRoot.appendChild(hdr);
    hudRoot.appendChild(miniBar);
    hudRoot.appendChild(body);
    document.documentElement.appendChild(hudRoot);

    uiRefs = {
      hdr,
      body,
      miniBar,
      miniLbl,
      modeBtns,
      intBtns,
      waitBtns,
      reloadModeBtn,
      folderInput,
      pinVaBtn,
      pickGoBtn,
      pickExportBtn,
      nameInput,
      pinStBtn,
      pickStGoBtn,
      pickStExpBtn,
      stockNameInput,
      schedInfo,
      scanBtn,
      scrollScanBtn,
      syncAppBtn,
      statusBanner,
      previewCard,
      slotsBody,
      syncAllBtn,
      csvBtn,
    };

    window.addEventListener('mousemove', (ev) => {
      if (!dragState || !hudRoot) return;
      hudRoot.style.left = Math.max(4, Math.min(window.innerWidth - 120, ev.clientX - dragState.dx)) + 'px';
      hudRoot.style.top = Math.max(4, Math.min(window.innerHeight - 60, ev.clientY - dragState.dy)) + 'px';
      hudRoot.style.right = 'auto';
    });
    window.addEventListener('mouseup', () => {
      dragState = null;
    });
  }

  function applyPaletteToHud() {
    if (!hudRoot) return;
    const pal = THEME_PALETTES[settings.theme] || THEME_PALETTES.light;
    hudRoot.style.background = pal.bg;
    hudRoot.style.color = pal.text;
    hudRoot.style.borderColor = pal.bdr;
    hudRoot.style.opacity = String((settings.opacity || 100) / 100);
    if (!dragState && hudRoot.style.left === 'auto') {
      hudRoot.style.right = settings.dockSide === 'left' ? 'auto' : '14px';
    }
    if (uiRefs.hdr) {
      uiRefs.hdr.style.background = pal.hdr;
      uiRefs.hdr.style.color = pal.hdrTxt;
    }
    if (uiRefs.body) uiRefs.body.style.display = settings.miniMode ? 'none' : 'flex';
    if (uiRefs.miniBar) uiRefs.miniBar.style.display = settings.miniMode ? 'flex' : 'none';
  }

  function syncHud() {
    if (!IS_TOP) return;
    if (!hudRoot) buildHud();
    if (!hudRoot) return;
    hudRoot.style.display = hudOpen ? 'flex' : 'none';
    applyPaletteToHud();

    const pal = THEME_PALETTES[settings.theme] || THEME_PALETTES.light;
    Object.keys(uiRefs.modeBtns || {}).forEach((k) => {
      const btn = uiRefs.modeBtns[k];
      const active = selectedMode === k;
      btn.style.background = active ? pal.accent : pal.btnBg;
      btn.style.color = active ? '#ffffff' : pal.btnTxt;
      btn.style.borderColor = active ? pal.accent : pal.bdr;
    });

    const curInt = Number(schedule.intervalMinutes) || 0;
    Object.keys(uiRefs.intBtns || {}).forEach((k) => {
      const btn = uiRefs.intBtns[k];
      const active = curInt === Number(k);
      btn.style.background = active ? (curInt > 0 ? '#0f766e' : '#334155') : pal.btnBg;
      btn.style.color = active ? '#ffffff' : pal.btnTxt;
    });

    const curWait = Number(schedule.postGoWaitSec) || 13;
    Object.keys(uiRefs.waitBtns || {}).forEach((k) => {
      const btn = uiRefs.waitBtns[k];
      const active = curWait === Number(k);
      btn.style.background = active ? '#0369a1' : pal.btnBg;
      btn.style.color = active ? '#ffffff' : pal.btnTxt;
    });
    if (uiRefs.reloadModeBtn) {
      const alwaysReload = Boolean(schedule.reloadBeforeGo);
      uiRefs.reloadModeBtn.textContent = alwaysReload ? 'Reload: Always' : 'Reload: Smart';
      uiRefs.reloadModeBtn.style.background = alwaysReload ? '#b45309' : '#0f766e';
      uiRefs.reloadModeBtn.style.color = '#ffffff';
    }

    if (uiRefs.folderInput && document.activeElement !== uiRefs.folderInput) {
      uiRefs.folderInput.value = schedule.subfolder !== undefined ? schedule.subfolder : 'SAP_Sync';
    }
    if (uiRefs.nameInput && document.activeElement !== uiRefs.nameInput) {
      uiRefs.nameInput.value = schedule.overwriteFilename || 'va05.xlsx';
    }
    if (uiRefs.stockNameInput && document.activeElement !== uiRefs.stockNameInput) {
      uiRefs.stockNameInput.value = schedule.stockFilename || 'stock.xlsx';
    }
    if (uiRefs.pinVaBtn) {
      uiRefs.pinVaBtn.textContent = schedule.targetTabId ? 'VA05 ✓' : 'Pin VA05';
      uiRefs.pinVaBtn.style.color = schedule.targetTabId ? '#15803d' : pal.btnTxt;
    }
    if (uiRefs.pinStBtn) {
      uiRefs.pinStBtn.textContent = schedule.stockTabId ? 'Stock ✓' : 'Pin Stock';
      uiRefs.pinStBtn.style.color = schedule.stockTabId ? '#15803d' : pal.btnTxt;
    }
    if (uiRefs.pickGoBtn) {
      uiRefs.pickGoBtn.textContent = calibration.goBtn ? 'Go ✓' : 'Go';
    }
    if (uiRefs.pickExportBtn) {
      uiRefs.pickExportBtn.textContent = calibration.exportBtn ? 'Exp v ✓' : 'Exp v';
    }
    if (uiRefs.pickStGoBtn) {
      uiRefs.pickStGoBtn.textContent = calibration.stockGoBtn ? 'Go ✓' : 'Go';
    }
    if (uiRefs.pickStExpBtn) {
      uiRefs.pickStExpBtn.textContent = calibration.stockExportBtn ? 'Exp ✓' : 'Exp';
    }
    if (uiRefs.schedInfo) {
      const nextLbl =
        curInt > 0 && schedule.nextRunAt > 0
          ? 'Auto ' + curInt + 'm ON · Next: ' + new Date(schedule.nextRunAt).toLocaleTimeString()
          : 'Auto Timer OFF';
      const vaLbl = schedule.targetTabId ? ' · VA05✓' : '';
      const stLbl = schedule.stockTabId ? ' · Stock✓' : '';
      uiRefs.schedInfo.textContent = nextLbl + vaLbl + stLbl + (schedule.lastCycleMsg ? ' | ' + schedule.lastCycleMsg : '');
    }

    if (uiRefs.scanBtn) uiRefs.scanBtn.disabled = isScanning;
    if (uiRefs.scrollScanBtn) {
      uiRefs.scrollScanBtn.textContent = isScanning ? 'Scanning... (Esc)' : 'Scan + Scroll All';
    }
    if (uiRefs.syncAppBtn) {
      uiRefs.syncAppBtn.disabled = !currentCandidate || !(currentCandidate.rowCount > 0);
      uiRefs.syncAppBtn.style.opacity = !currentCandidate || !(currentCandidate.rowCount > 0) ? '0.5' : '1';
    }
    if (uiRefs.csvBtn) {
      uiRefs.csvBtn.disabled = !currentCandidate || !(currentCandidate.rowCount > 0);
    }

    if (uiRefs.miniLbl) {
      uiRefs.miniLbl.textContent = isScanning
        ? 'Scanning table...'
        : currentCandidate
        ? currentCandidate.reportLabel + ' · ' + currentCandidate.rowCount + ' rows'
        : curInt > 0
        ? 'Auto ' + curInt + 'm ON'
        : 'SAP Sync Ready';
    }

    if (uiRefs.previewCard) {
      clearNode(uiRefs.previewCard);
      if (currentCandidate && currentCandidate.rows && currentCandidate.rows.length > 0) {
        uiRefs.previewCard.style.display = 'flex';
        uiRefs.previewCard.appendChild(
          el(
            'div',
            { fontWeight: '700', color: pal.accent },
            currentCandidate.reportLabel + ' — ' + currentCandidate.rowCount + ' rows × ' + currentCandidate.colCount + ' cols'
          )
        );
        uiRefs.previewCard.appendChild(
          el('div', { fontWeight: '700', color: pal.muted, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }, currentCandidate.headers.slice(0, 6).join(' | '))
        );
        currentCandidate.rows.slice(0, 4).forEach((r) => {
          uiRefs.previewCard.appendChild(
            el('div', { fontFamily: 'Consolas, monospace', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }, r.slice(0, 6).join(' | '))
          );
        });
      } else {
        uiRefs.previewCard.style.display = 'none';
      }
    }

    if (uiRefs.slotsBody) {
      clearNode(uiRefs.slotsBody);
      const slotOrder = [
        { k: 'fg_stock', label: '1. MB52 Stock' },
        { k: 'pending_orders', label: '2. VA05 Pending' },
        { k: 'billing_obd', label: '3. VL06O Monitor' },
      ];
      let filledCount = 0;
      slotOrder.forEach((item) => {
        const s = slotsState[item.k];
        if (s && s.rowCount > 0) filledCount += 1;
        const rowDiv = el('div', { display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontFamily: 'Consolas, monospace' });
        rowDiv.appendChild(el('span', { fontWeight: '700' }, item.label));
        rowDiv.appendChild(
          el(
            'span',
            { color: s && s.rowCount > 0 ? '#15803d' : pal.muted, fontWeight: s && s.rowCount > 0 ? '700' : '400' },
            s && s.rowCount > 0 ? s.rowCount + ' rows captured' : '— empty'
          )
        );
        uiRefs.slotsBody.appendChild(rowDiv);
      });
      if (uiRefs.syncAllBtn) {
        uiRefs.syncAllBtn.textContent = 'Sync All (' + filledCount + ')';
        uiRefs.syncAllBtn.disabled = filledCount === 0;
        uiRefs.syncAllBtn.style.opacity = filledCount === 0 ? '0.5' : '1';
      }
    }
  }

  function saveSettingsPatch(patch) {
    settings = Object.assign({}, settings, patch || {});
    syncHud();
    chrome.runtime.sendMessage({ type: 'SET_SYNC_SETTINGS', patch });
  }

  async function triggerScan(autoScroll) {
    if (!IS_TOP || isScanning) return;
    isScanning = true;
    stopScrollRequested = false;
    if (uiRefs.statusBanner) {
      uiRefs.statusBanner.textContent = autoScroll
        ? 'SAP grid auto-scroll karke saari rows capture ho rahi hain...'
        : 'Visible SAP table scan ho rahi hai...';
    }
    syncHud();

    chrome.runtime.sendMessage(
      { type: 'REQUEST_TAB_SCAN', autoScroll: Boolean(autoScroll), preferredType: selectedMode },
      (res) => {
        void chrome.runtime.lastError;
        isScanning = false;
        if (!res || !res.ok || !res.best) {
          if (uiRefs.statusBanner) {
            uiRefs.statusBanner.textContent = 'Koi SAP VA05 / MB52 / VL06O data table nahi mili. Pehle SAP report run karein.';
          }
          syncHud();
          return;
        }
        currentCandidate = res.best;
        if (uiRefs.statusBanner) {
          uiRefs.statusBanner.textContent =
            'Captured ' + currentCandidate.rowCount + ' rows (' + currentCandidate.reportLabel + '). "Sync → App" dabayein ya next report scan karein!';
        }
        chrome.runtime.sendMessage({ type: 'SAVE_CAPTURED_SLOT', payload: currentCandidate });
        syncHud();
      }
    );
  }

  function syncCurrentOrAllToApp(syncAllSlots) {
    if (!IS_TOP) return;
    const list = [];
    if (syncAllSlots) {
      ['fg_stock', 'pending_orders', 'billing_obd'].forEach((k) => {
        if (slotsState[k] && slotsState[k].rowCount > 0) list.push(slotsState[k]);
      });
    } else if (currentCandidate && currentCandidate.rowCount > 0) {
      list.push(currentCandidate);
    }
    if (list.length === 0) {
      if (uiRefs.statusBanner) uiRefs.statusBanner.textContent = 'Sync karne se pehle kam se kam 1 table Scan karein.';
      return;
    }
    chrome.runtime.sendMessage({ type: 'PUSH_PAYLOADS_TO_APP', payloads: list }, (res) => {
      void chrome.runtime.lastError;
      if (uiRefs.statusBanner) {
        uiRefs.statusBanner.textContent = res && res.ok
          ? 'Synced ' + list.length + ' report(s) to GaadiDispatch! App tab automatically update ho jayega.'
          : 'Sync fail hua — dobara try karein.';
      }
      syncHud();
    });
  }

  function handleHotkeyAction(action) {
    if (!IS_TOP) return;
    if (action === 'TOGGLE_MINI') saveSettingsPatch({ miniMode: !settings.miniMode });
    else if (action === 'SCAN_OR_STOP') {
      if (isScanning) chrome.runtime.sendMessage({ type: 'STOP_TAB_SCAN' });
      else void triggerScan(false);
    } else if (action === 'SYNC_TO_APP') {
      syncCurrentOrAllToApp(false);
    }
  }

  document.addEventListener(
    'keydown',
    (ev) => {
      if (ev.key === 'Escape') {
        if (pickRole) {
          pickRole = '';
          if (pickHighlightEl) {
            pickHighlightEl.style.outline = '';
            pickHighlightEl = null;
          }
          return;
        }
        if (isScanning || (IS_TOP && hudOpen)) {
          stopScrollRequested = true;
          chrome.runtime.sendMessage({ type: 'SYNC_ESC_FORWARD' });
        }
        return;
      }
      if (!ev.altKey || ev.ctrlKey || ev.metaKey || ev.shiftKey) return;
      const tgt = ev.target;
      if (tgt && (tgt.tagName === 'INPUT' || tgt.tagName === 'TEXTAREA' || tgt.isContentEditable)) return;
      const k = (ev.key || '').toLowerCase();
      if (k !== 'p' && k !== 'n' && k !== 'm') return;
      if (IS_TOP && !hudOpen && !isScanning) return;
      ev.preventDefault();
      ev.stopPropagation();
      const action = k === 'p' ? 'SCAN_OR_STOP' : k === 'n' ? 'SYNC_TO_APP' : 'TOGGLE_MINI';
      if (IS_TOP) handleHotkeyAction(action);
      else chrome.runtime.sendMessage({ type: 'SYNC_HOTKEY_FORWARD', action });
    },
    true
  );

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    if (!msg || typeof msg !== 'object') return false;

    if (msg.type === 'SET_SYNC_HUD_OPEN' && IS_TOP) {
      hudOpen = Boolean(msg.open);
      syncHud();
      sendResponse({ ok: true });
      return false;
    }
    if (msg.type === 'GD_SYNC_SETTINGS_UPDATED' && IS_TOP && msg.settings) {
      settings = Object.assign({}, settings, msg.settings);
      syncHud();
      return false;
    }
    if (msg.type === 'GD_SYNC_CAL_UPDATED' && msg.calibration) {
      calibration = msg.calibration || {};
      if (IS_TOP) {
        if (uiRefs.statusBanner) uiRefs.statusBanner.textContent = 'Button calibration saved!';
        syncHud();
      }
      return false;
    }
    if (msg.type === 'GD_SYNC_SCHEDULE_UPDATED' && IS_TOP && msg.schedule) {
      schedule = Object.assign({}, schedule, msg.schedule);
      syncHud();
      return false;
    }
    if (msg.type === 'GD_SYNC_SLOTS_UPDATED' && IS_TOP && msg.slots) {
      slotsState = msg.slots || {};
      syncHud();
      return false;
    }
    if (msg.type === 'GD_SYNC_PUSH_LIVE_STATUS' && (IS_TOP || CAN_BRIDGE_APP) && msg.status) {
      publishStatusToAppDom(msg.status);
      return false;
    }
    if (msg.type === 'GD_SYNC_DELIVER_TO_APP' && (IS_TOP || CAN_BRIDGE_APP) && Array.isArray(msg.payloads)) {
      deliverPayloadsToAppDom(msg.payloads);
      return false;
    }
    if (msg.type === 'SYNC_HOTKEY_ACTION' && IS_TOP) {
      if (hudOpen || isScanning) handleHotkeyAction(msg.action);
      return false;
    }
    if (msg.type === 'STOP_FRAME_SCROLL') {
      stopScrollRequested = true;
      isScanning = false;
      if (IS_TOP) syncHud();
      return false;
    }
    if (msg.type === 'FRAME_PING_READY') {
      const dismissedError = dismissExpiredSessionModalIfPresent();
      const goBtn = findSapGoButton(msg.cal || calibration);
      chrome.runtime.sendMessage({
        type: 'FRAME_STEP_ACK',
        reqId: msg.reqId,
        goFound: Boolean(goBtn),
        dismissedError,
      });
      return false;
    }
    if (msg.type === 'FRAME_CLICK_GO') {
      const goBtn = findSapGoButton(msg.cal || calibration);
      const clicked = goBtn ? realClickElement(goBtn) : false;
      chrome.runtime.sendMessage({
        type: 'FRAME_STEP_ACK',
        reqId: msg.reqId,
        clicked,
      });
      return false;
    }
    if (msg.type === 'FRAME_CHECK_BUSY') {
      const busy = isSapBusyNow();
      const best = findBestSapTableElement();
      chrome.runtime.sendMessage({
        type: 'FRAME_STEP_ACK',
        reqId: msg.reqId,
        busy,
        hasRows: Boolean(best && best.snap && best.snap.rows.length > 0),
      });
      return false;
    }
    if (msg.type === 'FRAME_CLICK_EXPORT') {
      const expBtn = findSapExportButton(msg.cal || calibration);
      const clicked = expBtn ? realClickElement(expBtn) : false;
      chrome.runtime.sendMessage({
        type: 'FRAME_STEP_ACK',
        reqId: msg.reqId,
        clicked,
      });
      return false;
    }
    if (msg.type === 'FRAME_CLICK_EXPORT_AS_MENU') {
      const resMenu = clickExportAsMenuItemIfPresent();
      chrome.runtime.sendMessage({
        type: 'FRAME_STEP_ACK',
        reqId: msg.reqId,
        clickedMenu: Boolean(resMenu && resMenu.clickedMenu),
        dialogAlreadyOpen: Boolean(resMenu && resMenu.dialogAlreadyOpen),
      });
      return false;
    }
    if (msg.type === 'FRAME_CLICK_EXPORT_CONFIRM') {
      const clicked = clickFioriExportConfirmIfPresent();
      chrome.runtime.sendMessage({
        type: 'FRAME_STEP_ACK',
        reqId: msg.reqId,
        clicked,
      });
      return false;
    }
    if (msg.type === 'FRAME_SCAN_TABLE') {
      stopScrollRequested = false;
      void scanCurrentFrame({
        autoScroll: Boolean(msg.autoScroll),
        preferredType: msg.preferredType || 'auto',
      }).then((candidate) => {
        if (candidate && candidate.rowCount > 0) {
          chrome.runtime.sendMessage({
            type: 'FRAME_SCAN_RESULT',
            reqId: msg.reqId,
            candidate,
            completeNow: true,
          });
        }
      });
      return false;
    }
    return false;
  });

  if (IS_TOP || CAN_BRIDGE_APP) {
    chrome.runtime.sendMessage({ type: 'GET_SYNC_STATE' }, (res) => {
      void chrome.runtime.lastError;
      if (res && res.ok) {
        slotsState = res.slots || {};
        settings = Object.assign({}, settings, res.settings || {});
        calibration = res.calibration || {};
        schedule = Object.assign({}, schedule, res.schedule || {});
        hudOpen = Boolean(res.hudOpen);
        if (IS_TOP && hudOpen) syncHud();
        if (res.liveStatus) publishStatusToAppDom(res.liveStatus);
      }
      pullPendingForAppPage();
      setTimeout(pullPendingForAppPage, 1600);
    });

    window.addEventListener('message', (ev) => {
      if (ev.source !== window || !ev.data || ev.data.source !== 'GD_APP_CMD') return;
      if (ev.data.action === 'REQUEST_SYNC_STATUS') {
        pullPendingForAppPage();
      } else if (ev.data.action === 'ACK_SAP_SYNC_BATCH' && Array.isArray(ev.data.batchIds)) {
        chrome.runtime.sendMessage({ type: 'ACK_PENDING_PUSH', batchIds: ev.data.batchIds }, () => {
          void chrome.runtime.lastError;
        });
      } else if (ev.data.action === 'REMOTE_RUN_SYNC_CYCLE') {
        chrome.runtime.sendMessage({ type: 'RUN_FULL_HOURLY_CYCLE_NOW', tabId: 0 }, () => {
          void chrome.runtime.lastError;
        });
      }
    });
    window.addEventListener('focus', pullPendingForAppPage);
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') pullPendingForAppPage();
    });
  }
})();
`;

const EXT_SYNC_README_TXT = `GaadiDispatch SAP Fiori Auto-Sync Bot v1.4 (Dual-Tab: Pending Order + Stock Multiple Material)
================================================================================================

EK HI BOT SE DONO SAP TABS AUTOMATICALLY CHALAYEIN:
1. Tab 1 (Pending Order / VA05) par Alt+Shift+Y dabayein:
   - "Pin VA05" dabayein, Go aur Exp v button sikhayein, filename: va05.xlsx
2. Tab 2 (Stock - Multiple Materials) par Alt+Shift+Y dabayein:
   - "Pin Stock" dabayein, Go aur Exp button sikhayein, filename: stock.xlsx
3. Smart Mode (Default): Go button screen par alive ho to reload skip hota hai (filters safe rehte hain)!
   Wait Go "13s" aur Timer "1 Hr (60m)" chunein. Har ghante Bot:
   - Pehle Stock tab: Go -> 13s Wait -> Live Sync + D:\\SAP_Sync\\stock.xlsx overwrite
   - Phir VA05 tab: Go -> 13s Wait -> Live Sync + Export As -> D:\\SAP_Sync\\va05.xlsx overwrite

D:\\SAP_Sync ME SAVE KARNE KE LIYE BROWSER SETTING:
- Edge/Chrome Settings -> Downloads me Location = "D:\\" (Folder = SAP_Sync)
  YA Location = "D:\\SAP_Sync" (Folder blank) set karein, aur
  "Ask where to save each file before downloading" ko OFF rakhein.
`;

export type SapSyncBotVersionId = '1.4';

export interface SapSyncBotVersionMeta {
  id: SapSyncBotVersionId;
  semver: string;
  label: string;
  tag: string;
  note: string;
  fileName: string;
}

export const SAP_SYNC_BOT_VERSIONS: readonly SapSyncBotVersionMeta[] = [
  {
    id: '1.4',
    semver: '1.4.0',
    label: 'v1.4',
    tag: 'Latest',
    note: 'Dual-Tab VA05 + Stock live sync & D:\\SAP_Sync overwrite (Go safe)',
    fileName: 'GaadiDispatch_Fiori_SAP_Sync_Bot_v1_4.zip',
  },
];

export function buildFioriSapSyncExtensionFiles(_version: SapSyncBotVersionId = '1.4'): {
  fileName: string;
  files: Array<{ path: string; data: string | Uint8Array }>;
} {
  return {
    fileName: 'GaadiDispatch_Fiori_SAP_Sync_Bot_v1_4.zip',
    files: [
      { path: 'manifest.json', data: EXT_SYNC_MANIFEST_JSON },
      { path: 'background.js', data: EXT_SYNC_BACKGROUND_JS },
      { path: 'popup.html', data: EXT_SYNC_POPUP_HTML },
      { path: 'popup.css', data: EXT_SYNC_POPUP_CSS },
      { path: 'popup.js', data: EXT_SYNC_POPUP_JS },
      { path: 'content.js', data: EXT_SYNC_CONTENT_JS },
      { path: 'icon.png', data: base64ToUint8ArraySync(EXT_SYNC_ICON_B64) },
      { path: 'README_SETUP.txt', data: EXT_SYNC_README_TXT },
    ],
  };
}

export async function downloadFioriSapSyncExtensionZip(
  version: SapSyncBotVersionId = '1.4'
): Promise<string> {
  const { fileName, files } = buildFioriSapSyncExtensionFiles(version);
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
