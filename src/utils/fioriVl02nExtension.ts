import { ArchiveRecord, DemandMatrixData } from '../types/demand';
import { createZipArchiveBlob } from './simpleZip';

export type Vl02nActionMode = 'save' | 'pgi';

export interface Vl02nCustomFieldRule {
  id: string;
  label: string;
  labelPattern: string;
  value: string;
  enabled: boolean;
  uppercase?: boolean;
  calSelector?: string;
}

export interface Vl02nBulkEditJob {
  jobId: string;
  obdNo: string;
  demandId?: string;
  salesOrder?: string;
  partyName?: string;
  oldVehicleNo?: string;
  newVehicleNo?: string;
  driverMobile?: string;
  driverName?: string;
  transporter?: string;
  lrNo?: string;
  customFields?: Record<string, string>;
  actionMode?: Vl02nActionMode;
  onlyIfOldVehMatches?: boolean;
}

export interface Vl02nQueuePayload {
  app: 'GaadiDispatch-Fiori-VL02N';
  version: string;
  createdAt: string;
  actionMode: Vl02nActionMode;
  bulkVehicleNo: string;
  filterOldVehicleNo?: string;
  onlyIfOldVehMatches?: boolean;
  customFields: Vl02nCustomFieldRule[];
  jobs: Vl02nBulkEditJob[];
}

export interface Vl02nArchiveSummaryItem {
  obdNo: string;
  demandId: string;
  vehicleNo: string;
  dateIso: string;
  salesOrders: string[];
  parties: string[];
  totalBags: number;
  driverMobile?: string;
  driverName?: string;
  transporter?: string;
  lrNo?: string;
}

export const VL02N_QUEUE_STORAGE_KEY = 'gd_vl02n_latest_queue';
export const VL02N_CUSTOM_FIELDS_STORAGE_KEY = 'gd_vl02n_custom_fields_v1';
export const VL02N_LIVE_STATUS_KEY = 'gd_vl02n_bot_live_status_v1';

export const DEFAULT_VL02N_CUSTOM_FIELDS: Vl02nCustomFieldRule[] = [
  {
    id: 'driverMobile',
    label: 'Driver Mobile',
    labelPattern: 'driver.*mob|mob.*no|driver.*phone|contact.*no|mobile|phone.*no',
    value: '',
    enabled: true,
    uppercase: false,
  },
  {
    id: 'driverName',
    label: 'Driver Name',
    labelPattern: 'driver.*name|name.*of.*driver',
    value: '',
    enabled: false,
    uppercase: true,
  },
  {
    id: 'transporter',
    label: 'Transporter',
    labelPattern: 'transporter|carrier|fwd.*agent|transport.*name',
    value: '',
    enabled: false,
    uppercase: true,
  },
  {
    id: 'lrNo',
    label: 'LR / GR No',
    labelPattern: 'lr.*no|gr.*no|rr.*no|way.*bill|docket',
    value: '',
    enabled: false,
    uppercase: true,
  },
  {
    id: 'sealNo',
    label: 'Seal No',
    labelPattern: 'seal.*no|tamper.*seal',
    value: '',
    enabled: false,
    uppercase: true,
  },
];

export function normalizeVl02nVehicleNo(raw?: string): string {
  return String(raw || '')
    .trim()
    .toUpperCase()
    .replace(/\s+/g, '');
}

export function normalizeVl02nObdNo(raw?: string): string {
  return String(raw || '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '');
}

export function escapeRegexForPattern(raw: string): string {
  return String(raw || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

export function loadSavedVl02nCustomFields(): Vl02nCustomFieldRule[] {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      const raw = window.localStorage.getItem(VL02N_CUSTOM_FIELDS_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed) && parsed.length > 0) {
          return parsed.map((f, idx) => ({
            id: String(f?.id || `field_${idx + 1}`).trim(),
            label: String(f?.label || `Custom Field ${idx + 1}`).trim(),
            labelPattern: String(
              f?.labelPattern || escapeRegexForPattern(String(f?.label || ''))
            ).trim(),
            value: String(f?.value || ''),
            enabled: Boolean(f?.enabled),
            uppercase: f?.uppercase !== false,
            calSelector: f?.calSelector ? String(f.calSelector) : undefined,
          }));
        }
      }
    }
  } catch {
    // ignore storage errors
  }
  return DEFAULT_VL02N_CUSTOM_FIELDS.map((f) => ({ ...f }));
}

export function saveVl02nCustomFields(fields: Vl02nCustomFieldRule[]): Vl02nCustomFieldRule[] {
  const clean = (Array.isArray(fields) ? fields : []).map((f, idx) => ({
    id: String(f.id || `custom_${idx + 1}`).trim(),
    label: String(f.label || `Field ${idx + 1}`).trim(),
    labelPattern:
      String(f.labelPattern || '').trim() ||
      escapeRegexForPattern(String(f.label || '').trim()),
    value: String(f.value || '').trim(),
    enabled: Boolean(f.enabled),
    uppercase: Boolean(f.uppercase),
    calSelector: f.calSelector ? String(f.calSelector).trim() : undefined,
  }));
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(VL02N_CUSTOM_FIELDS_STORAGE_KEY, JSON.stringify(clean));
    }
  } catch {
    // ignore
  }
  return clean;
}

export function collectArchiveObdSummaries(
  archive: ArchiveRecord[],
  currentMatrix?: DemandMatrixData | null
): Vl02nArchiveSummaryItem[] {
  const map = new Map<
    string,
    {
      obdNo: string;
      demandId: string;
      vehicleNo: string;
      dateIso: string;
      salesOrders: Set<string>;
      parties: Set<string>;
      totalBags: number;
    }
  >();

  for (const r of archive || []) {
    const rawObd = String(r.sapObdNo || '').trim();
    if (!rawObd) continue;
    const parts = rawObd
      .split(/[\s,;|/]+/)
      .map((x) => normalizeVl02nObdNo(x))
      .filter((x) => /^[A-Z0-9]{6,14}$/.test(x));
    for (const obdNo of parts) {
      let item = map.get(obdNo);
      if (!item) {
        const dt = String(r.obdDateIso || r.dateTime || '');
        const dateIso = dt.slice(0, 10);
        item = {
          obdNo,
          demandId: String(r.demandId || '').trim(),
          vehicleNo: normalizeVl02nVehicleNo(r.vehicleNo),
          dateIso: /^\d{4}-\d{2}-\d{2}$/.test(dateIso) ? dateIso : '',
          salesOrders: new Set<string>(),
          parties: new Set<string>(),
          totalBags: 0,
        };
        map.set(obdNo, item);
      }
      if (!item.vehicleNo && r.vehicleNo) {
        item.vehicleNo = normalizeVl02nVehicleNo(r.vehicleNo);
      }
      if (r.salesOrder) item.salesOrders.add(String(r.salesOrder).trim());
      if (r.partyName) item.parties.add(String(r.partyName).trim());
      item.totalBags += Math.max(0, Number(r.qty || 0));
    }
  }

  // Sort latest / highest OBD first
  const list: Vl02nArchiveSummaryItem[] = Array.from(map.values()).map((it) => ({
    obdNo: it.obdNo,
    demandId: it.demandId,
    vehicleNo: it.vehicleNo,
    dateIso: it.dateIso,
    salesOrders: Array.from(it.salesOrders),
    parties: Array.from(it.parties),
    totalBags: Math.round(it.totalBags * 100) / 100,
  }));

  list.sort((a, b) => {
    if (a.dateIso !== b.dateIso) return b.dateIso.localeCompare(a.dateIso);
    if (currentMatrix?.demandId) {
      const aCur = a.demandId === currentMatrix.demandId ? 1 : 0;
      const bCur = b.demandId === currentMatrix.demandId ? 1 : 0;
      if (aCur !== bCur) return bCur - aCur;
    }
    return b.obdNo.localeCompare(a.obdNo);
  });

  return list;
}

/**
 * Parses bulk lines like:
 * 8000123456
 * 8000123456, RJ14GA9999
 * 8000123456\tRJ14GA9999\t9876543210\tRamesh
 */
export function parseBulkVl02nRows(rawText: string): Vl02nBulkEditJob[] {
  const lines = String(rawText || '')
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  const jobs: Vl02nBulkEditJob[] = [];
  const seen = new Set<string>();

  lines.forEach((line, idx) => {
    // Allow tab, comma, pipe, or semicolon separated columns; if plain comma-separated OBDs on one line -> split each!
    const hasSep = /[\t|;]/.test(line);
    if (!hasSep && line.includes(',')) {
      const commaTokens = line
        .split(',')
        .map((t) => t.trim())
        .filter(Boolean);
      const allLookLikeObd =
        commaTokens.length > 1 &&
        commaTokens.every((t) => /^(?:PNL\d{6,10}|8\d{7,9}|\d{7,12})$/i.test(t.replace(/\s+/g, '')));
      if (allLookLikeObd) {
        commaTokens.forEach((tok, subIdx) => {
          const obd = normalizeVl02nObdNo(tok);
          if (obd && !seen.has(obd)) {
            seen.add(obd);
            jobs.push({
              jobId: `VL02N_${idx}_${subIdx}_${obd}`,
              obdNo: obd,
            });
          }
        });
        return;
      }
    }

    const cols = line
      .split(/[\t,;|]+/)
      .map((c) => c.trim());
    const obd = normalizeVl02nObdNo(cols[0] || '');
    if (!obd || !/^[A-Z0-9]{6,14}$/.test(obd) || seen.has(obd)) return;
    seen.add(obd);

    const col1 = cols[1] ? cols[1].trim() : '';
    const col2 = cols[2] ? cols[2].trim() : '';
    const col3 = cols[3] ? cols[3].trim() : '';

    // Smart auto-detection: if col1 looks like a 10-digit mobile number and there is no col2, treat col1 as driverMobile!
    let newVehicleNo = '';
    let driverMobile = '';
    let driverName = '';
    if (col1) {
      if (/^(?:\+?91)?[6-9]\d{9}$/.test(col1.replace(/[\s-]/g, '')) && !col2) {
        driverMobile = col1.replace(/\s+/g, '');
      } else {
        newVehicleNo = normalizeVl02nVehicleNo(col1);
      }
    }
    if (col2) {
      if (/^(?:\+?91)?[6-9]\d{9}$/.test(col2.replace(/[\s-]/g, ''))) {
        driverMobile = col2.replace(/\s+/g, '');
      } else if (!driverMobile) {
        driverMobile = col2;
      }
    }
    if (col3) {
      driverName = col3;
    }

    jobs.push({
      jobId: `VL02N_${idx}_${obd}`,
      obdNo: obd,
      newVehicleNo: newVehicleNo || undefined,
      driverMobile: driverMobile || undefined,
      driverName: driverName || undefined,
    });
  });

  return jobs;
}

export function publishVl02nQueueToExtension(
  payload: Vl02nQueuePayload,
  replaceAll = true
): void {
  const ts = Date.now();
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(
        VL02N_QUEUE_STORAGE_KEY,
        JSON.stringify({ ts, queue: payload })
      );
    }
  } catch {
    // ignore quota errors
  }
  try {
    if (typeof window !== 'undefined') {
      window.postMessage(
        {
          source: 'GD_VL02N_APP_QUEUE',
          action: 'LOAD_QUEUE',
          queue: payload,
          replaceAll,
          ts,
        },
        '*'
      );
    }
  } catch {
    // ignore
  }
}

export function clearVl02nQueueInExtension(): void {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.removeItem(VL02N_QUEUE_STORAGE_KEY);
    }
  } catch {
    // ignore
  }
  try {
    if (typeof window !== 'undefined') {
      window.postMessage({ source: 'GD_VL02N_APP_QUEUE', action: 'CLEAR_QUEUE' }, '*');
    }
  } catch {
    // ignore
  }
}

const EXT_VL02N_ICON_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAAQklEQVR4nO3XwQ0AEBREQR046kFxjtqnBhK+yGzy7nPdlEsdkaV3AL3dDQAAYAWwOwAAAAAAgH8ARwIAAHjvnAY1AVMmv1Fzj3tHAAAAAElFTkSuQmCC';

function base64ToUint8ArrayVl02n(b64: string): Uint8Array {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

const EXT_VL02N_MANIFEST_JSON = JSON.stringify(
  {
    manifest_version: 3,
    name: 'GaadiDispatch SAP Fiori VL02N Bulk Edit & Vehicle Swap Bot',
    version: '1.0.0',
    description:
      'Edge & Chrome SAP S/4HANA Cloud VL02N Bulk Edit Bot v1.0: Automatic OBD Vehicle No Swap + Driver Mobile & Extensible Custom Tab Field Automation + Verify Mode & Error Skip.',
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
      default_title: 'GaadiDispatch VL02N Bulk Edit Bot (Alt+Shift+V)',
      default_popup: 'popup.html',
    },
    commands: {
      'toggle-vl02n-hud': {
        suggested_key: {
          default: 'Alt+Shift+V',
          mac: 'Alt+Shift+V',
        },
        description: 'Open or close VL02N Bulk Edit Bot panel',
      },
      'stop-vl02n-bot': {
        suggested_key: {
          default: 'Alt+Shift+U',
          mac: 'Alt+Shift+U',
        },
        description: 'Immediately stop VL02N Bulk Edit Auto-Run',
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

const EXT_VL02N_BACKGROUND_JS = `// GaadiDispatch SAP Fiori VL02N Bulk Edit & Vehicle Swap Bot v1.0 — Service Worker
const KEY_QUEUE = 'gd_vl02n_queue_v1';
const KEY_CURSOR = 'gd_vl02n_cursor_v1';
const KEY_AUTORUN = 'gd_vl02n_autorun_v1';
const KEY_DONE_LOG = 'gd_vl02n_done_log_v1';
const KEY_SKIPPED_LOG = 'gd_vl02n_skipped_log_v1';
const KEY_CAL = 'gd_vl02n_calibration_v1';
const KEY_HUD_TABS = 'gd_vl02n_hud_tabs_v1';
const KEY_HUD_SIZE = 'gd_vl02n_hud_size_v1';
const KEY_PAUSE_BEFORE_SAVE = 'gd_vl02n_pause_before_save_v1';
const KEY_SKIP_ERR = 'gd_vl02n_skip_on_error_v1';
const KEY_SPEED_PROFILE = 'gd_vl02n_speed_profile_v1';
const KEY_CLEARED_TS = 'gd_vl02n_cleared_ts_v1';

function broadcastToAllTabs(msg) {
  chrome.tabs.query({}, (tabs) => {
    if (!Array.isArray(tabs)) return;
    for (let i = 0; i < tabs.length; i++) {
      const t = tabs[i];
      if (!t || !t.id) continue;
      try {
        chrome.tabs.sendMessage(t.id, msg).catch(() => {});
      } catch (e) {}
    }
  });
}

function broadcastToActiveTab(msg) {
  chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
    const t = tabs && tabs[0];
    if (t && t.id) {
      chrome.tabs.sendMessage(t.id, msg).catch(() => {});
    }
  });
}

function buildLiveStatusBg(res) {
  const q = res[KEY_QUEUE] && Array.isArray(res[KEY_QUEUE].jobs) ? res[KEY_QUEUE] : null;
  const jobs = q ? q.jobs : [];
  const cursor = Math.max(0, Math.min(Math.max(0, jobs.length - 1), Number(res[KEY_CURSOR] || 0)));
  const activeJob = jobs[cursor] || null;
  const ar = res[KEY_AUTORUN] || { running: false, phase: 'IDLE', ts: 0 };
  const doneLog = Array.isArray(res[KEY_DONE_LOG]) ? res[KEY_DONE_LOG] : [];
  const skippedLog = Array.isArray(res[KEY_SKIPPED_LOG]) ? res[KEY_SKIPPED_LOG] : [];
  return {
    app: 'VL02N',
    version: '1.0.0',
    running: Boolean(ar.running),
    phase: String(ar.phase || 'IDLE'),
    cursor: activeJob ? cursor + 1 : 0,
    totalJobs: jobs.length,
    activeObd: activeJob ? String(activeJob.obdNo || '') : '',
    targetVehicle: activeJob ? String(activeJob.newVehicleNo || (q && q.bulkVehicleNo) || '') : '',
    doneCount: doneLog.length,
    skippedCount: skippedLog.length,
    pauseBeforeSave: Boolean(res[KEY_PAUSE_BEFORE_SAVE]),
    skipOnError: res[KEY_SKIP_ERR] !== false,
    speedProfile: res[KEY_SPEED_PROFILE] === 'fast' || res[KEY_SPEED_PROFILE] === 'slow' ? res[KEY_SPEED_PROFILE] : 'sync',
    actionMode: (q && q.actionMode) === 'pgi' ? 'pgi' : 'save',
    statusMsg: String(ar.statusMsg || ''),
    updatedAt: Date.now(),
  };
}

function broadcastLiveStatusBg() {
  chrome.storage.local.get(
    [KEY_QUEUE, KEY_CURSOR, KEY_AUTORUN, KEY_DONE_LOG, KEY_SKIPPED_LOG, KEY_PAUSE_BEFORE_SAVE, KEY_SKIP_ERR, KEY_SPEED_PROFILE],
    (res) => {
      broadcastToAllTabs({ type: 'PUSH_VL02N_LIVE_STATUS', status: buildLiveStatusBg(res) });
    }
  );
}

function setVl02nTabHud(tabId, open, closeAll, cb) {
  chrome.storage.local.get([KEY_HUD_TABS], (res) => {
    let hudTabs = res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object' ? Object.assign({}, res[KEY_HUD_TABS]) : {};
    if (closeAll) {
      hudTabs = {};
      chrome.storage.local.set({ [KEY_HUD_TABS]: hudTabs }, () => {
        broadcastToAllTabs({ type: 'HUD_VISIBILITY', open: false, closeAll: true });
        if (cb) cb(false);
      });
      return;
    }
    if (tabId) {
      if (open) hudTabs[tabId] = true;
      else delete hudTabs[tabId];
      chrome.storage.local.set({ [KEY_HUD_TABS]: hudTabs }, () => {
        chrome.tabs.sendMessage(tabId, { type: 'HUD_VISIBILITY', open: Boolean(open), tabId }).catch(() => {});
        if (cb) cb(Boolean(open));
      });
    } else if (cb) {
      cb(false);
    }
  });
}

if (chrome.tabs && chrome.tabs.onRemoved) {
  chrome.tabs.onRemoved.addListener((tabId) => {
    chrome.storage.local.get([KEY_HUD_TABS], (res) => {
      const hudTabs = res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object' ? Object.assign({}, res[KEY_HUD_TABS]) : {};
      if (hudTabs[tabId]) {
        delete hudTabs[tabId];
        chrome.storage.local.set({ [KEY_HUD_TABS]: hudTabs });
      }
    });
  });
}

chrome.commands.onCommand.addListener((command) => {
  if (command === 'toggle-vl02n-hud') {
    chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
      const tid = tabs && tabs[0] && tabs[0].id ? tabs[0].id : null;
      if (!tid) return;
      chrome.storage.local.get([KEY_HUD_TABS], (res) => {
        const hudTabs = res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object' ? res[KEY_HUD_TABS] : {};
        setVl02nTabHud(tid, !Boolean(hudTabs[tid]), false);
      });
    });
  } else if (command === 'stop-vl02n-bot') {
    chrome.storage.local.set({ [KEY_AUTORUN]: { running: false, phase: 'IDLE', ts: Date.now() } }, () => {
      broadcastToActiveTab({ type: 'FORCE_STOP', reason: 'Stopped by Alt+Shift+U.' });
      broadcastLiveStatusBg();
    });
  }
});

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (!msg || !msg.type) return false;

  if (msg.type === 'GET_STATE') {
    const tid = sender && sender.tab && sender.tab.id ? sender.tab.id : msg.tabId || null;
    chrome.storage.local.get(
      [KEY_QUEUE, KEY_CURSOR, KEY_AUTORUN, KEY_DONE_LOG, KEY_SKIPPED_LOG, KEY_CAL, KEY_HUD_TABS, KEY_HUD_SIZE, KEY_PAUSE_BEFORE_SAVE, KEY_SKIP_ERR, KEY_SPEED_PROFILE],
      (res) => {
        const hudTabs = res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object' ? res[KEY_HUD_TABS] : {};
        const hudOpen = tid ? Boolean(hudTabs[tid]) : Object.keys(hudTabs).length > 0;
        sendResponse({
          queue: res[KEY_QUEUE] || null,
          cursor: Number(res[KEY_CURSOR] || 0),
          autoRun: res[KEY_AUTORUN] || { running: false, phase: 'IDLE', ts: 0 },
          doneLog: Array.isArray(res[KEY_DONE_LOG]) ? res[KEY_DONE_LOG] : [],
          skippedLog: Array.isArray(res[KEY_SKIPPED_LOG]) ? res[KEY_SKIPPED_LOG] : [],
          calibration: res[KEY_CAL] && typeof res[KEY_CAL] === 'object' ? res[KEY_CAL] : {},
          hudOpen,
          hudSize: res[KEY_HUD_SIZE] || { width: 368, preset: 'M' },
          pauseBeforeSave: Boolean(res[KEY_PAUSE_BEFORE_SAVE]),
          skipOnError: res[KEY_SKIP_ERR] !== false,
          speedProfile: res[KEY_SPEED_PROFILE] === 'fast' || res[KEY_SPEED_PROFILE] === 'slow' ? res[KEY_SPEED_PROFILE] : 'sync',
        });
      }
    );
    return true;
  }

  if (msg.type === 'TOGGLE_HUD') {
    const tid = msg.tabId || (sender && sender.tab && sender.tab.id) || null;
    if (!tid) {
      chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
        const activeId = tabs && tabs[0] && tabs[0].id ? tabs[0].id : null;
        setVl02nTabHud(activeId, msg.open !== false, Boolean(msg.closeAll), (hudOpen) => sendResponse({ ok: true, hudOpen }));
      });
      return true;
    }
    setVl02nTabHud(tid, Boolean(msg.open), Boolean(msg.closeAll), (hudOpen) => sendResponse({ ok: true, hudOpen }));
    return true;
  }

  if (msg.type === 'SET_QUEUE') {
    const payload = msg.payload || null;
    if (!payload || !Array.isArray(payload.jobs)) {
      sendResponse({ ok: false });
      return false;
    }
    chrome.storage.local.get([KEY_HUD_TABS], (prev) => {
      const nextHudTabs = prev[KEY_HUD_TABS] && typeof prev[KEY_HUD_TABS] === 'object' ? Object.assign({}, prev[KEY_HUD_TABS]) : {};
      chrome.tabs.query({}, (tabs) => {
        if (msg.autoOpenSap && Array.isArray(tabs)) {
          for (let i = 0; i < tabs.length; i++) {
            const t = tabs[i];
            const u = String((t && t.url) || '');
            if (t && t.id && /OutboundDelivery[-_]?change|\\bVL02N\\b|Change%20Outbound%20Delivery|sap-vl02n/i.test(u)) {
              nextHudTabs[t.id] = true;
            }
          }
        }
        chrome.storage.local.set(
          {
            [KEY_QUEUE]: payload,
            [KEY_CURSOR]: 0,
            [KEY_AUTORUN]: { running: false, phase: 'IDLE', ts: Date.now() },
            [KEY_HUD_TABS]: nextHudTabs,
            [KEY_CLEARED_TS]: 0,
          },
          () => {
            broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'queue' });
            broadcastLiveStatusBg();
            sendResponse({ ok: true, total: payload.jobs.length });
          }
        );
      });
    });
    return true;
  }

  if (msg.type === 'UPDATE_QUEUE_SETTINGS') {
    chrome.storage.local.get([KEY_QUEUE], (res) => {
      const q = res[KEY_QUEUE] && typeof res[KEY_QUEUE] === 'object' ? Object.assign({}, res[KEY_QUEUE]) : {
        app: 'GaadiDispatch-Fiori-VL02N',
        version: '1.0.0',
        createdAt: new Date().toISOString(),
        actionMode: 'save',
        bulkVehicleNo: '',
        customFields: [],
        jobs: [],
      };
      if (msg.patch && typeof msg.patch === 'object') {
        Object.assign(q, msg.patch);
      }
      chrome.storage.local.set({ [KEY_QUEUE]: q }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'queue_patch' });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, queue: q });
      });
    });
    return true;
  }

  if (msg.type === 'PULL_QUEUE_FROM_APP') {
    const force = Boolean(msg.force);
    chrome.storage.local.get([KEY_CLEARED_TS], (st) => {
      const clearedTs = Number(st[KEY_CLEARED_TS] || 0);
      chrome.tabs.query({}, (tabs) => {
        if (!Array.isArray(tabs) || tabs.length === 0) {
          sendResponse({ ok: false });
          return;
        }
        let settled = false;
        let pending = tabs.length;
        let best = null;
        const finish = () => {
          if (settled) return;
          settled = true;
          if (best && best.queue && Array.isArray(best.queue.jobs) && best.queue.jobs.length > 0 && (force || Number(best.ts || 0) > clearedTs)) {
            chrome.storage.local.set(
              {
                [KEY_QUEUE]: best.queue,
                [KEY_CURSOR]: 0,
                [KEY_AUTORUN]: { running: false, phase: 'IDLE', ts: Date.now() },
                [KEY_CLEARED_TS]: 0,
              },
              () => {
                broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'queue_pull' });
                broadcastLiveStatusBg();
                sendResponse({ ok: true, queue: best.queue });
              }
            );
          } else {
            sendResponse({ ok: false });
          }
        };
        const timer = setTimeout(finish, 900);
        for (let i = 0; i < tabs.length; i++) {
          const t = tabs[i];
          if (!t || !t.id) {
            pending -= 1;
            if (pending <= 0) { clearTimeout(timer); finish(); }
            continue;
          }
          chrome.tabs.sendMessage(t.id, { type: 'READ_APP_LOCAL_VL02N_QUEUE' }, (resp) => {
            void chrome.runtime.lastError;
            if (resp && resp.ok && resp.queue && Array.isArray(resp.queue.jobs) && resp.queue.jobs.length > 0) {
              if (!best || Number(resp.ts || 0) >= Number(best.ts || 0)) {
                best = { ts: Number(resp.ts || 0), queue: resp.queue };
              }
            }
            pending -= 1;
            if (pending <= 0) { clearTimeout(timer); finish(); }
          });
        }
      });
    });
    return true;
  }

  if (msg.type === 'CLEAR_ALL') {
    chrome.storage.local.set(
      {
        [KEY_QUEUE]: null,
        [KEY_CURSOR]: 0,
        [KEY_AUTORUN]: { running: false, phase: 'IDLE', ts: Date.now() },
        [KEY_CLEARED_TS]: Date.now(),
      },
      () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'clear' });
        broadcastLiveStatusBg();
        sendResponse({ ok: true });
      }
    );
    return true;
  }

  if (msg.type === 'SET_CURSOR') {
    chrome.storage.local.set({ [KEY_CURSOR]: Math.max(0, Number(msg.cursor || 0)) }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'cursor' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'SET_AUTORUN') {
    chrome.storage.local.set({ [KEY_AUTORUN]: msg.autoRun || { running: false, phase: 'IDLE', ts: Date.now() } }, () => {
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'SET_PAUSE_BEFORE_SAVE') {
    const enabled = Boolean(msg.enabled);
    chrome.storage.local.set({ [KEY_PAUSE_BEFORE_SAVE]: enabled }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'pause_save_cfg' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'SET_SKIP_ON_ERROR') {
    const enabled = msg.enabled !== false;
    chrome.storage.local.set({ [KEY_SKIP_ERR]: enabled }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'skip_err_cfg' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'SET_SPEED_PROFILE') {
    const profile = msg.profile === 'fast' || msg.profile === 'slow' ? msg.profile : 'sync';
    chrome.storage.local.set({ [KEY_SPEED_PROFILE]: profile }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'speed_cfg' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'SET_HUD_SIZE') {
    chrome.storage.local.set({ [KEY_HUD_SIZE]: msg.size || { width: 368, preset: 'M' } }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'hud_size' });
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'ADD_DONE_LOG') {
    chrome.storage.local.get([KEY_DONE_LOG], (res) => {
      const list = Array.isArray(res[KEY_DONE_LOG]) ? res[KEY_DONE_LOG].slice() : [];
      const entry = msg.entry || {};
      const idx = list.findIndex((x) => x && x.obdNo === entry.obdNo);
      if (idx >= 0) list[idx] = entry;
      else list.unshift(entry);
      const trimmed = list.slice(0, 200);
      chrome.storage.local.set({ [KEY_DONE_LOG]: trimmed }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'done_log' });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, count: trimmed.length });
      });
    });
    return true;
  }

  if (msg.type === 'ADD_SKIPPED_LOG') {
    chrome.storage.local.get([KEY_SKIPPED_LOG], (res) => {
      const list = Array.isArray(res[KEY_SKIPPED_LOG]) ? res[KEY_SKIPPED_LOG].slice() : [];
      const entry = msg.entry || {};
      const idx = list.findIndex((x) => x && x.obdNo === entry.obdNo);
      if (idx >= 0) list[idx] = entry;
      else list.unshift(entry);
      const trimmed = list.slice(0, 120);
      chrome.storage.local.set({ [KEY_SKIPPED_LOG]: trimmed }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'skipped_log' });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, count: trimmed.length });
      });
    });
    return true;
  }

  if (msg.type === 'CLEAR_LOGS') {
    chrome.storage.local.set({ [KEY_DONE_LOG]: [], [KEY_SKIPPED_LOG]: [] }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'clear_logs' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'SAVE_CALIBRATION') {
    chrome.storage.local.get([KEY_CAL], (res) => {
      const allCal = res[KEY_CAL] && typeof res[KEY_CAL] === 'object' ? Object.assign({}, res[KEY_CAL]) : {};
      const host = msg.host || 'default';
      allCal[host] = Object.assign({}, allCal[host] || {}, msg.fields || {});
      chrome.storage.local.set({ [KEY_CAL]: allCal }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'cal' });
        sendResponse({ ok: true, calibration: allCal });
      });
    });
    return true;
  }

  if (msg.type === 'RESET_CALIBRATION') {
    chrome.storage.local.get([KEY_CAL], (res) => {
      const allCal = res[KEY_CAL] && typeof res[KEY_CAL] === 'object' ? Object.assign({}, res[KEY_CAL]) : {};
      if (msg.host) delete allCal[msg.host];
      chrome.storage.local.set({ [KEY_CAL]: allCal }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'cal' });
        sendResponse({ ok: true });
      });
    });
    return true;
  }

  if (msg.type === 'NOTIFY_ALERT') {
    try {
      if (chrome.notifications && chrome.notifications.create) {
        chrome.notifications.create('gd_vl02n_' + Date.now(), {
          type: 'basic',
          iconUrl: chrome.runtime.getURL('icon.png'),
          title: String(msg.title || 'GaadiDispatch VL02N Bot'),
          message: String(msg.message || '').slice(0, 220),
          priority: msg.kind === 'warn' ? 2 : 1,
        }, () => { void chrome.runtime.lastError; });
      }
    } catch (e) {}
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'RELAY_TO_FRAMES' && sender && sender.tab && sender.tab.id) {
    chrome.tabs.sendMessage(
      sender.tab.id,
      { type: 'FRAME_EXEC', payload: msg.payload || {} },
      () => { void chrome.runtime.lastError; }
    );
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'REPORT_TO_TOP' && sender && sender.tab && sender.tab.id) {
    chrome.tabs.sendMessage(
      sender.tab.id,
      { type: 'TOP_REPORT', payload: msg.payload || {} },
      { frameId: 0 },
      () => { void chrome.runtime.lastError; }
    );
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'GET_LIVE_STATUS') {
    chrome.storage.local.get(
      [KEY_QUEUE, KEY_CURSOR, KEY_AUTORUN, KEY_DONE_LOG, KEY_SKIPPED_LOG, KEY_PAUSE_BEFORE_SAVE, KEY_SKIP_ERR, KEY_SPEED_PROFILE],
      (res) => {
        sendResponse({ ok: true, status: buildLiveStatusBg(res) });
      }
    );
    return true;
  }

  return false;
});
`;

const EXT_VL02N_POPUP_HTML = `<!doctype html>
<html>
  <head>
    <meta charset="utf-8" />
    <title>VL02N Bulk Edit Bot</title>
    <link rel="stylesheet" href="popup.css" />
  </head>
  <body>
    <div class="wrap">
      <div class="hdr">
        <div class="title">VL02N Bulk Edit Bot v1.0</div>
        <div class="sub">Vehicle Swap + Driver Mobile + Custom Tab</div>
      </div>
      <div id="statBox" class="stat">Loading status...</div>
      <div class="btns">
        <button id="toggleHudBtn" type="button" class="primary">Open / Close HUD (Alt+Shift+V)</button>
        <button id="pullQueueBtn" type="button">Pull Queue from App</button>
        <button id="stopBtn" type="button" class="danger">Emergency Stop (Alt+Shift+U)</button>
      </div>
      <div class="note">
        SAP Fiori me <strong>Change Outbound Delivery (VL02N)</strong> tab khol kar <strong>Alt+Shift+V</strong> dabayein.
      </div>
    </div>
    <script src="popup.js"></script>
  </body>
</html>
`;

const EXT_VL02N_POPUP_CSS = `body { margin: 0; font-family: system-ui, -apple-system, Segoe UI, sans-serif; width: 290px; background: #f8fafc; color: #0f172a; }
.wrap { padding: 12px; display: flex; flex-direction: column; gap: 10px; }
.hdr { background: #1e1b4b; color: #fff; padding: 9px 11px; border-radius: 7px; }
.title { font-weight: 800; font-size: 13px; }
.sub { font-size: 11px; color: #c7d2fe; margin-top: 2px; }
.stat { background: #fff; border: 1px solid #cbd5e1; border-radius: 6px; padding: 8px 10px; font-size: 11.5px; line-height: 1.4; }
.btns { display: flex; flex-direction: column; gap: 6px; }
button { cursor: pointer; border-radius: 6px; padding: 8px 10px; font-size: 12px; font-weight: 700; border: 1px solid #cbd5e1; background: #fff; color: #0f172a; }
button.primary { background: #4338ca; border-color: #3730a3; color: #fff; }
button.danger { background: #fee2e2; border-color: #fca5a5; color: #991b1b; }
.note { font-size: 10.5px; color: #475569; line-height: 1.35; }
`;

const EXT_VL02N_POPUP_JS = `document.addEventListener('DOMContentLoaded', () => {
  const statBox = document.getElementById('statBox');
  const toggleBtn = document.getElementById('toggleHudBtn');
  const pullBtn = document.getElementById('pullQueueBtn');
  const stopBtn = document.getElementById('stopBtn');

  function refreshStat() {
    chrome.runtime.sendMessage({ type: 'GET_LIVE_STATUS' }, (res) => {
      if (chrome.runtime.lastError || !res || !res.status) {
        statBox.textContent = 'Ready — open SAP VL02N & press Alt+Shift+V';
        return;
      }
      const s = res.status;
      statBox.textContent =
        'Queue: ' + (s.cursor || 0) + '/' + (s.totalJobs || 0) +
        (s.activeObd ? (' | OBD ' + s.activeObd) : '') +
        ' | Done: ' + (s.doneCount || 0) +
        (s.skippedCount ? (' | Skip: ' + s.skippedCount) : '') +
        (s.running ? (' | RUN: ' + s.phase) : ' | IDLE');
    });
  }

  toggleBtn.addEventListener('click', () => {
    chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
      const tid = tabs && tabs[0] && tabs[0].id ? tabs[0].id : null;
      if (!tid) return;
      chrome.runtime.sendMessage({ type: 'GET_STATE', tabId: tid }, (st) => {
        const next = !(st && st.hudOpen);
        chrome.runtime.sendMessage({ type: 'TOGGLE_HUD', tabId: tid, open: next }, () => {
          window.close();
        });
      });
    });
  });

  pullBtn.addEventListener('click', () => {
    chrome.runtime.sendMessage({ type: 'PULL_QUEUE_FROM_APP', force: true }, (r) => {
      refreshStat();
      if (!r || !r.ok) {
        statBox.textContent = 'No VL02N queue cached in open GaadiDispatch tab yet.';
      }
    });
  });

  stopBtn.addEventListener('click', () => {
    chrome.runtime.sendMessage({
      type: 'SET_AUTORUN',
      autoRun: { running: false, phase: 'IDLE', ts: Date.now() },
    }, refreshStat);
  });

  refreshStat();
});
`;

const EXT_VL02N_CONTENT_JS = `/* GaadiDispatch SAP Fiori VL02N Bulk Edit & Vehicle Swap Bot v1.0 — Content Script */
(() => {
  if (window.__gdVl02nBotLoaded) return;
  window.__gdVl02nBotLoaded = true;

  const IS_TOP = window === window.top;
  const HOST_KEY = window.location.hostname || 'default';
  const URL_HREF = String(window.location.href || '');
  const IS_SAP_PAGE = /s4hana|sap\\.com|sap\\.corp|webgui|OutboundDelivery/i.test(URL_HREF);

  let currentState = {
    queue: null,
    cursor: 0,
    autoRun: { running: false, phase: 'IDLE', ts: 0 },
    doneLog: [],
    skippedLog: [],
    calibration: {},
    hudOpen: false,
    hudSize: { width: 368, preset: 'M' },
    pauseBeforeSave: false,
    skipOnError: true,
    speedProfile: 'sync',
  };

  let latestScreen = {
    screen: 'UNKNOWN',
    ts: 0,
    busyTs: 0,
    mainTs: 0,
    mainBusyTs: 0,
    openObd: '',
    openVeh: '',
    errBanner: '',
    errBannerTs: 0,
    savedObd: '',
    savedBannerTs: 0,
    noChangeSeenTs: 0,
    lastOpenTry: 0,
    lastHdrTry: 0,
    lastSaveTry: 0,
    openRetries: 0,
  };

  let autoLoopTimer = null;
  let autoNudgeTimer = null;
  let autoBusy = false;
  let manualStopGuardUntil = 0;
  let pickMode = null; // null | { key, label }
  let customDrawerOpen = false;
  let lastStatusMsg = 'Ready — open VL02N (Change Outbound Delivery)';
  let hudEl = null;
  let ui = null;

  function delay(ms) {
    return new Promise((r) => setTimeout(r, ms));
  }

  function send(msg) {
    return new Promise((resolve) => {
      try {
        chrome.runtime.sendMessage(msg, (resp) => {
          void chrome.runtime.lastError;
          resolve(resp || {});
        });
      } catch (e) {
        resolve({});
      }
    });
  }

  function getCal() {
    const all = currentState.calibration || {};
    return all[HOST_KEY] || all.default || {};
  }

  function getCalEl(calKey) {
    const cal = getCal();
    if (!cal[calKey]) return null;
    try {
      const hit = document.querySelector(cal[calKey]);
      if (hit && isVisible(hit)) return hit;
    } catch (e) {}
    return null;
  }

  function isVisible(el) {
    if (!el || !el.getBoundingClientRect) return false;
    const st = window.getComputedStyle ? window.getComputedStyle(el) : null;
    if (st && (st.display === 'none' || st.visibility === 'hidden' || st.opacity === '0')) return false;
    const r = el.getBoundingClientRect();
    return r.width > 1 && r.height > 1;
  }

  function isEditableInput(el) {
    if (!el || (hudEl && hudEl.contains(el))) return false;
    const tag = el.tagName;
    if (tag !== 'INPUT' && tag !== 'TEXTAREA') return false;
    if (el.disabled || el.readOnly) return false;
    const tp = String(el.type || '').toLowerCase();
    if (tp === 'hidden' || tp === 'checkbox' || tp === 'radio' || tp === 'button' || tp === 'submit') return false;
    if (el.getAttribute && el.getAttribute('aria-readonly') === 'true') return false;
    return isVisible(el);
  }

  function isButtonDisabled(el) {
    if (!el) return true;
    if (el.disabled) return true;
    if (el.getAttribute && el.getAttribute('aria-disabled') === 'true') return true;
    const cls = String(el.className || '');
    return /lsButton--disabled|urBtnDsbl|sapMBtnDisabled/i.test(cls);
  }

  function cleanText(raw) {
    return String(raw || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
  }

  function normVeh(raw) {
    return String(raw || '').trim().toUpperCase().replace(/\\s+/g, '');
  }

  function normObd(raw) {
    return String(raw || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
  }

  function getElLabel(el) {
    if (!el) return '';
    const parts = [
      el.getAttribute ? (el.getAttribute('title') || '') : '',
      el.getAttribute ? (el.getAttribute('aria-label') || '') : '',
      el.getAttribute ? (el.getAttribute('alt') || '') : '',
      el.getAttribute ? (el.getAttribute('value') || '') : '',
      el.textContent || '',
    ];
    if (el.querySelectorAll) {
      const nested = el.querySelectorAll('img, span, bdi, [title], [aria-label], [alt]');
      for (let i = 0; i < nested.length && i < 6; i++) {
        const c = nested[i];
        if (c.getAttribute) {
          if (c.getAttribute('title')) parts.push(c.getAttribute('title'));
          if (c.getAttribute('aria-label')) parts.push(c.getAttribute('aria-label'));
          if (c.getAttribute('alt')) parts.push(c.getAttribute('alt'));
        }
      }
    }
    return cleanText(parts.join(' '));
  }

  function closestClickable(el) {
    if (!el || !el.closest) return el;
    const pref = el.closest('[ct="B"], [role="button"], [role="tab"], button, [class*="lsButton"], [class*="urBtn"]');
    if (pref) return pref;
    const anc = el.closest('a, [role="link"]');
    return anc || el;
  }

  function sapClick(el) {
    if (!el) return;
    const target = closestClickable(el);
    if (!target) return;
    try { target.focus(); } catch (e) {}
    const rect = target.getBoundingClientRect();
    const cx = rect.left + rect.width / 2;
    const cy = rect.top + rect.height / 2;
    const opts = { bubbles: true, cancelable: true, view: window, clientX: cx, clientY: cy, button: 0, buttons: 1 };
    try {
      target.dispatchEvent(new PointerEvent('pointerdown', opts));
      target.dispatchEvent(new MouseEvent('mousedown', opts));
      target.dispatchEvent(new PointerEvent('pointerup', Object.assign({}, opts, { buttons: 0 })));
      target.dispatchEvent(new MouseEvent('mouseup', Object.assign({}, opts, { buttons: 0 })));
    } catch (e) {}
    try { target.click(); } catch (e) {}
  }

  function flashEl(el, color) {
    if (!el) return;
    const prevOut = el.style.outline;
    const prevBg = el.style.backgroundColor;
    el.style.outline = '2px solid ' + (color || '#4338ca');
    el.style.backgroundColor = color === '#059669' ? '#d1fae5' : color === '#d97706' ? '#fef3c7' : '#e0e7ff';
    setTimeout(() => {
      try {
        el.style.outline = prevOut;
        el.style.backgroundColor = prevBg;
      } catch (e) {}
    }, 900);
  }

  function buildUniqueSelector(el) {
    if (!el || !el.tagName) return '';
    if (el.id) return '#' + CSS.escape(el.id);
    const nameAttr = el.getAttribute('name');
    if (nameAttr) return el.tagName.toLowerCase() + '[name="' + nameAttr.replace(/"/g, '') + '"]';
    if (el.getAttribute('title')) {
      return el.tagName.toLowerCase() + '[title="' + el.getAttribute('title').replace(/"/g, '') + '"]';
    }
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

  function setSapInputValue(el, value, commitMode) {
    el.focus();
    try { el.select(); } catch (e) {}
    const proto = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
    const setter = Object.getOwnPropertyDescriptor(proto, 'value');
    const setRaw = (v) => {
      if (setter && setter.set) setter.set.call(el, String(v));
      else el.value = String(v);
    };
    setRaw('');
    el.dispatchEvent(new Event('input', { bubbles: true }));
    setRaw(value);
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
    if (commitMode === 'enter') {
      const opts = { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true, cancelable: true };
      el.dispatchEvent(new KeyboardEvent('keydown', opts));
      el.dispatchEvent(new KeyboardEvent('keypress', opts));
      el.dispatchEvent(new KeyboardEvent('keyup', opts));
    } else if (commitMode === 'tab') {
      const topts = { key: 'Tab', code: 'Tab', keyCode: 9, which: 9, bubbles: true, cancelable: true };
      el.dispatchEvent(new KeyboardEvent('keydown', topts));
      el.dispatchEvent(new KeyboardEvent('keyup', topts));
      el.dispatchEvent(new Event('blur', { bubbles: true }));
    } else {
      el.dispatchEvent(new Event('blur', { bubbles: true }));
    }
  }

  function isSapBusy() {
    const busySel = '.sapUiLocalBusyIndicator, .urBusyIndicator, .lsBusyIndicator, [aria-busy="true"], .sapMDialogBusy';
    const hits = document.querySelectorAll(busySel);
    for (let i = 0; i < hits.length; i++) {
      const h = hits[i];
      if (hudEl && hudEl.contains(h)) continue;
      if (isVisible(h)) return true;
    }
    try {
      if (document.body && /wait|loading/i.test(window.getComputedStyle(document.body).cursor || '')) return true;
    } catch (e) {}
    return false;
  }

  const SAP_BTN_SEL = 'button, a, div[role="button"], span[role="button"], td[role="button"], [ct="B"], [class*="lsButton"], [class*="urBtn"], input[type="button"], input[type="submit"], span.lsButton--content';

  function findInputRightOfLabel(labelPatterns, rejectPatterns) {
    const labelNodes = document.querySelectorAll('label, span, td, th, div, bdi');
    for (let p = 0; p < labelPatterns.length; p++) {
      const pat = labelPatterns[p];
      for (let i = 0; i < labelNodes.length; i++) {
        const lbl = labelNodes[i];
        if (hudEl && hudEl.contains(lbl)) continue;
        if (lbl.children.length > 3 || !isVisible(lbl)) continue;
        const txt = cleanText(lbl.textContent);
        if (!txt || txt.length > 42) continue;
        if (rejectPatterns && rejectPatterns.some((rp) => rp.test(txt))) continue;
        if (!pat.test(txt)) continue;

        const forId = lbl.getAttribute('for');
        if (forId) {
          const byFor = document.getElementById(forId);
          if (byFor && isEditableInput(byFor)) return byFor;
        }

        const cell = lbl.closest('td, th') || lbl;
        let sib = cell.nextElementSibling;
        for (let hops = 0; hops < 4 && sib; hops++) {
          const inp = sib.tagName === 'INPUT' || sib.tagName === 'TEXTAREA'
            ? sib
            : (sib.querySelector ? sib.querySelector('input, textarea') : null);
          if (inp && isEditableInput(inp)) return inp;
          sib = sib.nextElementSibling;
        }

        const lRect = lbl.getBoundingClientRect();
        const lMidY = lRect.top + lRect.height / 2;
        const allInputs = document.querySelectorAll('input, textarea');
        let best = null;
        let bestDist = Infinity;
        for (let k = 0; k < allInputs.length; k++) {
          const inp = allInputs[k];
          if (!isEditableInput(inp)) continue;
          const iRect = inp.getBoundingClientRect();
          if (Math.abs((iRect.top + iRect.height / 2) - lMidY) > 22) continue;
          const dx = iRect.left - lRect.right;
          if (dx < -4 || dx > 360) continue;
          if (dx < bestDist) { bestDist = dx; best = inp; }
        }
        if (best) return best;
      }
    }
    return null;
  }

  /* ---- SAP VL02N SCREEN & CONTROL FINDERS ---- */
  function findObdInputField() {
    const cal = getCalEl('obdField');
    if (cal && isEditableInput(cal)) return cal;

    const inputs = document.querySelectorAll('input');
    for (let i = 0; i < inputs.length; i++) {
      const inp = inputs[i];
      if (!isEditableInput(inp)) continue;
      const meta = [
        inp.getAttribute('aria-label') || '',
        inp.getAttribute('title') || '',
        inp.getAttribute('name') || '',
        inp.getAttribute('id') || '',
      ].join(' ');
      if (/sales\\s*order|shipping\\s*point|from\\s*item|to\\s*item|delivery\\s*type|vehicle/i.test(meta)) continue;
      if (/likp[-_\\.]?vbeln|outbound\\s*delivery|\\bdelivery\\s*(?:no|number|document)?\\b/i.test(meta)) {
        return inp;
      }
    }
    return findInputRightOfLabel(
      [/^outbound\\s*delivery\\s*:?\\*?$/i, /^delivery\\s*:?\\*?$/i, /^delivery\\s*(?:no|doc(?:ument)?)\\s*:?\\*?$/i],
      [/sales\\s*order|shipping|type|date|from|to\\s*item|vehicle/i]
    );
  }

  function findVehicleOutField() {
    const cal = getCalEl('vehicleField');
    if (cal && isEditableInput(cal)) return cal;

    const inputs = document.querySelectorAll('input');
    for (let i = 0; i < inputs.length; i++) {
      const inp = inputs[i];
      if (!isEditableInput(inp)) continue;
      const meta = [
        inp.getAttribute('aria-label') || '',
        inp.getAttribute('title') || '',
        inp.getAttribute('name') || '',
        inp.getAttribute('id') || '',
      ].join(' ');
      if (/veh.*out|vehicle\\s*no\\.?\\s*out|actual\\s*vehicle/i.test(meta) && !/veh.*in\\b|incoming/i.test(meta)) {
        return inp;
      }
    }
    return findInputRightOfLabel(
      [/vehicle\\s*no\\.?\\s*out\\s*:?\\*?$/i, /veh\\.?\\s*no\\.?\\s*out/i, /actual\\s*vehicle/i],
      [/\\bin\\b/i, /incoming/i, /date/i, /bill/i, /challan/i, /driver/i, /gate/i, /gr\\//i, /mge/i, /mrn/i, /slip/i]
    );
  }

  function compileCustomRegex(rule) {
    const raw = String((rule && (rule.labelPattern || rule.label)) || '').trim();
    if (!raw) return null;
    try {
      return new RegExp(raw, 'i');
    } catch (e) {
      const esc = raw.replace(/[.*+?^\${}()|[\\]\\\\]/g, '\\\\$&');
      return new RegExp(esc, 'i');
    }
  }

  function findCustomFieldInput(rule) {
    if (!rule) return null;
    const calKey = 'custom_' + String(rule.id || '');
    const calEl = getCalEl(calKey);
    if (calEl && isEditableInput(calEl)) return calEl;
    if (rule.calSelector) {
      try {
        const direct = document.querySelector(rule.calSelector);
        if (direct && isEditableInput(direct)) return direct;
      } catch (e) {}
    }
    const rx = compileCustomRegex(rule);
    if (!rx) return null;

    // 1. Direct input metadata match
    const inputs = document.querySelectorAll('input, textarea');
    for (let i = 0; i < inputs.length; i++) {
      const inp = inputs[i];
      if (!isEditableInput(inp)) continue;
      const meta = [
        inp.getAttribute('aria-label') || '',
        inp.getAttribute('title') || '',
        inp.getAttribute('name') || '',
        inp.getAttribute('placeholder') || '',
      ].join(' ');
      if (meta && rx.test(meta)) return inp;
    }

    // 2. SAP label-to-input geometric / table sibling lookup
    const exactLbl = rule.label ? new RegExp('^' + String(rule.label).replace(/[.*+?^\${}()|[\\]\\\\]/g, '\\\\$&') + '\\\\s*:?\\\\*?$', 'i') : null;
    const pats = exactLbl ? [exactLbl, rx] : [rx];
    return findInputRightOfLabel(pats, [/order|delivery\\s*type|shipping\\s*point/i]);
  }

  function findSaveButton() {
    const calSave = getCalEl('saveBtn');
    if (calSave) {
      const t = closestClickable(calSave);
      if (t && !isButtonDisabled(t) && !t.closest('[role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox')) {
        return t;
      }
    }
    const btn11Nodes = document.querySelectorAll('[id$="::btn[11]"], [id*="tbar"][id*="btn[11]"]');
    for (let i = 0; i < btn11Nodes.length; i++) {
      const el = closestClickable(btn11Nodes[i]);
      if (!el || (hudEl && hudEl.contains(el)) || !isVisible(el) || isButtonDisabled(el)) continue;
      if (el.closest && el.closest('[role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox')) continue;
      return el;
    }
    const cands = [];
    const btns = document.querySelectorAll(SAP_BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const raw = btns[i];
      if (!raw || (hudEl && hudEl.contains(raw))) continue;
      if (raw.closest && raw.closest('[role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox, [ct="PW"], [ct="MBOX"], #shell-header, #shell-hdr, .sapUshellShellHead')) continue;
      const el = closestClickable(raw);
      if (!el || (hudEl && hudEl.contains(el)) || !isVisible(el) || isButtonDisabled(el)) continue;
      const visText = cleanText(el.textContent || '');
      const lbl = cleanText(getElLabel(el));
      if (!lbl || lbl.length > 48) continue;
      if (/layout|variant|do\\s*not\\s*save|don'?t\\s*save|without\\s*sav|post\\s*goods\\s*issue/i.test(lbl)) continue;
      if (/^save(?:\\s*\\(ctrl\\+s\\))?$/i.test(visText) || /^save(?:\\s*\\(ctrl\\+s\\))?$/i.test(lbl)) {
        const r = el.getBoundingClientRect();
        cands.push({ el, score: (/^save$/i.test(visText) ? 160 : 100) + (r.top >= 250 ? 40 : 0) });
      }
    }
    cands.sort((a, b) => b.score - a.score);
    return cands.length > 0 ? cands[0].el : null;
  }

  function findPgiButton() {
    const cal = getCalEl('pgiBtn');
    if (cal && !isButtonDisabled(cal)) return closestClickable(cal);
    const btns = document.querySelectorAll(SAP_BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const el = closestClickable(btns[i]);
      if (!el || (hudEl && hudEl.contains(el)) || !isVisible(el) || isButtonDisabled(el)) continue;
      const t = getElLabel(el);
      if (t.length <= 80 && /post\\s*goods\\s*issue/i.test(t)) return el;
    }
    return null;
  }

  function findHeaderButton() {
    const cal = getCalEl('headerBtn');
    if (cal && !isButtonDisabled(cal)) return closestClickable(cal);
    const btns = document.querySelectorAll(SAP_BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const el = closestClickable(btns[i]);
      if (!el || (hudEl && hudEl.contains(el)) || !isVisible(el) || isButtonDisabled(el)) continue;
      const t = getElLabel(el);
      if (t.length <= 60 && /display\\s*header|header\\s*details|goto.*header|\\bheader\\b/i.test(t) && !/item|overview|status/i.test(t)) {
        return el;
      }
    }
    const pgi = findPgiButton();
    if (pgi) {
      const pRect = pgi.getBoundingClientRect();
      const pMidY = pRect.top + pRect.height / 2;
      const seen = [];
      const rowIcons = [];
      for (let i = 0; i < btns.length; i++) {
        const b = closestClickable(btns[i]);
        if (!b || b === pgi || seen.indexOf(b) !== -1 || (hudEl && hudEl.contains(b)) || !isVisible(b)) continue;
        seen.push(b);
        const r = b.getBoundingClientRect();
        if (Math.abs((r.top + r.height / 2) - pMidY) <= 18 && r.right <= pRect.left + 2 && r.width >= 16 && r.width <= 54) {
          rowIcons.push(b);
        }
      }
      rowIcons.sort((a, b) => a.getBoundingClientRect().left - b.getBoundingClientRect().left);
      if (rowIcons.length >= 2) return rowIcons[1];
    }
    return null;
  }

  function findCustomTab() {
    const cal = getCalEl('customTab');
    if (cal) return closestClickable(cal);
    const tabs = document.querySelectorAll('div[role="tab"], span[role="tab"], td[role="tab"], a[role="tab"], [ct="TS"], [class*="lsTabStrip"]');
    for (let i = 0; i < tabs.length; i++) {
      const el = tabs[i];
      if (!isVisible(el)) continue;
      const t = cleanText(el.textContent || '');
      if (/^custom(\\s*data|\\s*tab|\\s*fields)?$/i.test(t) || /^additional\\s*data/i.test(t) || /vehicle\\s*details/i.test(t)) {
        return closestClickable(el);
      }
    }
    return null;
  }

  function findWebGuiBackButton() {
    const cal = getCalEl('backBtn');
    if (cal && !isButtonDisabled(cal)) return closestClickable(cal);
    const isOuterShell = (el) => Boolean(el && (el.id === 'backBtn' || /-backBtn$/i.test(String(el.id || '')) || (el.closest && el.closest('#shell-header, #shell-hdr, .sapUshellShellHead'))));
    const btn3 = document.querySelectorAll('[id$="::btn[3]"], [id*="tbar"][id*="btn[3]"], button[title*="Back (F3)" i], [role="button"][title*="Back (F3)" i]');
    for (let i = 0; i < btn3.length; i++) {
      const el = btn3[i];
      if (!el || (hudEl && hudEl.contains(el)) || isOuterShell(el) || !isVisible(el) || isButtonDisabled(el)) continue;
      return closestClickable(el);
    }
    return null;
  }

  function readOpenDeliveryNo() {
    try {
      const delInps = document.querySelectorAll('input[aria-label*="Delivery" i], input[title*="Delivery" i], input[id*="VBELN" i]');
      for (let i = 0; i < delInps.length; i++) {
        const inp = delInps[i];
        if (!isVisible(inp) || (hudEl && hudEl.contains(inp))) continue;
        const v = normObd(inp.value || '');
        if (/^(?:PNL\\d{6,10}|8\\d{7,9}|\\d{7,12})$/.test(v)) return v;
      }
      const hTxt = readRightOfHeader([/^outbound\\s*delivery\\s*:?$/i, /^delivery\\s*:?$/i]);
      if (hTxt) {
        const n = normObd(hTxt.split(/\\s+/)[0]);
        if (/^[A-Z0-9]{6,14}$/.test(n)) return n;
      }
      const hdrs = document.querySelectorAll('h1, h2, .sapUshellAppTitleText, [id*="title"], .lsHdTitle');
      for (let i = 0; i < hdrs.length; i++) {
        const t = cleanText(hdrs[i].textContent || '');
        const m = t.match(/change\\s+(?:outbound\\s+)?delivery\\s+([A-Z0-9]{6,14})/i);
        if (m && m[1]) return normObd(m[1]);
      }
    } catch (e) {}
    return '';
  }

  function readRightOfHeader(patterns) {
    const nodes = document.querySelectorAll('label, span, td, bdi');
    for (let p = 0; p < patterns.length; p++) {
      for (let i = 0; i < nodes.length; i++) {
        const n = nodes[i];
        if ((hudEl && hudEl.contains(n)) || !isVisible(n) || n.children.length > 2) continue;
        const t = cleanText(n.textContent);
        if (!t || t.length > 30 || !patterns[p].test(t)) continue;
        const lRect = n.getBoundingClientRect();
        const midY = lRect.top + lRect.height / 2;
        const inps = document.querySelectorAll('input');
        for (let k = 0; k < inps.length; k++) {
          const inp = inps[k];
          if (!isVisible(inp)) continue;
          const r = inp.getBoundingClientRect();
          if (Math.abs((r.top + r.height / 2) - midY) <= 18 && r.left >= lRect.right - 4 && r.left - lRect.right <= 260) {
            if (inp.value && inp.value.trim()) return inp.value.trim();
          }
        }
      }
    }
    return '';
  }

  function isWrongTcodeScreen() {
    const h = String(window.location.href || '');
    const t = String(document.title || '');
    let shellTitle = '';
    try {
      const sh = document.querySelector('#shellAppTitle, .sapUshellAppTitleText, [id*="shellAppTitle"]');
      if (sh) shellTitle = String(sh.textContent || '');
    } catch (e) {}
    const combo = h + ' ' + t + ' ' + shellTitle;
    if (/OutboundDelivery[-_]?change|\\bVL02N\\b|Change\\s+Outbound\\s+Delivery/i.test(combo)) return '';
    if (/OutboundDelivery[-_]?create|\\bVL01N\\b|Create\\s+Outbound\\s+Delivery/i.test(combo)) return 'VL01N';
    if (/SalesOrder[-_]?(?:change|manage)|\\bVA0[23]\\b|Change\\s+Sales\\s+Order/i.test(combo)) return 'VA02';
    return '';
  }

  function hasCustomFieldVisible() {
    if (findVehicleOutField()) return true;
    const rules = (currentState.queue && Array.isArray(currentState.queue.customFields)) ? currentState.queue.customFields : [];
    for (let i = 0; i < rules.length; i++) {
      if (rules[i] && rules[i].enabled && findCustomFieldInput(rules[i])) return true;
    }
    return false;
  }

  function detectLocalScreen() {
    const wrong = isWrongTcodeScreen();
    if (wrong && !findObdInputField() && !hasCustomFieldVisible()) return 'WRONG_TCODE_' + wrong;
    if (hasCustomFieldVisible()) return 'CUSTOM_HEADER';
    const hasSaveOrPgi = Boolean(findSaveButton() || findPgiButton());
    const obdInp = findObdInputField();
    if (obdInp && !hasSaveOrPgi) return 'INITIAL';
    if (hasSaveOrPgi) {
      if (findCustomTab()) return 'HEADER_TABS';
      return 'OVERVIEW';
    }
    const pw = document.querySelector('input[type="password"]');
    if (pw && isVisible(pw)) return 'SESSION_EXPIRED';
    return 'UNKNOWN';
  }

  function scanSapMessages() {
    let savedObd = '';
    let noChange = false;
    let errBanner = '';
    const els = document.querySelectorAll('#msgarea, .lsMessageBar, [role="status"], [role="alert"], [id*="msg"], [id*="STATUS"], .sapMMessageStrip, .sapMToast');
    for (let i = 0; i < els.length; i++) {
      const el = els[i];
      if (!el || (hudEl && hudEl.contains(el))) continue;
      const txt = cleanText(el.textContent || '');
      if (!txt || txt.length > 260) continue;

      if (/no\\s+data\\s+was\\s+changed|data\\s+was\\s+not\\s+changed/i.test(txt)) {
        noChange = true;
      }
      if (/\\b(?:saved|posted)\\b/i.test(txt) && /outbound|delivery|goods\\s*issue/i.test(txt) && !/not\\s+(?:been\\s+)?saved|cannot|error|failed/i.test(txt)) {
        const m = txt.match(/delivery\\s+([A-Z0-9]{6,14})\\s+(?:has\\s+been\\s+)?(?:saved|posted)/i);
        if (m && m[1]) savedObd = normObd(m[1]);
        else savedObd = savedObd || 'SAVED';
      }
      const isErrTxt = /(?:already\\s+being\\s+processed|does\\s+not\\s+exist|cannot\\s+be\\s+(?:changed|processed|posted)|document\\s+is\\s+incomplete|locked\\s+by|deficit\\s+of|posting\\s*(?:only\\s*)?possible\\s+in\\s+period|fill\\s+in\\s+all\\s+required|goods\\s+issue\\s+(?:already\\s+)?posted|no\\s+authorization)/i.test(txt);
      const hasErrIcon = Boolean(el.querySelector && el.querySelector('[class*="Error" i], img[alt*="Error" i], img[title*="Error" i]'));
      if (isErrTxt || (hasErrIcon && /error|locked|does\\s+not\\s+exist|incomplete|cannot/i.test(txt))) {
        errBanner = txt.slice(0, 150);
      }
    }
    return { savedObd, noChange, errBanner };
  }

  function dismissSafePopup(allowSaveContinue) {
    const dlgs = document.querySelectorAll('[role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox, [ct="PW"], [ct="MBOX"], .lsDlg');
    for (let i = 0; i < dlgs.length; i++) {
      const d = dlgs[i];
      if ((hudEl && hudEl.contains(d)) || !isVisible(d)) continue;
      const txt = cleanText(d.textContent || '');
      if (!txt || /log\\s*off|sign\\s*out/i.test(txt)) continue;
      const btns = d.querySelectorAll(SAP_BTN_SEL);
      // Cancel Delivery Processing [Yes] [No] -> if navigating back to skip/switch, Yes; otherwise No unless discard requested
      if (/cancel\\s*delivery\\s*processing|data\\s*will\\s*be\\s*lost|do\\s*you\\s*want\\s*to\\s*save/i.test(txt)) {
        const want = allowSaveContinue ? /^(no|discard|yes)$/i : /^(no|cancel)$/i;
        for (let b = 0; b < btns.length; b++) {
          const cand = closestClickable(btns[b]);
          if (!cand || !isVisible(cand) || isButtonDisabled(cand)) continue;
          const lbl = cleanText(getElLabel(cand));
          if (/^yes$/i.test(lbl) && /cancel\\s*delivery\\s*processing|data\\s*will\\s*be\\s*lost/i.test(txt)) {
            sapClick(cand);
            return { handled: true, txt };
          }
          if (want.test(lbl)) {
            sapClick(cand);
            return { handled: true, txt };
          }
        }
      }
      // Standard SAP Information / Warning modal -> Continue / OK
      if (!/delete|cancel\\s*delivery|save\\s*document/i.test(txt)) {
        for (let b = 0; b < btns.length; b++) {
          const cand = closestClickable(btns[b]);
          if (!cand || !isVisible(cand) || isButtonDisabled(cand)) continue;
          const lbl = cleanText(getElLabel(cand));
          if (/^(ok|continue|enter|close|yes)$/i.test(lbl)) {
            sapClick(cand);
            return { handled: true, txt };
          }
        }
      }
    }
    return { handled: false };
  }

  /* ---- QUEUE HELPERS ---- */
  function getJobs() {
    const q = currentState.queue;
    return q && Array.isArray(q.jobs) ? q.jobs : [];
  }

  function getActiveJob() {
    const jobs = getJobs();
    if (jobs.length === 0) return null;
    const idx = Math.max(0, Math.min(jobs.length - 1, Number(currentState.cursor || 0)));
    return { job: jobs[idx], idx, total: jobs.length };
  }

  function getEnabledCustomRules() {
    const q = currentState.queue;
    const rules = q && Array.isArray(q.customFields) ? q.customFields : [];
    return rules.filter((r) => r && r.enabled);
  }

  function resolveJobUpdates(job) {
    const q = currentState.queue || {};
    const targetVeh = normVeh(job.newVehicleNo || q.bulkVehicleNo || '');
    const fieldValues = [];
    const rules = getEnabledCustomRules();
    for (let i = 0; i < rules.length; i++) {
      const r = rules[i];
      let val = '';
      if (job.customFields && job.customFields[r.id] !== undefined && String(job.customFields[r.id]).trim() !== '') {
        val = String(job.customFields[r.id]).trim();
      } else if (job.customFields && job.customFields[r.label] !== undefined && String(job.customFields[r.label]).trim() !== '') {
        val = String(job.customFields[r.label]).trim();
      } else if (r.id === 'driverMobile' && job.driverMobile) {
        val = String(job.driverMobile).trim();
      } else if (r.id === 'driverName' && job.driverName) {
        val = String(job.driverName).trim();
      } else if (r.id === 'transporter' && job.transporter) {
        val = String(job.transporter).trim();
      } else if (r.id === 'lrNo' && job.lrNo) {
        val = String(job.lrNo).trim();
      } else if (r.value) {
        val = String(r.value).trim();
      }
      if (val) {
        fieldValues.push({
          rule: r,
          value: r.uppercase ? val.toUpperCase() : val,
        });
      }
    }
    const actionMode = (job.actionMode || q.actionMode) === 'pgi' ? 'pgi' : 'save';
    return { targetVeh, fieldValues, actionMode };
  }

  /* ---- FRAME EXECUTION HANDLERS ---- */
  function postToTop(action, extra) {
    const payload = Object.assign({ action }, extra || {});
    if (IS_TOP) {
      handleTopReport(payload);
    } else {
      send({ type: 'REPORT_TO_TOP', payload });
    }
  }

  function dispatchAction(action, extra) {
    const reqId = action + '_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6);
    const payload = Object.assign({ action, reqId }, extra || {});
    send({ type: 'RELAY_TO_FRAMES', payload });
  }

  async function execOpenObd(job) {
    const inp = findObdInputField();
    if (!inp) return { ok: false, notHere: true };
    const wantObd = normObd(job.obdNo);
    if (!wantObd) return { ok: false, msg: 'Invalid OBD number.' };
    flashEl(inp, '#4338ca');
    setSapInputValue(inp, wantObd, false);
    await delay(50);
    if (normObd(inp.value) !== wantObd) {
      setSapInputValue(inp, wantObd, false);
      await delay(60);
    }
    if (normObd(inp.value) !== wantObd) {
      return { ok: false, msg: 'Outbound Delivery input readback mismatch.' };
    }
    setSapInputValue(inp, wantObd, 'enter');
    return { ok: true, msg: 'Opening VL02N OBD ' + wantObd + '...' };
  }

  async function execOpenHeaderCustom() {
    if (hasCustomFieldVisible()) return { ok: true, alreadyAtCustom: true, msg: 'Custom tab already open.' };
    const ct = findCustomTab();
    if (ct) {
      flashEl(ct, '#4338ca');
      sapClick(ct);
      return { ok: true, clickedTab: true, msg: 'Custom tab clicked...' };
    }
    const hdr = findHeaderButton();
    if (hdr) {
      flashEl(hdr, '#4338ca');
      sapClick(hdr);
      return { ok: true, clickedHdr: true, msg: 'Header opened — switching to Custom tab...' };
    }
    return { ok: false, notHere: true };
  }

  async function execFillCustomAndSave(job, doSave) {
    if (!hasCustomFieldVisible()) return { ok: false, notHere: true };
    const plan = resolveJobUpdates(job);
    const changes = [];
    let oldVehRead = '';

    // 1. Optional Old Vehicle guard + Vehicle Swap
    const vehField = findVehicleOutField();
    if (vehField) {
      oldVehRead = normVeh(vehField.value || '');
      if (job.onlyIfOldVehMatches && job.oldVehicleNo) {
        const expOld = normVeh(job.oldVehicleNo);
        if (expOld && oldVehRead !== expOld && (!plan.targetVeh || oldVehRead !== plan.targetVeh)) {
          return {
            ok: false,
            fatalReason: 'Old Vehicle mismatch (SAP: ' + (oldVehRead || 'BLANK') + ' != Expected: ' + expOld + ')',
          };
        }
      }
      if (plan.targetVeh) {
        flashEl(vehField, '#4338ca');
        setSapInputValue(vehField, plan.targetVeh, 'tab');
        await delay(90);
        if (normVeh(vehField.value) !== plan.targetVeh) {
          setSapInputValue(vehField, plan.targetVeh, 'tab');
          await delay(120);
        }
        const readBackVeh = normVeh(vehField.value);
        if (readBackVeh !== plan.targetVeh) {
          return {
            ok: false,
            fatalReason: 'Vehicle No Out write verify failed (SAP has "' + readBackVeh + '", want "' + plan.targetVeh + '").',
          };
        }
        flashEl(vehField, '#059669');
        changes.push('Veh: ' + (oldVehRead || 'BLANK') + ' -> ' + plan.targetVeh);
      }
    } else if (plan.targetVeh) {
      return {
        ok: false,
        fatalReason: 'Vehicle No Out field not found on Custom Tab (click "Pick VehOut" once).',
      };
    }

    // 2. Fill all enabled Custom Tab fields (Driver Mobile, Driver Name, Transporter, LR No, custom fields...)
    for (let i = 0; i < plan.fieldValues.length; i++) {
      const fv = plan.fieldValues[i];
      const inp = findCustomFieldInput(fv.rule);
      if (!inp) {
        return {
          ok: false,
          fatalReason: 'Custom field "' + fv.rule.label + '" not found on SAP screen. Open Custom Tab & click "Pick" next to "' + fv.rule.label + '".',
        };
      }
      const prevV = cleanText(inp.value || '');
      flashEl(inp, '#4338ca');
      setSapInputValue(inp, fv.value, 'tab');
      await delay(80);
      if (cleanText(inp.value).toUpperCase() !== cleanText(fv.value).toUpperCase()) {
        setSapInputValue(inp, fv.value, 'tab');
        await delay(110);
      }
      const rb = cleanText(inp.value);
      if (rb.toUpperCase() !== cleanText(fv.value).toUpperCase()) {
        return {
          ok: false,
          fatalReason: 'Field "' + fv.rule.label + '" readback mismatch (SAP: "' + rb + '" != "' + fv.value + '").',
        };
      }
      flashEl(inp, '#059669');
      changes.push(fv.rule.label + ': ' + (prevV ? prevV + ' -> ' : '') + rb);
    }

    if (changes.length === 0) {
      return {
        ok: false,
        fatalReason: 'Koi bhi Target Vehicle ya Custom Field value set nahi hai!',
      };
    }

    if (!doSave) {
      return {
        ok: true,
        pausedBeforeSave: true,
        oldVehicleNo: oldVehRead,
        changesSummary: changes.join(' | '),
        msg: '⏸ PAUSED BEFORE SAVE (' + job.obdNo + '): ' + changes.join(' | ') + ' — Check karke Save/PGI dabayein.',
      };
    }

    await delay(140);
    if (plan.actionMode === 'pgi') {
      const pgiBtn = findPgiButton();
      if (!pgiBtn) return { ok: false, fatalReason: 'Post Goods Issue button not found. Use "Pick PGI" once.' };
      flashEl(pgiBtn, '#b45309');
      sapClick(pgiBtn);
      return {
        ok: true,
        saveClicked: true,
        mode: 'pgi',
        oldVehicleNo: oldVehRead,
        changesSummary: changes.join(' | '),
        msg: 'Filled & clicked PGI for ' + job.obdNo + '...',
      };
    }

    const saveBtn = findSaveButton();
    if (!saveBtn) return { ok: false, fatalReason: 'Save button not found. Use "Pick Save" once.' };
    flashEl(saveBtn, '#059669');
    sapClick(saveBtn);
    return {
      ok: true,
      saveClicked: true,
      mode: 'save',
      oldVehicleNo: oldVehRead,
      changesSummary: changes.join(' | '),
      msg: 'Filled & clicked Save for ' + job.obdNo + '...',
    };
  }

  async function execNavBack() {
    if (detectLocalScreen() === 'INITIAL') return { ok: true, atInit: true };
    const pop = dismissSafePopup(true);
    if (pop.handled) return { ok: true, clickedPop: true };
    const backBtn = findWebGuiBackButton();
    if (backBtn) {
      flashEl(backBtn, '#d97706');
      sapClick(backBtn);
      return { ok: true, clickedBack: true };
    }
    try {
      const tgt = document.activeElement || document.body;
      tgt.dispatchEvent(new KeyboardEvent('keydown', { key: 'F3', code: 'F3', keyCode: 114, which: 114, bubbles: true, cancelable: true }));
      tgt.dispatchEvent(new KeyboardEvent('keyup', { key: 'F3', code: 'F3', keyCode: 114, which: 114, bubbles: true, cancelable: true }));
    } catch (e) {}
    return { ok: false, notHere: true };
  }

  async function handleFrameAction(action, d) {
    if (action === 'QUERY_SCREEN') {
      const scr = detectLocalScreen();
      const busy = isSapBusy();
      const msgs = scanSapMessages();
      const openObd = scr !== 'INITIAL' && scr !== 'UNKNOWN' ? readOpenDeliveryNo() : '';
      const vf = scr === 'CUSTOM_HEADER' ? findVehicleOutField() : null;
      const openVeh = vf ? normVeh(vf.value || '') : '';
      postToTop('SCREEN_STATE', {
        screen: scr,
        busy,
        fromMain: scr !== 'UNKNOWN' || !window.frameElement,
        openObd,
        openVeh,
        savedObd: msgs.savedObd,
        noChange: msgs.noChange,
        errBanner: msgs.errBanner,
      });
      return;
    }

    const active = getActiveJob();
    const job = active ? active.job : null;
    if (!job) return;

    if (action === 'STEP_OPEN_OBD') {
      const r = await execOpenObd(job);
      if (!r.notHere) postToTop('ACTION_RESULT', Object.assign({ fromAction: action }, r));
    } else if (action === 'STEP_OPEN_CUSTOM') {
      const r = await execOpenHeaderCustom();
      if (!r.notHere) postToTop('ACTION_RESULT', Object.assign({ fromAction: action }, r));
    } else if (action === 'STEP_FILL_AND_SAVE') {
      const r = await execFillCustomAndSave(job, Boolean(d && d.doSave));
      if (!r.notHere) postToTop('ACTION_RESULT', Object.assign({ fromAction: action, obdNo: job.obdNo }, r));
    } else if (action === 'DISMISS_SAFE_POPUP') {
      dismissSafePopup(Boolean(d && d.allowSaveContinue));
    } else if (action === 'NAV_BACK') {
      await execNavBack();
    }
  }

  function handleTopReport(d) {
    if (!IS_TOP || !d) return;
    if (d.action === 'SCREEN_STATE') {
      const now = Date.now();
      if (d.fromMain) {
        latestScreen.mainTs = now;
        latestScreen.mainBusyTs = d.busy ? now : 0;
      }
      if (d.busy) latestScreen.busyTs = now;
      else if (d.fromMain) latestScreen.busyTs = 0;
      if (d.savedObd) {
        latestScreen.savedObd = String(d.savedObd);
        latestScreen.savedBannerTs = now;
      }
      if (d.noChange) {
        latestScreen.noChangeSeenTs = now;
      }
      if (d.errBanner) {
        latestScreen.errBanner = String(d.errBanner);
        latestScreen.errBannerTs = now;
      }
      if (d.screen && d.screen !== 'UNKNOWN') {
        latestScreen.screen = d.screen;
        latestScreen.ts = now;
        if (d.openObd) latestScreen.openObd = d.openObd;
        if (d.openVeh) latestScreen.openVeh = d.openVeh;
      }
      return;
    }

    if (d.action === 'ACTION_RESULT') {
      if (d.msg) setStatus(d.msg);
      const ar = currentState.autoRun || {};
      if (d.pausedBeforeSave && ar.running) {
        stopAutoRun(d.msg || 'Paused before Save.');
        return;
      }
      if (d.fatalReason && ar.running) {
        if (currentState.skipOnError !== false) {
          void skipCurrentJobAndContinue(d.fatalReason, true);
        } else {
          stopAutoRun('⛔ ' + d.fatalReason);
        }
        return;
      }
      if (d.fromAction === 'STEP_FILL_AND_SAVE' && d.saveClicked && ar.running) {
        saveAutoRun(true, 'WAIT_SAVE', {
          saveClickedAt: Date.now(),
          pendingOldVeh: d.oldVehicleNo || '',
          pendingSummary: d.changesSummary || '',
        });
      }
    }
  }

  /* ---- STATE MACHINE ---- */
  function getTimings() {
    if (currentState.speedProfile === 'fast') {
      return { tickMs: 320, settleMs: 320, saveWaitMs: 900 };
    }
    if (currentState.speedProfile === 'slow') {
      return { tickMs: 650, settleMs: 1100, saveWaitMs: 2200 };
    }
    return { tickMs: 440, settleMs: 550, saveWaitMs: 1350 };
  }

  function saveAutoRun(running, phase, extra) {
    if (running && Date.now() < manualStopGuardUntil) return;
    const prev = currentState.autoRun || {};
    const now = Date.now();
    const enteredAt = running && prev.running && prev.phase === phase && prev.enteredAt ? prev.enteredAt : now;
    currentState.autoRun = Object.assign(
      { running: Boolean(running), phase: phase || 'IDLE', ts: now, enteredAt, statusMsg: lastStatusMsg },
      extra || {}
    );
    send({ type: 'SET_AUTORUN', autoRun: currentState.autoRun });
    syncHud();
  }

  function stopAutoRun(reason) {
    manualStopGuardUntil = Date.now() + 4500;
    if (autoNudgeTimer) { clearTimeout(autoNudgeTimer); autoNudgeTimer = null; }
    if (autoLoopTimer) { clearInterval(autoLoopTimer); autoLoopTimer = null; }
    autoBusy = false;
    saveAutoRun(false, 'IDLE');
    if (reason) {
      setStatus(reason);
      send({ type: 'NOTIFY_ALERT', title: 'VL02N Bulk Edit Bot', message: reason, kind: /DONE|SAVED/i.test(reason) ? 'info' : 'warn' });
    }
  }

  function findNextPendingIdx(afterIdx) {
    const jobs = getJobs();
    for (let i = Math.max(0, afterIdx + 1); i < jobs.length; i++) {
      if (jobs[i] && jobs[i].obdNo) return i;
    }
    return -1;
  }

  async function skipCurrentJobAndContinue(reason, fromAuto) {
    const active = getActiveJob();
    if (!active) {
      stopAutoRun(reason || 'Queue empty.');
      return;
    }
    const cleanReason = cleanText(reason || 'Skipped').slice(0, 160);
    await send({
      type: 'ADD_SKIPPED_LOG',
      entry: {
        obdNo: active.job.obdNo,
        demandId: active.job.demandId || '',
        reason: cleanReason,
        at: new Date().toISOString(),
      },
    });
    const nextIdx = findNextPendingIdx(active.idx);
    if (nextIdx < 0) {
      stopAutoRun('DONE (with skips)! Last skipped: ' + active.job.obdNo + ' (' + cleanReason + ')');
      return;
    }
    currentState.cursor = nextIdx;
    await send({ type: 'SET_CURSOR', cursor: nextIdx });
    if (fromAuto) {
      latestScreen.errBanner = '';
      latestScreen.errBannerTs = 0;
      saveAutoRun(true, 'NAV_CLEAN_INIT');
      ensureAutoTimer();
    } else {
      setStatus('Skipped ' + active.job.obdNo + ' -> Next #' + (nextIdx + 1));
      syncHud();
    }
  }

  async function completeJobAndAdvance(active, statusTag, arMeta) {
    const plan = resolveJobUpdates(active.job);
    await send({
      type: 'ADD_DONE_LOG',
      entry: {
        obdNo: active.job.obdNo,
        demandId: active.job.demandId || '',
        oldVehicleNo: (arMeta && arMeta.pendingOldVeh) || active.job.oldVehicleNo || '',
        newVehicleNo: plan.targetVeh || '',
        summary: (arMeta && arMeta.pendingSummary) || '',
        mode: plan.actionMode,
        status: statusTag,
        at: new Date().toISOString(),
      },
    });

    const nextIdx = findNextPendingIdx(active.idx);
    if (nextIdx < 0) {
      stopAutoRun('DONE! Sabhi ' + active.total + ' OBD(s) update ho gaye.');
      return;
    }
    currentState.cursor = nextIdx;
    await send({ type: 'SET_CURSOR', cursor: nextIdx });
    latestScreen.savedObd = '';
    latestScreen.savedBannerTs = 0;
    latestScreen.noChangeSeenTs = 0;
    latestScreen.errBanner = '';
    latestScreen.errBannerTs = 0;
    latestScreen.openRetries = 0;
    saveAutoRun(true, 'INIT');
    ensureAutoTimer();
  }

  async function runAutoTick() {
    const active = getActiveJob();
    if (!active) {
      stopAutoRun('Queue empty!');
      return;
    }
    const ar = currentState.autoRun || {};
    if (!ar.running) return;
    const timings = getTimings();
    const age = Date.now() - Number(ar.ts || 0);
    const hardAge = Date.now() - Number(ar.enteredAt || ar.ts || 0);

    dispatchAction('QUERY_SCREEN');
    const scr = Date.now() - latestScreen.ts < 2500 ? latestScreen.screen : 'UNKNOWN';
    const topBusy = isSapBusy() || (Date.now() - latestScreen.busyTs < 1400);

    if (/^WRONG_TCODE_/.test(scr) && !topBusy) {
      stopAutoRun('⚠️ Galat SAP tab (' + scr.replace('WRONG_TCODE_', '') + ') khula hai! SAP VL02N (Change Outbound Delivery) kholkar RUN AUTO dabayein.');
      return;
    }
    if (scr === 'SESSION_EXPIRED' && !topBusy) {
      stopAutoRun('⏸ SAP Session Timeout! Dubara login karein.');
      return;
    }

    if (ar.phase === 'NAV_CLEAN_INIT') {
      if (scr === 'INITIAL' && !topBusy) {
        saveAutoRun(true, 'INIT');
        return;
      }
      if (!topBusy && (!latestScreen.lastHdrTry || Date.now() - latestScreen.lastHdrTry > 1800)) {
        latestScreen.lastHdrTry = Date.now();
        dispatchAction('NAV_BACK');
      }
      if (hardAge > 22000) {
        stopAutoRun('VL02N Initial screen par wapas aakar RUN AUTO dabayein.');
      }
      return;
    }

    if (ar.phase === 'INIT') {
      if (topBusy) {
        setStatus('[SAP Wait] VL02N ready ho raha hai...');
        return;
      }
      if (scr === 'CUSTOM_HEADER' || scr === 'HEADER_TABS' || scr === 'OVERVIEW') {
        const openO = normObd(latestScreen.openObd);
        const wantO = normObd(active.job.obdNo);
        if (openO && openO === wantO) {
          saveAutoRun(true, scr === 'CUSTOM_HEADER' ? 'AT_CUSTOM' : 'OPEN_HEADER');
          return;
        }
        // Different delivery is open -> step back cleanly
        if (!latestScreen.lastHdrTry || Date.now() - latestScreen.lastHdrTry > 1600) {
          latestScreen.lastHdrTry = Date.now();
          dispatchAction('NAV_BACK');
        }
        return;
      }
      if (scr === 'INITIAL') {
        latestScreen.errBanner = '';
        latestScreen.errBannerTs = 0;
        latestScreen.savedObd = '';
        latestScreen.savedBannerTs = 0;
        latestScreen.noChangeSeenTs = 0;
        latestScreen.openRetries = 0;
        latestScreen.lastOpenTry = Date.now();
        setStatus('[1/4] Opening VL02N OBD ' + active.job.obdNo + '...');
        dispatchAction('STEP_OPEN_OBD');
        saveAutoRun(true, 'WAIT_OPEN');
        return;
      }
      if (hardAge > 20000) {
        stopAutoRun('VL02N Initial screen (Outbound Delivery) nahi mila.');
      }
      return;
    }

    if (ar.phase === 'WAIT_OPEN') {
      if (latestScreen.errBanner && latestScreen.errBannerTs >= Number(ar.enteredAt || 0)) {
        const err = latestScreen.errBanner;
        if (currentState.skipOnError !== false) {
          await skipCurrentJobAndContinue(err, true);
        } else {
          stopAutoRun('⛔ VL02N Error (' + active.job.obdNo + '): ' + err);
        }
        return;
      }
      if ((scr === 'CUSTOM_HEADER' || scr === 'HEADER_TABS' || scr === 'OVERVIEW') && !topBusy) {
        saveAutoRun(true, scr === 'CUSTOM_HEADER' ? 'AT_CUSTOM' : 'OPEN_HEADER');
        return;
      }
      if (!topBusy && scr === 'INITIAL' && age > 3500 && (latestScreen.openRetries || 0) < 2 && Date.now() - latestScreen.lastOpenTry > 3200) {
        latestScreen.openRetries = (latestScreen.openRetries || 0) + 1;
        latestScreen.lastOpenTry = Date.now();
        dispatchAction('STEP_OPEN_OBD');
        return;
      }
      if (!topBusy && age > 1500 && Date.now() - (latestScreen.lastHdrTry || 0) > 1500) {
        latestScreen.lastHdrTry = Date.now();
        dispatchAction('DISMISS_SAFE_POPUP', { allowSaveContinue: false });
      }
      if (hardAge > 32000) {
        if (currentState.skipOnError !== false) {
          await skipCurrentJobAndContinue('OBD load timeout', true);
        } else {
          stopAutoRun('⏸ OBD ' + active.job.obdNo + ' load nahi hua.');
        }
      }
      return;
    }

    if (ar.phase === 'OPEN_HEADER') {
      if (topBusy) return;
      if (scr === 'CUSTOM_HEADER') {
        saveAutoRun(true, 'AT_CUSTOM');
        return;
      }
      if (age >= timings.settleMs || !latestScreen.lastHdrTry || Date.now() - latestScreen.lastHdrTry > 2400) {
        latestScreen.lastHdrTry = Date.now();
        setStatus('[2/4] Opening Header -> Custom tab...');
        dispatchAction('STEP_OPEN_CUSTOM');
      }
      if (hardAge > 26000) {
        if (currentState.skipOnError !== false) {
          await skipCurrentJobAndContinue('Custom tab nahi mila', true);
        } else {
          stopAutoRun('⏸ Header / Custom Tab nahi mila (' + active.job.obdNo + '). Pick Header / Pick CustomTab use karein.');
        }
      }
      return;
    }

    if (ar.phase === 'AT_CUSTOM') {
      if (topBusy) return;
      if (scr !== 'CUSTOM_HEADER') {
        saveAutoRun(true, 'OPEN_HEADER');
        return;
      }
      if (hardAge < timings.settleMs) {
        setStatus('[SAP Sync] Custom tab settle ho raha hai...');
        return;
      }
      if (!latestScreen.lastSaveTry || Date.now() - latestScreen.lastSaveTry > 6000) {
        latestScreen.lastSaveTry = Date.now();
        const doSave = !currentState.pauseBeforeSave;
        setStatus(doSave ? '[3/4] Filling Custom fields & Saving...' : '[Verify] Filling fields (Pause Before Save ON)...');
        dispatchAction('STEP_FILL_AND_SAVE', { doSave });
      }
      return;
    }

    if (ar.phase === 'WAIT_SAVE') {
      const saveAt = Number(ar.saveClickedAt || ar.enteredAt || 0);
      const elapsed = Date.now() - saveAt;
      if (latestScreen.errBanner && latestScreen.errBannerTs >= saveAt) {
        const err = latestScreen.errBanner;
        if (currentState.skipOnError !== false) {
          await skipCurrentJobAndContinue(err, true);
        } else {
          stopAutoRun('⛔ Save Error (' + active.job.obdNo + '): ' + err);
        }
        return;
      }
      const noChangeFresh = latestScreen.noChangeSeenTs >= saveAt;
      const savedFresh = latestScreen.savedBannerTs >= saveAt;
      if ((savedFresh || noChangeFresh || scr === 'INITIAL') && elapsed >= timings.saveWaitMs && !topBusy) {
        if (scr === 'INITIAL' || savedFresh || noChangeFresh) {
          await completeJobAndAdvance(active, noChangeFresh ? 'NO_CHANGE' : 'SAVED', ar);
          return;
        }
      }
      if (!topBusy && elapsed > 1600 && Date.now() - (latestScreen.lastHdrTry || 0) > 1600) {
        latestScreen.lastHdrTry = Date.now();
        dispatchAction('DISMISS_SAFE_POPUP', { allowSaveContinue: false });
      }
      if (hardAge > 35000) {
        stopAutoRun('⏸ Save confirmation wait timeout (' + active.job.obdNo + '). SAP message bar check karein.');
      }
    }
  }

  function ensureAutoTimer() {
    if (!IS_TOP) return;
    if (autoLoopTimer) return;
    const t = getTimings();
    autoLoopTimer = setInterval(async () => {
      if (!currentState.autoRun || !currentState.autoRun.running) {
        clearInterval(autoLoopTimer);
        autoLoopTimer = null;
        return;
      }
      if (autoBusy) return;
      autoBusy = true;
      try {
        await runAutoTick();
      } catch (err) {
        stopAutoRun('Error: ' + String((err && err.message) || err));
      } finally {
        autoBusy = false;
      }
    }, t.tickMs);
  }

  async function startAutoRun() {
    if (!IS_TOP) return;
    manualStopGuardUntil = 0;
    let active = getActiveJob();
    if (!active) {
      setStatus('Queue empty — checking GaadiDispatch tab...');
      const pulled = await send({ type: 'PULL_QUEUE_FROM_APP', force: true });
      if (pulled && pulled.ok) {
        await refreshState();
        active = getActiveJob();
      }
    }
    if (!active) {
      setStatus('Queue khali hai! GaadiDispatch -> VL02N Bot tab me OBD queue bhejein.');
      return;
    }
    const checkPlan = resolveJobUpdates(active.job);
    if (!checkPlan.targetVeh && checkPlan.fieldValues.length === 0) {
      stopAutoRun('Koi Target Vehicle ya Custom Tab Field value set nahi hai!');
      return;
    }
    saveAutoRun(true, 'INIT');
    ensureAutoTimer();
    void runAutoTick();
  }

  /* ---- HUD UI BUILDER (NO innerHTML!) ---- */
  function el(tag, styleText, text) {
    const n = document.createElement(tag);
    if (styleText) n.style.cssText = styleText;
    if (text !== undefined) n.textContent = text;
    return n;
  }

  function makeBtn(label, bg, fg, onClick) {
    const b = el(
      'button',
      'border:1px solid rgba(15,23,42,0.18);border-radius:4px;padding:4px 7px;font-size:10.5px;font-weight:700;cursor:pointer;background:' + bg + ';color:' + fg + ';white-space:nowrap;',
      label
    );
    b.type = 'button';
    b.addEventListener('click', onClick);
    return b;
  }

  function setStatus(msg) {
    lastStatusMsg = String(msg || '');
    if (IS_TOP && ui && ui.statusBar) ui.statusBar.textContent = lastStatusMsg;
  }

  function buildHud() {
    if (!IS_TOP || hudEl) return;
    hudEl = el(
      'div',
      'position:fixed;top:52px;right:14px;width:368px;max-height:88vh;z-index:2147483646;background:#f8fafc;color:#0f172a;border:2px solid #4338ca;border-radius:9px;box-shadow:0 14px 36px rgba(15,23,42,0.28);font-family:system-ui,-apple-system,Segoe UI,sans-serif;font-size:11.5px;display:none;flex-direction:column;overflow:hidden;'
    );

    const hdr = el(
      'div',
      'background:#1e1b4b;color:#f8fafc;padding:7px 10px;display:flex;align-items:center;justify-content:space-between;gap:6px;cursor:move;user-select:none;'
    );
    const hdrTitle = el('div', 'font-weight:800;font-size:12px;', 'VL02N Bulk Edit Bot v1.0');
    const hdrRight = el('div', 'display:flex;align-items:center;gap:4px;');
    const closeBtn = makeBtn('×', '#312e81', '#fff', () => send({ type: 'TOGGLE_HUD', open: false }));
    closeBtn.style.padding = '1px 7px';
    hdrRight.appendChild(closeBtn);
    hdr.appendChild(hdrTitle);
    hdr.appendChild(hdrRight);
    hudEl.appendChild(hdr);

    // Drag HUD
    let dragOn = false, dx = 0, dy = 0, sx = 0, sy = 0;
    hdr.addEventListener('mousedown', (e) => {
      if (e.target && e.target.tagName === 'BUTTON') return;
      dragOn = true;
      const r = hudEl.getBoundingClientRect();
      sx = r.left; sy = r.top; dx = e.clientX; dy = e.clientY;
      hudEl.style.right = 'auto';
      hudEl.style.left = sx + 'px';
      hudEl.style.top = sy + 'px';
    });
    window.addEventListener('mousemove', (e) => {
      if (!dragOn) return;
      hudEl.style.left = Math.max(4, Math.min(window.innerWidth - 120, sx + e.clientX - dx)) + 'px';
      hudEl.style.top = Math.max(4, Math.min(window.innerHeight - 40, sy + e.clientY - dy)) + 'px';
    });
    window.addEventListener('mouseup', () => { dragOn = false; });

    const body = el('div', 'padding:8px 10px;display:flex;flex-direction:column;gap:6px;overflow-y:auto;');

    // Quick Action Bar
    const quickBar = el('div', 'display:flex;flex-wrap:wrap;gap:5px;align-items:center;');
    const runBtn = makeBtn('▶ RUN AUTO', '#059669', '#fff', () => {
      if (currentState.autoRun && currentState.autoRun.running) stopAutoRun('Paused by user.');
      else void startAutoRun();
    });
    const skipBtn = makeBtn('⏭ Skip', '#d97706', '#fff', () => {
      void skipCurrentJobAndContinue('Skipped manually', Boolean(currentState.autoRun && currentState.autoRun.running));
    });
    const pullBtn = makeBtn('↻ Pull Q', '#4338ca', '#fff', async () => {
      const r = await send({ type: 'PULL_QUEUE_FROM_APP', force: true });
      await refreshState();
      setStatus(r && r.ok ? 'Queue pulled from GaadiDispatch!' : 'No VL02N queue found in GaadiDispatch tab.');
    });
    const customToggleBtn = makeBtn('⚙ Fields', '#1e293b', '#f8fafc', () => {
      customDrawerOpen = !customDrawerOpen;
      syncHud();
    });
    quickBar.appendChild(runBtn);
    quickBar.appendChild(skipBtn);
    quickBar.appendChild(pullBtn);
    quickBar.appendChild(customToggleBtn);
    body.appendChild(quickBar);

    // Job Card
    const card = el('div', 'background:#fff;border:1px solid #cbd5e1;border-radius:6px;padding:7px 9px;display:flex;flex-direction:column;gap:3px;');
    const jobTitle = el('div', 'font-weight:800;font-size:12px;color:#1e1b4b;', 'No OBD Queue Loaded');
    const jobSub = el('div', 'font-size:10.5px;color:#475569;word-break:break-word;', 'Send OBDs from GaadiDispatch -> VL02N tab');
    const badgeRow = el('div', 'display:flex;flex-wrap:wrap;gap:6px;align-items:center;font-size:10px;margin-top:2px;');
    const modeBadge = el('span', 'padding:1px 6px;border-radius:4px;font-weight:700;background:#e0e7ff;color:#312e81;', 'SAVE ONLY');
    const countBadge = el('span', 'padding:1px 6px;border-radius:4px;font-weight:700;background:#dcfce7;color:#166534;', 'Done: 0');
    const skipBadge = el('span', 'padding:1px 6px;border-radius:4px;font-weight:700;background:#fef3c7;color:#92400e;', 'Skip: 0');
    badgeRow.appendChild(modeBadge);
    badgeRow.appendChild(countBadge);
    badgeRow.appendChild(skipBadge);
    card.appendChild(jobTitle);
    card.appendChild(jobSub);
    card.appendChild(badgeRow);
    body.appendChild(card);

    // Options row
    const optsRow = el('div', 'display:flex;flex-wrap:wrap;gap:8px;align-items:center;background:#fff;border:1px solid #cbd5e1;border-radius:6px;padding:5px 8px;font-size:10.5px;');
    const mkChk = (label, checked, onChg) => {
      const lbl = el('label', 'display:inline-flex;align-items:center;gap:4px;cursor:pointer;font-weight:600;');
      const inp = el('input', 'margin:0;cursor:pointer;');
      inp.type = 'checkbox';
      inp.checked = Boolean(checked);
      inp.addEventListener('change', () => onChg(inp.checked));
      lbl.appendChild(inp);
      lbl.appendChild(document.createTextNode(label));
      return { lbl, inp };
    };
    const verifyChk = mkChk('Pause Before Save', currentState.pauseBeforeSave, (v) => {
      currentState.pauseBeforeSave = v;
      send({ type: 'SET_PAUSE_BEFORE_SAVE', enabled: v });
    });
    const skipErrChk = mkChk('Auto-Skip Err', currentState.skipOnError !== false, (v) => {
      currentState.skipOnError = v;
      send({ type: 'SET_SKIP_ON_ERROR', enabled: v });
    });
    const pgiModeChk = mkChk('Also PGI', false, (v) => {
      send({ type: 'UPDATE_QUEUE_SETTINGS', patch: { actionMode: v ? 'pgi' : 'save' } });
    });
    optsRow.appendChild(verifyChk.lbl);
    optsRow.appendChild(skipErrChk.lbl);
    optsRow.appendChild(pgiModeChk.lbl);
    body.appendChild(optsRow);

    // Collapsible Vehicle Swap + Custom Fields Drawer
    const fieldsBox = el('div', 'display:none;flex-direction:column;gap:5px;background:#eef2ff;border:1px solid #a5b4fc;border-radius:6px;padding:7px 8px;');
    const vehRow = el('div', 'display:flex;align-items:center;gap:5px;');
    vehRow.appendChild(el('span', 'font-weight:700;font-size:10.5px;min-width:74px;', 'Swap Veh:'));
    const vehInp = el('input', 'flex:1;padding:3px 6px;border:1px solid #94a3b8;border-radius:4px;font-size:11px;font-weight:700;text-transform:uppercase;');
    vehInp.placeholder = 'e.g. RJ14GA9999 (blank = keep)';
    vehInp.addEventListener('change', () => {
      send({ type: 'UPDATE_QUEUE_SETTINGS', patch: { bulkVehicleNo: normVeh(vehInp.value) } });
      setStatus('Bulk Vehicle No updated.');
    });
    vehRow.appendChild(vehInp);
    fieldsBox.appendChild(vehRow);

    const customListWrap = el('div', 'display:flex;flex-direction:column;gap:4px;');
    fieldsBox.appendChild(customListWrap);

    const addFieldRow = el('div', 'display:flex;gap:4px;margin-top:2px;');
    const addLblInp = el('input', 'flex:1;padding:3px 5px;border:1px solid #94a3b8;border-radius:4px;font-size:10.5px;');
    addLblInp.placeholder = 'SAP Field Label (e.g. Gate Pass)';
    const addFieldBtn = makeBtn('+ Add Field', '#312e81', '#fff', () => {
      const lbl = cleanText(addLblInp.value);
      if (!lbl) return;
      const q = currentState.queue || { app: 'GaadiDispatch-Fiori-VL02N', version: '1.0.0', createdAt: new Date().toISOString(), actionMode: 'save', bulkVehicleNo: '', customFields: [], jobs: [] };
      const nextFields = Array.isArray(q.customFields) ? q.customFields.slice() : [];
      const id = 'custom_' + Date.now().toString(36);
      nextFields.push({
        id,
        label: lbl,
        labelPattern: lbl.replace(/[.*+?^\${}()|[\\]\\\\]/g, '\\\\$&'),
        value: '',
        enabled: true,
        uppercase: false,
      });
      addLblInp.value = '';
      send({ type: 'UPDATE_QUEUE_SETTINGS', patch: { customFields: nextFields } });
    });
    addFieldRow.appendChild(addLblInp);
    addFieldRow.appendChild(addFieldBtn);
    fieldsBox.appendChild(addFieldRow);
    body.appendChild(fieldsBox);

    // Manual 4-step row
    const stepRow = el('div', 'display:grid;grid-template-columns:repeat(4,1fr);gap:4px;');
    stepRow.appendChild(makeBtn('1. Open', '#fff', '#0f172a', () => dispatchAction('STEP_OPEN_OBD')));
    stepRow.appendChild(makeBtn('2. Custom', '#fff', '#0f172a', () => dispatchAction('STEP_OPEN_CUSTOM')));
    stepRow.appendChild(makeBtn('3. Fill', '#fff', '#0f172a', () => dispatchAction('STEP_FILL_AND_SAVE', { doSave: false })));
    stepRow.appendChild(makeBtn('4. Save', '#059669', '#fff', () => dispatchAction('STEP_FILL_AND_SAVE', { doSave: true })));
    body.appendChild(stepRow);

    // Calibration picker bar
    const calBar = el('div', 'display:flex;flex-wrap:wrap;gap:3px;');
    const mkPick = (lbl, key) => makeBtn(lbl, '#f1f5f9', '#334155', () => {
      pickMode = { key, label: lbl };
      setStatus('CLICK inside SAP screen on: ' + lbl);
    });
    calBar.appendChild(mkPick('Pick OBD', 'obdField'));
    calBar.appendChild(mkPick('Pick Hdr', 'headerBtn'));
    calBar.appendChild(mkPick('Pick Tab', 'customTab'));
    calBar.appendChild(mkPick('Pick Veh', 'vehicleField'));
    calBar.appendChild(mkPick('Pick Save', 'saveBtn'));
    calBar.appendChild(mkPick('Pick PGI', 'pgiBtn'));
    calBar.appendChild(makeBtn('Reset Cal', '#fee2e2', '#991b1b', () => {
      send({ type: 'RESET_CALIBRATION', host: HOST_KEY });
      setStatus('Calibration reset.');
    }));
    body.appendChild(calBar);

    // Log box + copy/clear
    const logBox = el('div', 'background:#fff;border:1px solid #cbd5e1;border-radius:6px;padding:5px 7px;max-height:110px;overflow-y:auto;font-size:10px;font-family:ui-monospace,monospace;display:flex;flex-direction:column;gap:2px;');
    body.appendChild(logBox);

    const footRow = el('div', 'display:flex;justify-content:space-between;align-items:center;gap:6px;');
    const copyLogBtn = makeBtn('Copy Report', '#e2e8f0', '#0f172a', async () => {
      const done = Array.isArray(currentState.doneLog) ? currentState.doneLog : [];
      const skip = Array.isArray(currentState.skippedLog) ? currentState.skippedLog : [];
      const txt = [
        '=== VL02N DONE (' + done.length + ') ===',
        ...done.map((d) => d.obdNo + ' | ' + d.status + ' | ' + (d.summary || '')),
        '=== VL02N SKIPPED (' + skip.length + ') ===',
        ...skip.map((s) => s.obdNo + ' | ' + s.reason),
      ].join('\\n');
      try { await navigator.clipboard.writeText(txt); setStatus('Copied report to clipboard!'); } catch (e) {}
    });
    const clearLogsBtn = makeBtn('Clear Logs', '#fff', '#64748b', () => send({ type: 'CLEAR_LOGS' }));
    const prevNext = el('div', 'display:flex;gap:3px;');
    prevNext.appendChild(makeBtn('◀', '#fff', '#0f172a', () => {
      const next = Math.max(0, Number(currentState.cursor || 0) - 1);
      send({ type: 'SET_CURSOR', cursor: next });
    }));
    prevNext.appendChild(makeBtn('▶', '#fff', '#0f172a', () => {
      const jobs = getJobs();
      const next = Math.min(Math.max(0, jobs.length - 1), Number(currentState.cursor || 0) + 1);
      send({ type: 'SET_CURSOR', cursor: next });
    }));
    footRow.appendChild(copyLogBtn);
    footRow.appendChild(clearLogsBtn);
    footRow.appendChild(prevNext);
    body.appendChild(footRow);

    const statusBar = el('div', 'background:#0f172a;color:#e2e8f0;padding:5px 8px;border-radius:5px;font-size:10.5px;font-weight:600;line-height:1.3;', lastStatusMsg);
    body.appendChild(statusBar);

    hudEl.appendChild(body);
    document.body.appendChild(hudEl);

    ui = {
      runBtn,
      jobTitle,
      jobSub,
      modeBadge,
      countBadge,
      skipBadge,
      verifyChk,
      skipErrChk,
      pgiModeChk,
      fieldsBox,
      vehInp,
      customListWrap,
      logBox,
      statusBar,
    };
  }

  function renderCustomFieldRows() {
    if (!ui || !ui.customListWrap) return;
    while (ui.customListWrap.firstChild) ui.customListWrap.removeChild(ui.customListWrap.firstChild);
    const q = currentState.queue;
    const rules = q && Array.isArray(q.customFields) ? q.customFields : [];
    for (let i = 0; i < rules.length; i++) {
      const r = rules[i];
      if (!r) continue;
      const row = el('div', 'display:flex;align-items:center;gap:4px;');
      const chk = el('input', 'margin:0;cursor:pointer;');
      chk.type = 'checkbox';
      chk.checked = Boolean(r.enabled);
      chk.addEventListener('change', () => {
        const next = rules.map((x, idx) => (idx === i ? Object.assign({}, x, { enabled: chk.checked }) : x));
        send({ type: 'UPDATE_QUEUE_SETTINGS', patch: { customFields: next } });
      });
      const lbl = el('span', 'font-size:10px;font-weight:700;min-width:68px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;', r.label);
      const valInp = el('input', 'flex:1;padding:2px 5px;border:1px solid #94a3b8;border-radius:4px;font-size:10.5px;min-width:70px;');
      valInp.value = r.value || '';
      valInp.placeholder = 'Value...';
      valInp.addEventListener('change', () => {
        const next = rules.map((x, idx) => (idx === i ? Object.assign({}, x, { value: valInp.value.trim(), enabled: Boolean(valInp.value.trim()) || x.enabled }) : x));
        send({ type: 'UPDATE_QUEUE_SETTINGS', patch: { customFields: next } });
      });
      const pickBtn = makeBtn('Pick', '#fff', '#4338ca', () => {
        pickMode = { key: 'custom_' + r.id, label: r.label };
        setStatus('CLICK inside SAP Custom Tab on input for: ' + r.label);
      });
      pickBtn.style.padding = '2px 5px';
      row.appendChild(chk);
      row.appendChild(lbl);
      row.appendChild(valInp);
      row.appendChild(pickBtn);
      ui.customListWrap.appendChild(row);
    }
  }

  function syncHud() {
    if (!IS_TOP) return;
    if (!hudEl && currentState.hudOpen) buildHud();
    if (!hudEl || !ui) return;
    hudEl.style.display = currentState.hudOpen ? 'flex' : 'none';
    if (!currentState.hudOpen) return;

    const ar = currentState.autoRun || {};
    ui.runBtn.textContent = ar.running ? '⏸ PAUSE' : '▶ RUN AUTO';
    ui.runBtn.style.background = ar.running ? '#dc2626' : '#059669';

    const active = getActiveJob();
    const q = currentState.queue || {};
    if (active) {
      const plan = resolveJobUpdates(active.job);
      ui.jobTitle.textContent = '#' + (active.idx + 1) + '/' + active.total + ' · OBD ' + active.job.obdNo + (active.job.demandId ? (' (' + active.job.demandId + ')') : '');
      const parts = [];
      if (plan.targetVeh) {
        parts.push('Veh: ' + (active.job.oldVehicleNo || '?') + ' → ' + plan.targetVeh);
      }
      plan.fieldValues.forEach((fv) => parts.push(fv.rule.label + ': ' + fv.value));
      ui.jobSub.textContent = parts.length > 0 ? parts.join(' · ') : 'Koi change set nahi hai — Fields kholkar value bharein';
      ui.modeBadge.textContent = plan.actionMode === 'pgi' ? 'UPDATE + PGI' : 'SAVE ONLY';
      ui.modeBadge.style.background = plan.actionMode === 'pgi' ? '#ffedd5' : '#e0e7ff';
      ui.modeBadge.style.color = plan.actionMode === 'pgi' ? '#9a3412' : '#312e81';
    } else {
      ui.jobTitle.textContent = 'No VL02N Queue Loaded';
      ui.jobSub.textContent = 'GaadiDispatch -> VL02N Bot tab me OBDs bhejein ya "Pull Q" dabayein.';
    }

    const done = Array.isArray(currentState.doneLog) ? currentState.doneLog : [];
    const skip = Array.isArray(currentState.skippedLog) ? currentState.skippedLog : [];
    ui.countBadge.textContent = 'Done: ' + done.length;
    ui.skipBadge.textContent = 'Skip: ' + skip.length;
    ui.verifyChk.inp.checked = Boolean(currentState.pauseBeforeSave);
    ui.skipErrChk.inp.checked = currentState.skipOnError !== false;
    ui.pgiModeChk.inp.checked = q.actionMode === 'pgi';

    ui.fieldsBox.style.display = customDrawerOpen ? 'flex' : 'none';
    if (customDrawerOpen) {
      if (document.activeElement !== ui.vehInp) ui.vehInp.value = q.bulkVehicleNo || '';
      renderCustomFieldRows();
    }

    while (ui.logBox.firstChild) ui.logBox.removeChild(ui.logBox.firstChild);
    const items = [];
    for (let i = 0; i < Math.min(8, done.length); i++) {
      const d = done[i];
      items.push({ txt: '✓ ' + d.obdNo + ' (' + d.status + ') ' + (d.summary || ''), color: '#166534' });
    }
    for (let i = 0; i < Math.min(5, skip.length); i++) {
      const s = skip[i];
      items.push({ txt: '⚠ ' + s.obdNo + ' SKIP: ' + s.reason, color: '#b45309' });
    }
    if (items.length === 0) {
      ui.logBox.appendChild(el('div', 'color:#64748b;', 'Abhi tak koi VL02N update log nahi hai.'));
    } else {
      items.forEach((it) => ui.logBox.appendChild(el('div', 'color:' + it.color + ';white-space:nowrap;overflow:hidden;text-overflow:ellipsis;', it.txt)));
    }
  }

  /* ---- PICK CALIBRATION LISTENER (ALL FRAMES) ---- */
  document.addEventListener('click', (e) => {
    if (!pickMode) return;
    if (hudEl && hudEl.contains(e.target)) return;
    e.preventDefault();
    e.stopPropagation();
    const pm = pickMode;
    pickMode = null;
    const target = (pm.key === 'headerBtn' || pm.key === 'customTab' || pm.key === 'saveBtn' || pm.key === 'pgiBtn')
      ? closestClickable(e.target)
      : e.target;
    const sel = buildUniqueSelector(target);
    if (sel) {
      const fields = {};
      fields[pm.key] = sel;
      flashEl(target, '#059669');
      send({ type: 'SAVE_CALIBRATION', host: HOST_KEY, fields }).then(() => {
        postToTop('ACTION_RESULT', { ok: true, msg: 'Saved selector for ' + pm.label + '!' });
      });
    }
  }, true);

  /* ---- KEYBOARD SHORTCUTS ---- */
  document.addEventListener('keydown', (e) => {
    if (e.altKey && e.shiftKey && (e.key === 'V' || e.key === 'v' || e.code === 'KeyV')) {
      e.preventDefault();
      if (IS_TOP) send({ type: 'TOGGLE_HUD', open: !currentState.hudOpen });
      else window.top.postMessage({ source: 'GD_VL02N_BOT', action: 'TOGGLE_HUD_KEY' }, '*');
    } else if (e.key === 'Escape') {
      if (pickMode) {
        pickMode = null;
        setStatus('Pick cancelled.');
      } else if (IS_TOP && currentState.autoRun && currentState.autoRun.running) {
        stopAutoRun('Stopped by Esc.');
      }
    }
  }, true);

  /* ---- APP BRIDGE + MESSAGE HANDLERS ---- */
  function publishLiveStatusToApp(st) {
    if (!IS_TOP || IS_SAP_PAGE || !st) return;
    try {
      localStorage.setItem('gd_vl02n_bot_live_status_v1', JSON.stringify(st));
      window.postMessage({ source: 'GD_VL02N_LIVE_STATUS', status: st }, '*');
    } catch (e) {}
  }

  function trySyncQueueFromAppLocal() {
    if (!IS_TOP || IS_SAP_PAGE) return;
    try {
      const raw = localStorage.getItem('gd_vl02n_latest_queue');
      if (!raw) return;
      const parsed = JSON.parse(raw);
      if (parsed && parsed.queue && parsed.queue.app === 'GaadiDispatch-Fiori-VL02N' && Array.isArray(parsed.queue.jobs) && parsed.queue.jobs.length > 0) {
        send({ type: 'SET_QUEUE', payload: parsed.queue, autoOpenSap: false });
      }
    } catch (e) {}
  }

  window.addEventListener('message', (ev) => {
    const d = ev.data;
    if (!d) return;
    if (d.source === 'GD_VL02N_APP_QUEUE' && ev.source === window) {
      if (d.action === 'LOAD_QUEUE' && d.queue && d.queue.app === 'GaadiDispatch-Fiori-VL02N') {
        send({ type: 'SET_QUEUE', payload: d.queue, autoOpenSap: true });
      } else if (d.action === 'CLEAR_QUEUE') {
        send({ type: 'CLEAR_ALL' });
      }
      return;
    }
    if (d.source === 'GD_VL02N_BOT' && d.action === 'TOGGLE_HUD_KEY' && IS_TOP) {
      send({ type: 'TOGGLE_HUD', open: !currentState.hudOpen });
    }
  });

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    if (!msg || !msg.type) return false;
    if (msg.type === 'READ_APP_LOCAL_VL02N_QUEUE') {
      if (!IS_TOP || IS_SAP_PAGE) return false;
      try {
        const raw = localStorage.getItem('gd_vl02n_latest_queue');
        if (raw) {
          const p = JSON.parse(raw);
          if (p && p.queue && Array.isArray(p.queue.jobs) && p.queue.jobs.length > 0) {
            sendResponse({ ok: true, queue: p.queue, ts: Number(p.ts || 0) });
            return false;
          }
        }
      } catch (e) {}
      sendResponse({ ok: false });
      return false;
    }
    if (msg.type === 'HUD_VISIBILITY' && IS_TOP) {
      currentState.hudOpen = Boolean(msg.open);
      syncHud();
    } else if (msg.type === 'STATE_UPDATED') {
      void refreshState();
    } else if (msg.type === 'FORCE_STOP' && IS_TOP) {
      stopAutoRun(msg.reason || 'Stopped.');
    } else if (msg.type === 'PUSH_VL02N_LIVE_STATUS' && IS_TOP) {
      publishLiveStatusToApp(msg.status);
    } else if (msg.type === 'FRAME_EXEC' && msg.payload) {
      void handleFrameAction(msg.payload.action, msg.payload);
    } else if (msg.type === 'TOP_REPORT' && IS_TOP && msg.payload) {
      handleTopReport(msg.payload);
    }
    return false;
  });

  async function refreshState() {
    const st = await send({ type: 'GET_STATE' });
    if (st && typeof st === 'object') {
      currentState = Object.assign({}, currentState, st);
      if (IS_TOP) {
        syncHud();
        if (currentState.autoRun && currentState.autoRun.running) {
          ensureAutoTimer();
        }
      }
    }
  }

  void refreshState();
  trySyncQueueFromAppLocal();
})();
`;

const EXT_VL02N_README_TXT = `GAADIDISPATCH — EDGE & CHROME SAP FIORI VL02N BULK EDIT & VEHICLE SWAP BOT v1.0
=============================================================================

USE CASES:
1. Bulk Vehicle Swap: 5, 10, ya 50 OBDs me ek saath Naya Vehicle No Out update & Save/PGI.
2. Driver Mobile & Custom Tab Fields: Driver Mobile, Driver Name, Transporter, LR No ya future me koi bhi extra Custom Tab field auto-fill karein.
3. One-Click "Pick" Calibration: Agar future me SAP me koi naya Custom Tab input add hota hai to HUD me "⚙ Fields" -> "Pick" dabakar turant bot ko sikha sakte hain.

INSTALL (EK HI BAAR):
1. ZIP extract karein -> edge://extensions (ya chrome://extensions).
2. Developer mode ON -> "Load unpacked" -> extract kiya hua folder select karein.

HOW TO USE:
1. GaadiDispatch me "VL01N / Print Bots" -> "5. VL02N Bulk Edit" tab kholein.
2. Punched OBDs select karein (ya list paste karein), Naya Vehicle No aur Driver Mobile / Custom Fields bharein -> "Send Queue to VL02N Bot" dabayein.
3. SAP Fiori me VL02N (Change Outbound Delivery) open karein -> Alt+Shift+V dabakar Bot HUD kholein -> ▶ RUN AUTO!

SHORTCUT KEYS:
  Alt + Shift + V  -> VL02N Bot HUD Open / Close
  Alt + Shift + U / Esc -> Immediate Auto-Run Stop
`;

export type Vl02nBotVersionId = '1.0';

export interface Vl02nBotVersionMeta {
  id: Vl02nBotVersionId;
  semver: string;
  label: string;
  tag: string;
  note: string;
  fileName: string;
}

export const VL02N_BOT_VERSIONS: readonly Vl02nBotVersionMeta[] = [
  {
    id: '1.0',
    semver: '1.0.0',
    label: 'v1.0',
    tag: 'Latest',
    note: 'Bulk Vehicle Swap + Driver Mobile & Custom Tab fields + Pick Calibration',
    fileName: 'GaadiDispatch_Fiori_VL02N_Bulk_Edit_Bot_v1_0.zip',
  },
];

export function buildFioriVl02nExtensionFiles(_version: Vl02nBotVersionId = '1.0'): {
  fileName: string;
  files: Array<{ path: string; data: string | Uint8Array }>;
} {
  return {
    fileName: 'GaadiDispatch_Fiori_VL02N_Bulk_Edit_Bot_v1_0.zip',
    files: [
      { path: 'manifest.json', data: EXT_VL02N_MANIFEST_JSON },
      { path: 'background.js', data: EXT_VL02N_BACKGROUND_JS },
      { path: 'popup.html', data: EXT_VL02N_POPUP_HTML },
      { path: 'popup.css', data: EXT_VL02N_POPUP_CSS },
      { path: 'popup.js', data: EXT_VL02N_POPUP_JS },
      { path: 'content.js', data: EXT_VL02N_CONTENT_JS },
      { path: 'icon.png', data: base64ToUint8ArrayVl02n(EXT_VL02N_ICON_B64) },
      { path: 'README_SETUP.txt', data: EXT_VL02N_README_TXT },
    ],
  };
}

export async function downloadFioriVl02nExtensionZip(
  version: Vl02nBotVersionId = '1.0'
): Promise<string> {
  const { fileName, files } = buildFioriVl02nExtensionFiles(version);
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
