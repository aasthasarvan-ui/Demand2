import {
  doc,
  onSnapshot,
  Timestamp,
  Unsubscribe,
} from 'firebase/firestore';
import {
  auth,
  db,
  FIREBASE_DATABASE_ID,
  FIREBASE_PROJECT_ID,
  handleFirestoreError,
  isFirestoreInternalAssertionError,
  isQuotaExceededFirestoreError,
  OperationType,
} from '../firebase';
import { isCloudWritePaused, pauseCloudWritesOnQuotaAsync } from './cloudSync';
import { isAndroidMobileRuntime } from './watchFolderSync';
import type { Vl01nBotLiveStatus } from '../components/LiveBotStatusStrip';

export type BotRemoteAction =
  | ''
  | 'RUN_AUTO'
  | 'STOP_AUTO'
  | 'SYNC_QUEUE'
  | 'STEP_PREV'
  | 'STEP_NEXT'
  | 'STEP_ACTION'
  | 'SET_SPEED'
  | 'OPEN_SAP_APP'
  | 'PING_PC';

export interface WorkspaceBotRelayState {
  relayId: 'vl01n';
  workspaceId: string;
  commandSeq: number;
  commandId: string;
  commandAction: BotRemoteAction;
  commandArg: string;
  commandByUid: string;
  commandByName: string;
  commandAtMs: number;
  ackCommandSeq: number;
  ackNote: string;
  pcDeviceLabel: string;
  pcOnlineAtMs: number;
  sapTabOpen: boolean;
  botRunning: boolean;
  botPhase: string;
  vehicleNo: string;
  demandId: string;
  salesOrder: string;
  partyName: string;
  orderProgress: string;
  truckProgress: string;
  obdCount: number;
  lastObdNo: string;
  tallySummary: string;
  statusMsg: string;
  updatedBy: string;
  updatedAtMs: number;
}

const RELAY_DOC_ID = 'vl01n';
const PC_RECEIVER_PREF_KEY = 'gd_pc_remote_receiver_enabled_v1';
const ALLOWED_ACTIONS = new Set<BotRemoteAction>([
  '',
  'RUN_AUTO',
  'STOP_AUTO',
  'SYNC_QUEUE',
  'STEP_PREV',
  'STEP_NEXT',
  'STEP_ACTION',
  'SET_SPEED',
  'OPEN_SAP_APP',
  'PING_PC',
]);

function clampStr(val: unknown, maxLen: number): string {
  return String(val ?? '').trim().slice(0, maxLen);
}

function clampInt(val: unknown, min: number, max: number): number {
  const n = Math.floor(Number(val) || 0);
  if (!Number.isFinite(n)) return min;
  return Math.max(min, Math.min(max, n));
}

function clampAction(val: unknown): BotRemoteAction {
  const s = String(val ?? '').trim() as BotRemoteAction;
  return ALLOWED_ACTIONS.has(s) ? s : '';
}

function tsToMs(ts: unknown): number {
  if (ts instanceof Timestamp) return ts.toMillis();
  if (typeof ts === 'string') {
    const parsed = Date.parse(ts);
    return Number.isFinite(parsed) ? parsed : 0;
  }
  if (typeof ts === 'object' && ts !== null && 'toMillis' in ts) {
    try {
      return Number((ts as { toMillis: () => number }).toMillis()) || 0;
    } catch {
      return 0;
    }
  }
  return 0;
}

export function detectLocalPcDeviceLabel(): string {
  if (typeof navigator === 'undefined') return 'Office PC';
  if (isAndroidMobileRuntime()) return 'Android Phone';
  const ua = navigator.userAgent || '';
  const browser = /Edg\//i.test(ua)
    ? 'Edge'
    : /Chrome\//i.test(ua)
    ? 'Chrome'
    : /Firefox\//i.test(ua)
    ? 'Firefox'
    : 'Browser';
  const isElectron = Boolean((window as unknown as { electronAPI?: unknown }).electronAPI);
  return clampStr(isElectron ? `Office PC · Desktop App` : `Office PC · ${browser}`, 80);
}

export function loadPcRemoteReceiverEnabled(): boolean {
  if (typeof window === 'undefined') return false;
  if (isAndroidMobileRuntime()) return false;
  try {
    const raw = window.localStorage.getItem(PC_RECEIVER_PREF_KEY);
    if (raw === '0') return false;
    if (raw === '1') return true;
  } catch {
    // ignore storage errors
  }
  return true;
}

export function savePcRemoteReceiverEnabled(enabled: boolean): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(PC_RECEIVER_PREF_KEY, enabled ? '1' : '0');
  } catch {
    // ignore storage errors
  }
}

export function buildEmptyRelayState(workspaceId: string, updatedBy: string): WorkspaceBotRelayState {
  return {
    relayId: 'vl01n',
    workspaceId: clampStr(workspaceId, 128),
    commandSeq: 0,
    commandId: '',
    commandAction: '',
    commandArg: '',
    commandByUid: '',
    commandByName: '',
    commandAtMs: 0,
    ackCommandSeq: 0,
    ackNote: '',
    pcDeviceLabel: '',
    pcOnlineAtMs: 0,
    sapTabOpen: false,
    botRunning: false,
    botPhase: 'IDLE',
    vehicleNo: '',
    demandId: '',
    salesOrder: '',
    partyName: '',
    orderProgress: '',
    truckProgress: '',
    obdCount: 0,
    lastObdNo: '',
    tallySummary: '',
    statusMsg: '',
    updatedBy: clampStr(updatedBy, 128),
    updatedAtMs: 0,
  };
}

function parseRelayDoc(workspaceId: string, raw: Record<string, unknown>): WorkspaceBotRelayState {
  return {
    relayId: 'vl01n',
    workspaceId: clampStr(raw.workspaceId || workspaceId, 128),
    commandSeq: clampInt(raw.commandSeq, 0, 10_000_000),
    commandId: clampStr(raw.commandId, 64),
    commandAction: clampAction(raw.commandAction),
    commandArg: clampStr(raw.commandArg, 80),
    commandByUid: clampStr(raw.commandByUid, 128),
    commandByName: clampStr(raw.commandByName, 80),
    commandAtMs: clampInt(raw.commandAtMs, 0, 9_999_999_999_999),
    ackCommandSeq: clampInt(raw.ackCommandSeq, 0, 10_000_000),
    ackNote: clampStr(raw.ackNote, 160),
    pcDeviceLabel: clampStr(raw.pcDeviceLabel, 80),
    pcOnlineAtMs: clampInt(raw.pcOnlineAtMs, 0, 9_999_999_999_999),
    sapTabOpen: Boolean(raw.sapTabOpen),
    botRunning: Boolean(raw.botRunning),
    botPhase: clampStr(raw.botPhase || 'IDLE', 40),
    vehicleNo: clampStr(raw.vehicleNo, 32),
    demandId: clampStr(raw.demandId, 32),
    salesOrder: clampStr(raw.salesOrder, 32),
    partyName: clampStr(raw.partyName, 80),
    orderProgress: clampStr(raw.orderProgress, 32),
    truckProgress: clampStr(raw.truckProgress, 32),
    obdCount: clampInt(raw.obdCount, 0, 10_000),
    lastObdNo: clampStr(raw.lastObdNo, 32),
    tallySummary: clampStr(raw.tallySummary, 64),
    statusMsg: clampStr(raw.statusMsg, 200),
    updatedBy: clampStr(raw.updatedBy, 128),
    updatedAtMs: tsToMs(raw.updatedAt),
  };
}

// ---------- Firestore REST Transport (Zero SDK Watch/Cache Assertion Risk) ----------

type RestFieldValue =
  | { stringValue: string }
  | { integerValue: string }
  | { booleanValue: boolean }
  | { timestampValue: string };

function decodeRestFields(fields: Record<string, RestFieldValue> | undefined): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  if (!fields || typeof fields !== 'object') return out;
  for (const [key, val] of Object.entries(fields)) {
    if (!val || typeof val !== 'object') continue;
    if ('stringValue' in val) out[key] = val.stringValue;
    else if ('integerValue' in val) out[key] = Number(val.integerValue) || 0;
    else if ('booleanValue' in val) out[key] = Boolean(val.booleanValue);
    else if ('timestampValue' in val) out[key] = val.timestampValue;
  }
  return out;
}

function encodeRestFieldValue(val: unknown): RestFieldValue {
  if (typeof val === 'boolean') return { booleanValue: val };
  if (typeof val === 'number') return { integerValue: String(Math.trunc(Number.isFinite(val) ? val : 0)) };
  return { stringValue: String(val ?? '') };
}

function buildRestFields(obj: Record<string, unknown>): Record<string, RestFieldValue> {
  const fields: Record<string, RestFieldValue> = {};
  for (const [key, val] of Object.entries(obj)) {
    if (val === undefined) continue;
    fields[key] = encodeRestFieldValue(val);
  }
  return fields;
}

function getRelayDocResourceName(workspaceId: string): string {
  return `projects/${FIREBASE_PROJECT_ID}/databases/${FIREBASE_DATABASE_ID}/documents/workspaces/${workspaceId}/botRelay/${RELAY_DOC_ID}`;
}

function getFirestoreRestDocUrl(workspaceId: string): string {
  return `https://firestore.googleapis.com/v1/${getRelayDocResourceName(workspaceId)}`;
}

function getFirestoreRestCommitUrl(): string {
  return `https://firestore.googleapis.com/v1/projects/${encodeURIComponent(
    FIREBASE_PROJECT_ID
  )}/databases/${encodeURIComponent(FIREBASE_DATABASE_ID)}/documents:commit`;
}

async function getActiveIdToken(): Promise<string> {
  const user = auth.currentUser;
  if (!user) throw new Error('Cloud Login required.');
  return user.getIdToken();
}

async function restGetRelayDoc(workspaceId: string): Promise<WorkspaceBotRelayState | null> {
  const token = await getActiveIdToken();
  const res = await fetch(getFirestoreRestDocUrl(workspaceId), {
    method: 'GET',
    cache: 'no-store',
    headers: {
      Authorization: `Bearer ${token}`,
    },
  });
  if (res.status === 404) return null;
  if (!res.ok) {
    const text = await res.text().catch(() => '');
    const lower = text.toLowerCase();
    if (res.status === 429 || lower.includes('resource_exhausted') || lower.includes('quota')) {
      await pauseCloudWritesOnQuotaAsync();
      throw new Error('Cloud daily quota reached.');
    }
    if (res.status === 403 || lower.includes('permission')) {
      handleFirestoreError(new Error(text || `HTTP ${res.status}`), OperationType.GET, `workspaces/${workspaceId}/botRelay/${RELAY_DOC_ID}`);
    }
    throw new Error(`Cloud Relay read failed (HTTP ${res.status}).`);
  }
  const json = (await res.json()) as { fields?: Record<string, RestFieldValue> };
  return parseRelayDoc(workspaceId, decodeRestFields(json.fields));
}

async function restCommitRelayCreate(
  workspaceId: string,
  allFields: Record<string, unknown>
): Promise<boolean> {
  const token = await getActiveIdToken();
  const docName = getRelayDocResourceName(workspaceId);
  const res = await fetch(getFirestoreRestCommitUrl(), {
    method: 'POST',
    cache: 'no-store',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      writes: [
        {
          currentDocument: { exists: false },
          update: {
            name: docName,
            fields: buildRestFields(allFields),
          },
          updateTransforms: [
            { fieldPath: 'createdAt', setToServerValue: 'REQUEST_TIME' },
            { fieldPath: 'updatedAt', setToServerValue: 'REQUEST_TIME' },
          ],
        },
      ],
    }),
  });
  if (res.status === 409 || res.status === 400) {
    const text = await res.text().catch(() => '');
    if (text.toLowerCase().includes('already exists') || text.toLowerCase().includes('failed_precondition')) {
      return false;
    }
    throw new Error(text || `Relay create failed (HTTP ${res.status}).`);
  }
  if (!res.ok) {
    const text = await res.text().catch(() => '');
    const lower = text.toLowerCase();
    if (res.status === 429 || lower.includes('resource_exhausted') || lower.includes('quota')) {
      await pauseCloudWritesOnQuotaAsync();
      throw new Error('Cloud daily write quota pause active hai.');
    }
    if (res.status === 403 || lower.includes('permission')) {
      handleFirestoreError(
        new Error(text || `HTTP ${res.status}`),
        OperationType.CREATE,
        `workspaces/${workspaceId}/botRelay/${RELAY_DOC_ID}`
      );
    }
    throw new Error(`Cloud Relay create failed (HTTP ${res.status}).`);
  }
  return true;
}

async function restCommitRelayPatch(
  workspaceId: string,
  patchFields: Record<string, unknown>
): Promise<boolean> {
  const token = await getActiveIdToken();
  const docName = getRelayDocResourceName(workspaceId);
  const fieldPaths = Object.keys(patchFields);
  const res = await fetch(getFirestoreRestCommitUrl(), {
    method: 'POST',
    cache: 'no-store',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      writes: [
        {
          currentDocument: { exists: true },
          update: {
            name: docName,
            fields: buildRestFields(patchFields),
          },
          updateMask: { fieldPaths },
          updateTransforms: [
            { fieldPath: 'updatedAt', setToServerValue: 'REQUEST_TIME' },
          ],
        },
      ],
    }),
  });
  if (res.status === 404 || res.status === 400) {
    const text = await res.text().catch(() => '');
    const lower = text.toLowerCase();
    if (lower.includes('no entity to update') || lower.includes('not_found') || lower.includes('failed_precondition')) {
      return false;
    }
    throw new Error(text || `Relay update failed (HTTP ${res.status}).`);
  }
  if (!res.ok) {
    const text = await res.text().catch(() => '');
    const lower = text.toLowerCase();
    if (res.status === 429 || lower.includes('resource_exhausted') || lower.includes('quota')) {
      await pauseCloudWritesOnQuotaAsync();
      throw new Error('Cloud daily write quota pause active hai.');
    }
    if (res.status === 403 || lower.includes('permission')) {
      handleFirestoreError(
        new Error(text || `HTTP ${res.status}`),
        OperationType.UPDATE,
        `workspaces/${workspaceId}/botRelay/${RELAY_DOC_ID}`
      );
    }
    throw new Error(`Cloud Relay update failed (HTTP ${res.status}).`);
  }
  return true;
}

// ---------- Public Relay API ----------

export function subscribeToBotRemoteRelay(
  workspaceId: string,
  onState: (state: WorkspaceBotRelayState | null) => void,
  onError?: (err: unknown) => void
): Unsubscribe {
  const path = `workspaces/${workspaceId}/botRelay/${RELAY_DOC_ID}`;
  const ref = doc(db, 'workspaces', workspaceId, 'botRelay', RELAY_DOC_ID);
  return onSnapshot(
    ref,
    (snap) => {
      if (!snap.exists()) {
        onState(null);
        return;
      }
      const data = snap.data() as Record<string, unknown>;
      onState(parseRelayDoc(workspaceId, data));
    },
    (err) => {
      if (isQuotaExceededFirestoreError(err)) {
        void pauseCloudWritesOnQuotaAsync();
      }
      if (isFirestoreInternalAssertionError(err)) {
        // SDK watch stream hit internal assertion; REST fallback handles live updates cleanly
        return;
      }
      const msg = err instanceof Error ? err.message : String(err);
      if (msg.toLowerCase().includes('permission')) {
        try {
          handleFirestoreError(err, OperationType.GET, path);
        } catch (wrapped) {
          onError?.(wrapped);
        }
        return;
      }
      onError?.(err);
    }
  );
}

export async function fetchBotRemoteRelayOnce(
  workspaceId: string
): Promise<WorkspaceBotRelayState | null> {
  if (!workspaceId) return null;
  return restGetRelayDoc(workspaceId);
}

export async function sendRemoteBotCommand(params: {
  workspaceId: string;
  uid: string;
  userName: string;
  action: Exclude<BotRemoteAction, ''>;
  arg?: string;
  currentRelay: WorkspaceBotRelayState | null;
}): Promise<number> {
  const { workspaceId, uid, userName, action, arg = '', currentRelay } = params;
  if (!workspaceId || !uid) {
    throw new Error('Cloud Workspace se connected nahi hain.');
  }
  if (isCloudWritePaused()) {
    throw new Error('Cloud daily write quota pause active hai.');
  }
  const nowMs = Date.now();
  const cmdId = clampStr(`cmd_${nowMs}_${Math.random().toString(36).slice(2, 6)}`, 64);

  let existingSnap = currentRelay;
  if (!existingSnap) {
    existingSnap = await restGetRelayDoc(workspaceId);
  }

  if (!existingSnap) {
    const nextSeq = 1;
    const base = buildEmptyRelayState(workspaceId, uid);
    const created = await restCommitRelayCreate(workspaceId, {
      relayId: 'vl01n',
      workspaceId: clampStr(workspaceId, 128),
      commandSeq: nextSeq,
      commandId: cmdId,
      commandAction: clampAction(action),
      commandArg: clampStr(arg, 80),
      commandByUid: clampStr(uid, 128),
      commandByName: clampStr(userName || 'Mobile', 80),
      commandAtMs: clampInt(nowMs, 0, 9_999_999_999_999),
      ackCommandSeq: base.ackCommandSeq,
      ackNote: '',
      pcDeviceLabel: base.pcDeviceLabel,
      pcOnlineAtMs: base.pcOnlineAtMs,
      sapTabOpen: base.sapTabOpen,
      botRunning: base.botRunning,
      botPhase: base.botPhase,
      vehicleNo: base.vehicleNo,
      demandId: base.demandId,
      salesOrder: base.salesOrder,
      partyName: base.partyName,
      orderProgress: base.orderProgress,
      truckProgress: base.truckProgress,
      obdCount: base.obdCount,
      lastObdNo: base.lastObdNo,
      tallySummary: base.tallySummary,
      statusMsg: base.statusMsg,
      updatedBy: clampStr(uid, 128),
    });
    if (created) return nextSeq;
    // Raced with another create — re-read latest seq and patch cleanly
    existingSnap = await restGetRelayDoc(workspaceId);
  }

  const nextSeq = clampInt((existingSnap?.commandSeq || 0) + 1, 1, 10_000_000);
  const patched = await restCommitRelayPatch(workspaceId, {
    commandSeq: nextSeq,
    commandId: cmdId,
    commandAction: clampAction(action),
    commandArg: clampStr(arg, 80),
    commandByUid: clampStr(uid, 128),
    commandByName: clampStr(userName || 'Mobile', 80),
    commandAtMs: clampInt(nowMs, 0, 9_999_999_999_999),
    updatedBy: clampStr(uid, 128),
  });
  if (!patched) {
    // Document was deleted between read and patch; recreate cleanly
    const base = buildEmptyRelayState(workspaceId, uid);
    await restCommitRelayCreate(workspaceId, {
      relayId: 'vl01n',
      workspaceId: clampStr(workspaceId, 128),
      commandSeq: nextSeq,
      commandId: cmdId,
      commandAction: clampAction(action),
      commandArg: clampStr(arg, 80),
      commandByUid: clampStr(uid, 128),
      commandByName: clampStr(userName || 'Mobile', 80),
      commandAtMs: clampInt(nowMs, 0, 9_999_999_999_999),
      ackCommandSeq: base.ackCommandSeq,
      ackNote: '',
      pcDeviceLabel: base.pcDeviceLabel,
      pcOnlineAtMs: base.pcOnlineAtMs,
      sapTabOpen: base.sapTabOpen,
      botRunning: base.botRunning,
      botPhase: base.botPhase,
      vehicleNo: base.vehicleNo,
      demandId: base.demandId,
      salesOrder: base.salesOrder,
      partyName: base.partyName,
      orderProgress: base.orderProgress,
      truckProgress: base.truckProgress,
      obdCount: base.obdCount,
      lastObdNo: base.lastObdNo,
      tallySummary: base.tallySummary,
      statusMsg: base.statusMsg,
      updatedBy: clampStr(uid, 128),
    });
  }
  return nextSeq;
}

export function formatVl01nStatusForRelay(st: Vl01nBotLiveStatus | null): {
  sapTabOpen: boolean;
  botRunning: boolean;
  botPhase: string;
  vehicleNo: string;
  demandId: string;
  salesOrder: string;
  partyName: string;
  orderProgress: string;
  truckProgress: string;
  obdCount: number;
  lastObdNo: string;
  tallySummary: string;
  statusMsg: string;
} {
  if (!st) {
    return {
      sapTabOpen: false,
      botRunning: false,
      botPhase: 'IDLE',
      vehicleNo: '',
      demandId: '',
      salesOrder: '',
      partyName: '',
      orderProgress: '',
      truckProgress: '',
      obdCount: 0,
      lastObdNo: '',
      tallySummary: '',
      statusMsg: '',
    };
  }
  const tally = st.tally;
  const tallySummary =
    tally && tally.demandQty > 0
      ? `${Math.round(tally.punchedQty * 100) / 100}/${Math.round(tally.demandQty * 100) / 100} CS${
          tally.shortQty > 0 ? ` (Bal ${Math.round(tally.shortQty * 100) / 100})` : ' OK'
        }`
      : '';
  return {
    sapTabOpen: Boolean(st.sapTabOpen || st.running),
    botRunning: Boolean(st.running),
    botPhase: clampStr(st.phase || 'IDLE', 40),
    vehicleNo: clampStr(st.vehicleNo, 32),
    demandId: clampStr(st.demandId, 32),
    salesOrder: clampStr(st.salesOrder, 32),
    partyName: clampStr(st.partyName, 80),
    orderProgress:
      (st.truckOrders || 0) > 0
        ? clampStr(`${st.orderIndex || 0}/${st.truckOrders}`, 32)
        : '',
    truckProgress:
      (st.totalTrucks || 0) > 0
        ? clampStr(`${st.truckIndex || 0}/${st.totalTrucks}`, 32)
        : '',
    obdCount: clampInt(st.obdCount, 0, 10_000),
    lastObdNo: clampStr(st.lastObdNo, 32),
    tallySummary: clampStr(tallySummary, 64),
    statusMsg: clampStr(st.statusMsg, 200),
  };
}

export async function publishPcBotRelayStatus(params: {
  workspaceId: string;
  uid: string;
  vl01nStatus: Vl01nBotLiveStatus | null;
  currentRelay: WorkspaceBotRelayState | null;
  ackCommandSeq?: number;
  ackNote?: string;
}): Promise<void> {
  const { workspaceId, uid, vl01nStatus, currentRelay, ackCommandSeq, ackNote } = params;
  if (!workspaceId || !uid || isCloudWritePaused()) return;

  const nowMs = Date.now();
  const formatted = formatVl01nStatusForRelay(vl01nStatus);
  const pcLabel = detectLocalPcDeviceLabel();

  try {
    let existingSnap = currentRelay;
    if (!existingSnap) {
      existingSnap = await restGetRelayDoc(workspaceId);
    }

    if (!existingSnap) {
      const base = buildEmptyRelayState(workspaceId, uid);
      const created = await restCommitRelayCreate(workspaceId, {
        relayId: 'vl01n',
        workspaceId: clampStr(workspaceId, 128),
        commandSeq: base.commandSeq,
        commandId: base.commandId,
        commandAction: base.commandAction,
        commandArg: base.commandArg,
        commandByUid: base.commandByUid,
        commandByName: base.commandByName,
        commandAtMs: base.commandAtMs,
        ackCommandSeq: clampInt(ackCommandSeq ?? 0, 0, 10_000_000),
        ackNote: clampStr(ackNote ?? 'PC Ready', 160),
        pcDeviceLabel: pcLabel,
        pcOnlineAtMs: clampInt(nowMs, 0, 9_999_999_999_999),
        ...formatted,
        updatedBy: clampStr(uid, 128),
      });
      if (created) return;
      existingSnap = await restGetRelayDoc(workspaceId);
    }

    const patch: Record<string, unknown> = {
      pcDeviceLabel: pcLabel,
      pcOnlineAtMs: clampInt(nowMs, 0, 9_999_999_999_999),
      ...formatted,
      updatedBy: clampStr(uid, 128),
    };
    if (typeof ackCommandSeq === 'number' && ackCommandSeq >= (existingSnap?.ackCommandSeq || 0)) {
      patch.ackCommandSeq = clampInt(ackCommandSeq, 0, 10_000_000);
      if (ackNote !== undefined) {
        patch.ackNote = clampStr(ackNote, 160);
      }
    }
    await restCommitRelayPatch(workspaceId, patch);
  } catch (err) {
    if (isQuotaExceededFirestoreError(err)) {
      await pauseCloudWritesOnQuotaAsync();
    }
  }
}
