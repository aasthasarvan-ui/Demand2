import { User } from 'firebase/auth';
import {
  arrayUnion,
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocFromServer,
  getDocs,
  limit,
  onSnapshot,
  query,
  serverTimestamp,
  setDoc,
  Timestamp,
  Unsubscribe,
  updateDoc,
} from 'firebase/firestore';
import {
  CloudQuotaExceededError,
  db,
  haltFirestoreWriteBackoff,
  handleFirestoreError,
  isQuotaExceededFirestoreError,
  isTransientOfflineFirestoreError,
  OperationType,
  resumeFirestoreNetwork,
  withFirestoreRetry,
} from '../firebase';
import {
  ArchiveRecord,
  CleanedOrderRow,
  CloudWorkspaceInfo,
  DemandLogisticsMeta,
  FgStockItem,
  WorkspaceOpsConfig,
} from '../types/demand';
import { createEmptyWorkspaceOpsConfig } from './opsEngine';

const MAX_SHARD_CHARS = 240_000;
const MAX_SHARD_ITEMS = 500;
const MAX_SHARDS = 20;
const QUOTA_PAUSE_STORAGE_KEY = 'gaadidispatch_cloud_quota_paused_until_v2';
const LEGACY_QUOTA_PAUSE_KEY = 'gaadidispatch_cloud_quota_paused_until_v1';
export const CLOUD_SYNC_MODE_STORAGE_KEY = 'gaadidispatch_cloud_sync_mode_v1';
const FALLBACK_QUOTA_PAUSE_MS = 12 * 60 * 60 * 1000;

export type CloudSyncMode = 'SMART' | 'FULL' | 'MANUAL';

export function loadCloudSyncMode(): CloudSyncMode {
  if (typeof window === 'undefined') return 'SMART';
  try {
    const raw = window.localStorage.getItem(CLOUD_SYNC_MODE_STORAGE_KEY);
    if (raw === 'FULL' || raw === 'MANUAL' || raw === 'SMART') return raw;
  } catch {
    // Ignore storage errors
  }
  return 'SMART';
}

export function saveCloudSyncMode(mode: CloudSyncMode): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(CLOUD_SYNC_MODE_STORAGE_KEY, mode);
  } catch {
    // Ignore storage errors
  }
}

let quotaPausedUntilMs = 0;
const syncedShardPayloadCache = new Map<string, string>();
const syncedShardExistenceCache = new Set<string>();
const syncedWorkspaceHeaderCache = new Map<string, string>();

/**
 * Firestore free daily quota resets at 00:00 Pacific Time (America/Los_Angeles).
 * Compute the next Pacific midnight timestamp so auto-sync stays quiet until reset
 * instead of hammering the backend every 15 minutes and triggering SDK backoff errors.
 */
export function computeNextPacificMidnightMs(nowMs = Date.now()): number {
  try {
    const parts = new Intl.DateTimeFormat('en-US', {
      timeZone: 'America/Los_Angeles',
      hour12: false,
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
    }).formatToParts(new Date(nowMs));
    const getNum = (type: string) =>
      Number(parts.find((p) => p.type === type)?.value || '0');
    const hour = getNum('hour') % 24;
    const minute = getNum('minute');
    const second = getNum('second');
    const elapsedTodayMs = ((hour * 60 + minute) * 60 + second) * 1000;
    const msUntilMidnight = 24 * 60 * 60 * 1000 - elapsedTodayMs + 2 * 60 * 1000; // +2m buffer
    // Always pause at least 2 hours and at most 24h05m
    return nowMs + Math.max(2 * 60 * 60 * 1000, Math.min(24 * 60 * 60 * 1000 + 5 * 60 * 1000, msUntilMidnight));
  } catch {
    return nowMs + FALLBACK_QUOTA_PAUSE_MS;
  }
}

export function getCloudWritePausedUntilMs(): number {
  let stored = 0;
  if (typeof window !== 'undefined') {
    try {
      const raw =
        window.localStorage.getItem(QUOTA_PAUSE_STORAGE_KEY) ||
        window.localStorage.getItem(LEGACY_QUOTA_PAUSE_KEY);
      const parsed = raw ? Number(raw) : 0;
      if (Number.isFinite(parsed) && parsed > 0) stored = parsed;
    } catch {
      // Ignore storage access errors
    }
  }
  const effective = Math.max(quotaPausedUntilMs, stored);
  if (effective > Date.now()) {
    quotaPausedUntilMs = effective;
    return effective;
  }
  if (quotaPausedUntilMs > 0 || stored > 0) {
    quotaPausedUntilMs = 0;
    if (typeof window !== 'undefined') {
      try {
        window.localStorage.removeItem(QUOTA_PAUSE_STORAGE_KEY);
        window.localStorage.removeItem(LEGACY_QUOTA_PAUSE_KEY);
      } catch {
        // Ignore storage errors
      }
    }
  }
  return 0;
}

export function isCloudWritePaused(): boolean {
  return getCloudWritePausedUntilMs() > Date.now();
}

export function pauseCloudWritesOnQuota(durationMs?: number): number {
  const now = Date.now();
  const until =
    typeof durationMs === 'number' && durationMs > 0
      ? now + Math.max(60_000, durationMs)
      : computeNextPacificMidnightMs(now);
  quotaPausedUntilMs = Math.max(quotaPausedUntilMs, until);
  if (typeof window !== 'undefined') {
    try {
      window.localStorage.setItem(QUOTA_PAUSE_STORAGE_KEY, String(quotaPausedUntilMs));
    } catch {
      // Ignore storage errors
    }
  }
  void haltFirestoreWriteBackoff();
  return quotaPausedUntilMs;
}

export async function pauseCloudWritesOnQuotaAsync(durationMs?: number): Promise<number> {
  const until = pauseCloudWritesOnQuota(durationMs);
  await haltFirestoreWriteBackoff();
  return until;
}

export function clearCloudWriteQuotaPause(): void {
  quotaPausedUntilMs = 0;
  if (typeof window !== 'undefined') {
    try {
      window.localStorage.removeItem(QUOTA_PAUSE_STORAGE_KEY);
      window.localStorage.removeItem(LEGACY_QUOTA_PAUSE_KEY);
    } catch {
      // Ignore storage errors
    }
  }
  void resumeFirestoreNetwork();
}

export function clearWorkspaceSyncCache(workspaceId?: string): void {
  if (!workspaceId) {
    syncedShardPayloadCache.clear();
    syncedShardExistenceCache.clear();
    syncedWorkspaceHeaderCache.clear();
    return;
  }
  const prefix = `${workspaceId}:`;
  for (const key of Array.from(syncedShardPayloadCache.keys())) {
    if (key.startsWith(prefix)) syncedShardPayloadCache.delete(key);
  }
  for (const key of Array.from(syncedShardExistenceCache.values())) {
    if (key.startsWith(prefix)) syncedShardExistenceCache.delete(key);
  }
  syncedWorkspaceHeaderCache.delete(workspaceId);
}

export type UserRole = 'operator' | 'supervisor' | 'admin';
export type UserAccountStatus = 'active' | 'disabled';

export const BOOTSTRAPPED_ADMIN_EMAIL = 'sahni.harmesh@gmail.com';

export interface AppUserProfile {
  uid: string;
  displayName: string;
  email: string;
  activeWorkspaceId: string;
  role: UserRole;
  accountStatus: UserAccountStatus;
  lastLoginAtIso: string;
  createdAtIso: string;
  updatedAtIso: string;
}

export interface BotCloudSyncState {
  skuLedger?: Record<string, Record<string, unknown>>;
  dc10SeparateSkus?: string[];
  reObdDemands?: Record<string, Record<string, unknown>>;
  newOrderAlerts?: Record<string, Record<string, unknown>>;
  ignoreDoneSku?: boolean;
  updatedAtMs?: number;
}

export interface SyncedWorkspacePayload {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  fgStock: FgStockItem[];
  opsConfig?: WorkspaceOpsConfig;
  botSyncState?: BotCloudSyncState;
  colorCounter: number;
  defaultBagWeightKg: number;
}

function generateJoinCode(): string {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let part = '';
  for (let i = 0; i < 6; i++) {
    part += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return `GD-${part}`;
}

function sanitizeDisplayName(user: User): string {
  const raw = (user.displayName || user.email || 'Operator').trim();
  return raw.slice(0, 120) || 'Operator';
}

function sanitizeEmail(user: User): string {
  const raw = (user.email || '').trim().slice(0, 160);
  if (raw.length >= 3) return raw;
  const fallback = `${(user.uid || 'user').slice(0, 12)}@user.local`;
  return fallback.slice(0, 160);
}

function serializeCoreOpsConfigSafely(cfg: WorkspaceOpsConfig, maxChars = 380_000): string {
  // Store branding (base64 images) in meta_3 and activityLog in meta_4 so routine edits
  // never rewrite heavy image payloads or unrelated master tables.
  const coreWithoutHeavyVolatile: Omit<WorkspaceOpsConfig, 'branding'> & { activityLog: [] } = {
    ...cfg,
    activityLog: [],
    productionReceipts: (cfg.productionReceipts || []).slice(0, 150),
  };
  delete (coreWithoutHeavyVolatile as Partial<WorkspaceOpsConfig>).branding;

  let json = JSON.stringify(coreWithoutHeavyVolatile);
  if (json.length <= maxChars) return json;
  const trimmed = {
    ...coreWithoutHeavyVolatile,
    millPipeline: (coreWithoutHeavyVolatile.millPipeline || []).filter(
      (b) => b.status !== 'READY' && b.status !== 'CANCELLED'
    ),
    productionReceipts: (coreWithoutHeavyVolatile.productionReceipts || []).slice(0, 80),
  };
  return JSON.stringify(trimmed);
}

function serializeActivityLogSafely(cfg: WorkspaceOpsConfig, maxChars = 60_000): string {
  const compact = (cfg.activityLog || []).slice(0, 40).map((entry) => ({
    ...entry,
    title: String(entry.title || '').slice(0, 100),
    detail: String(entry.detail || '').slice(0, 180),
  }));
  let json = JSON.stringify(compact);
  if (json.length <= maxChars) return json;
  return JSON.stringify(compact.slice(0, 15));
}

function serializeBotSyncStateSafely(state: BotCloudSyncState, maxChars = 180_000): string {
  const rawLedger = state.skuLedger && typeof state.skuLedger === 'object' ? state.skuLedger : {};
  const entries = Object.entries(rawLedger).sort(
    (a, b) => Number(b[1]?.updatedAt || 0) - Number(a[1]?.updatedAt || 0)
  );
  let trimmedLedger = Object.fromEntries(entries.slice(0, 400));
  const buildCandidate = (ledgerObj: Record<string, unknown>) =>
    JSON.stringify({
      skuLedger: ledgerObj,
      dc10SeparateSkus: Array.isArray(state.dc10SeparateSkus) ? state.dc10SeparateSkus.slice(0, 40) : undefined,
      reObdDemands: state.reObdDemands || undefined,
      newOrderAlerts: state.newOrderAlerts || undefined,
      ignoreDoneSku: typeof state.ignoreDoneSku === 'boolean' ? state.ignoreDoneSku : undefined,
      updatedAtMs: state.updatedAtMs || Date.now(),
    });
  let json = buildCandidate(trimmedLedger);
  if (json.length <= maxChars) return json;
  trimmedLedger = Object.fromEntries(entries.slice(0, 180));
  json = buildCandidate(trimmedLedger);
  if (json.length <= maxChars) return json;
  return buildCandidate(Object.fromEntries(entries.slice(0, 60)));
}

function serializeBoundedJson(json: string, maxChars = 440_000): string {
  if (json.length <= maxChars) return json;
  try {
    const parsed = JSON.parse(json) as unknown;
    if (Array.isArray(parsed)) {
      const trimmed = [...parsed];
      while (trimmed.length > 0) {
        trimmed.pop();
        const candidate = JSON.stringify(trimmed);
        if (candidate.length <= maxChars) return candidate;
      }
      return '[]';
    }
    if (parsed && typeof parsed === 'object') {
      const obj = { ...(parsed as Record<string, unknown>) };
      const keys = Object.keys(obj);
      for (const k of keys) {
        delete obj[k];
        const candidate = JSON.stringify(obj);
        if (candidate.length <= maxChars) return candidate;
      }
      return '{}';
    }
  } catch {
    // Ignore parse fallback
  }
  return '{}';
}

function timestampToIso(ts: unknown): string {
  if (ts instanceof Timestamp) {
    return ts.toDate().toISOString();
  }
  if (typeof ts === 'string') return ts;
  return new Date().toISOString();
}

function chunkArrayIntoJsonShards<T>(items: T[]): Array<{ json: string; count: number }> {
  if (items.length === 0) return [];
  const chunks: Array<{ json: string; count: number }> = [];
  let batch: T[] = [];
  let approxLen = 2;

  for (const item of items) {
    const serialized = JSON.stringify(item);
    if (
      batch.length > 0 &&
      (approxLen + serialized.length + 1 > MAX_SHARD_CHARS || batch.length >= MAX_SHARD_ITEMS)
    ) {
      chunks.push({ json: JSON.stringify(batch), count: batch.length });
      batch = [];
      approxLen = 2;
      if (chunks.length >= MAX_SHARDS) break;
    }
    if (chunks.length >= MAX_SHARDS) break;
    batch.push(item);
    approxLen += serialized.length + 1;
  }

  if (batch.length > 0 && chunks.length < MAX_SHARDS) {
    chunks.push({ json: JSON.stringify(batch), count: batch.length });
  }

  return chunks;
}

export function computePendingOrdersDigest(rows: CleanedOrderRow[]): string {
  if (!Array.isArray(rows) || rows.length === 0) return '0';
  let sum = 0;
  let acc = rows.length;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    sum += Number(r.openQuantity) || 0;
    const tok = `${r.id}|${r.salesOrder}|${r.lineItemNo || ''}|${r.drCode}|${r.productCode}|${r.openQuantity}|${r.route}|${r.orderDate || ''}|${r.unitRate || 0}|${r.rateUnit || ''}`;
    for (let j = 0; j < tok.length; j++) {
      acc = (Math.imul(acc, 31) + tok.charCodeAt(j)) >>> 0;
    }
  }
  return `${rows.length}:${Math.round(sum)}:${acc.toString(16)}`;
}

export function computeWorkspaceCoreDigest(payload: SyncedWorkspacePayload): string {
  const ops = payload.opsConfig;
  const opsWithoutActivity = ops
    ? {
        ...ops,
        activityLog: [],
      }
    : undefined;
  return JSON.stringify({
    a: payload.archive,
    cc: payload.colorCounter,
    bw: payload.defaultBagWeightKg,
    m: payload.demandMeta,
    fg: payload.fgStock,
    ops: opsWithoutActivity,
  });
}

export interface PushWorkspaceOptions {
  bypassQuotaPause?: boolean;
  forceWriteAll?: boolean;
  includePendingShards?: boolean;
  includeActivityLog?: boolean;
}

export interface PushWorkspaceResult {
  pendingShardCount: number;
  archiveShardCount: number;
  writtenShards: number;
  skippedDueToQuota?: boolean;
}

async function upsertShard(
  workspaceId: string,
  shardId: string,
  shardType: 'pending' | 'archive' | 'meta',
  shardIndex: number,
  itemCount: number,
  payloadJson: string,
  uid: string,
  forceWrite = false
): Promise<boolean> {
  const safePayload =
    payloadJson.length <= 450000 ? payloadJson : serializeBoundedJson(payloadJson, 445000);
  const cacheKey = `${workspaceId}:${shardId}`;
  if (!forceWrite && syncedShardPayloadCache.get(cacheKey) === safePayload) {
    return false;
  }

  const ref = doc(db, 'workspaces', workspaceId, 'shards', shardId);
  const path = `workspaces/${workspaceId}/shards/${shardId}`;
  const normalizedCount = Math.min(1000, Math.max(0, Math.floor(itemCount)));

  try {
    await withFirestoreRetry(async () => {
      if (syncedShardExistenceCache.has(cacheKey)) {
        try {
          await updateDoc(ref, {
            itemCount: normalizedCount,
            payloadJson: safePayload,
            updatedBy: uid,
            updatedAt: serverTimestamp(),
          });
          return;
        } catch (err) {
          const code =
            typeof err === 'object' && err !== null && 'code' in err
              ? String((err as { code?: unknown }).code || '').toLowerCase()
              : '';
          if (code !== 'not-found') {
            throw err;
          }
          syncedShardExistenceCache.delete(cacheKey);
        }
      }

      const snap = await getDoc(ref);
      if (snap.exists()) {
        await updateDoc(ref, {
          itemCount: normalizedCount,
          payloadJson: safePayload,
          updatedBy: uid,
          updatedAt: serverTimestamp(),
        });
      } else {
        await setDoc(ref, {
          shardType,
          shardIndex,
          itemCount: normalizedCount,
          payloadJson: safePayload,
          updatedBy: uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      }
    });
    syncedShardExistenceCache.add(cacheKey);
    syncedShardPayloadCache.set(cacheKey, safePayload);
    return true;
  } catch (err) {
    if (isQuotaExceededFirestoreError(err)) {
      await pauseCloudWritesOnQuotaAsync();
      throw new CloudQuotaExceededError();
    }
    handleFirestoreError(err, OperationType.WRITE, path);
  }
}

export async function pushWorkspaceStateToCloud(
  user: User,
  workspaceId: string,
  payload: SyncedWorkspacePayload,
  prevPendingShardCount = 0,
  prevArchiveShardCount = 0,
  options?: PushWorkspaceOptions
): Promise<PushWorkspaceResult> {
  if (!options?.bypassQuotaPause && isCloudWritePaused()) {
    return {
      pendingShardCount: prevPendingShardCount,
      archiveShardCount: prevArchiveShardCount,
      writtenShards: 0,
      skippedDueToQuota: true,
    };
  }

  const includePendingShards = options?.includePendingShards !== false;
  const includeActivityLog = options?.includeActivityLog !== false;
  const pendingShards = includePendingShards ? chunkArrayIntoJsonShards(payload.cleanedData) : [];
  const effectivePendingCount = includePendingShards ? pendingShards.length : prevPendingShardCount;
  const archiveShards = chunkArrayIntoJsonShards(payload.archive);
  const metaJson = JSON.stringify(payload.demandMeta || {});
  const metaCount = Object.keys(payload.demandMeta || {}).length;
  const forceWrite = Boolean(options?.forceWriteAll);
  let writtenShards = 0;

  if (includePendingShards) {
    for (let i = 0; i < pendingShards.length; i++) {
      const wrote = await upsertShard(
        workspaceId,
        `pending_${i}`,
        'pending',
        i,
        pendingShards[i].count,
        pendingShards[i].json,
        user.uid,
        forceWrite
      );
      if (wrote) writtenShards++;
    }
    for (let i = pendingShards.length; i < prevPendingShardCount; i++) {
      const sid = `pending_${i}`;
      try {
        await deleteDoc(doc(db, 'workspaces', workspaceId, 'shards', sid));
        syncedShardPayloadCache.delete(`${workspaceId}:${sid}`);
        syncedShardExistenceCache.delete(`${workspaceId}:${sid}`);
        writtenShards++;
      } catch (err) {
        if (isQuotaExceededFirestoreError(err)) {
          await pauseCloudWritesOnQuotaAsync();
          throw new CloudQuotaExceededError();
        }
        // Ignore missing stale shard
      }
    }
  }

  for (let i = 0; i < archiveShards.length; i++) {
    const wrote = await upsertShard(
      workspaceId,
      `archive_${i}`,
      'archive',
      i,
      archiveShards[i].count,
      archiveShards[i].json,
      user.uid,
      forceWrite
    );
    if (wrote) writtenShards++;
  }
  for (let i = archiveShards.length; i < prevArchiveShardCount; i++) {
    const sid = `archive_${i}`;
    try {
      await deleteDoc(doc(db, 'workspaces', workspaceId, 'shards', sid));
      syncedShardPayloadCache.delete(`${workspaceId}:${sid}`);
      syncedShardExistenceCache.delete(`${workspaceId}:${sid}`);
      writtenShards++;
    } catch (err) {
      if (isQuotaExceededFirestoreError(err)) {
        await pauseCloudWritesOnQuotaAsync();
        throw new CloudQuotaExceededError();
      }
      // Ignore missing stale shard
    }
  }

  const fgJson = JSON.stringify(payload.fgStock || []);
  const fgCount = Math.min(1000, (payload.fgStock || []).length);

  if (await upsertShard(workspaceId, 'meta_0', 'meta', 0, metaCount, metaJson, user.uid, forceWrite)) {
    writtenShards++;
  }
  if (await upsertShard(workspaceId, 'meta_1', 'meta', 1, fgCount, fgJson, user.uid, forceWrite)) {
    writtenShards++;
  }

  if (payload.opsConfig) {
    const opsJson = serializeCoreOpsConfigSafely(payload.opsConfig, 380_000);
    const opsCount = Math.min(
      1000,
      (payload.opsConfig.productionReceipts?.length || 0) +
        (payload.opsConfig.millPipeline?.length || 0) +
        (payload.opsConfig.vehicleDirectory?.length || 0) +
        (payload.opsConfig.partyRouteMaster?.length || 0)
    );
    if (await upsertShard(workspaceId, 'meta_2', 'meta', 2, opsCount, opsJson, user.uid, forceWrite)) {
      writtenShards++;
    }

    if (payload.opsConfig.branding) {
      const brandingJson = JSON.stringify(payload.opsConfig.branding);
      if (
        await upsertShard(
          workspaceId,
          'meta_3',
          'meta',
          3,
          1,
          brandingJson,
          user.uid,
          forceWrite
        )
      ) {
        writtenShards++;
      }
    }

    if (includeActivityLog) {
      const activityJson = serializeActivityLogSafely(payload.opsConfig, 60_000);
      const activityCount = Math.min(1000, (payload.opsConfig.activityLog || []).length);
      if (
        await upsertShard(
          workspaceId,
          'meta_4',
          'meta',
          4,
          activityCount,
          activityJson,
          user.uid,
          forceWrite
        )
      ) {
        writtenShards++;
      }
    }
  }

  if (payload.botSyncState) {
    const botJson = serializeBotSyncStateSafely(payload.botSyncState, 180_000);
    const botCount = Math.min(
      1000,
      Object.keys(payload.botSyncState.skuLedger || {}).length +
        Object.keys(payload.botSyncState.reObdDemands || {}).length +
        Object.keys(payload.botSyncState.newOrderAlerts || {}).length
    );
    if (
      await upsertShard(
        workspaceId,
        'meta_5',
        'meta',
        5,
        botCount,
        botJson,
        user.uid,
        forceWrite
      )
    ) {
      writtenShards++;
    }
  }

  const clampedColor = Math.max(0, Math.min(10000000, Math.floor(payload.colorCounter)));
  const clampedBagWeight = Math.max(0.1, Math.min(5000, Number(payload.defaultBagWeightKg) || 50));
  const headerCacheVal = `${clampedColor}:${clampedBagWeight}:${effectivePendingCount}:${archiveShards.length}`;

  if (
    forceWrite ||
    writtenShards > 0 ||
    syncedWorkspaceHeaderCache.get(workspaceId) !== headerCacheVal
  ) {
    const wsRef = doc(db, 'workspaces', workspaceId);
    try {
      await updateDoc(wsRef, {
        colorCounter: clampedColor,
        defaultBagWeightKg: clampedBagWeight,
        pendingShardCount: effectivePendingCount,
        archiveShardCount: archiveShards.length,
        lastSyncedBy: sanitizeDisplayName(user),
        updatedAt: serverTimestamp(),
      });
      syncedWorkspaceHeaderCache.set(workspaceId, headerCacheVal);
    } catch (err) {
      if (isQuotaExceededFirestoreError(err)) {
        await pauseCloudWritesOnQuotaAsync();
        throw new CloudQuotaExceededError();
      }
      handleFirestoreError(err, OperationType.UPDATE, `workspaces/${workspaceId}`);
    }
  }

  return {
    pendingShardCount: effectivePendingCount,
    archiveShardCount: archiveShards.length,
    writtenShards,
  };
}

export async function hardResetCloudWorkspace(
  user: User,
  workspaceId: string,
  prevPendingShardCount = 0,
  prevArchiveShardCount = 0
): Promise<void> {
  if (isCloudWritePaused()) {
    throw new CloudQuotaExceededError();
  }
  const shardIdsToDelete: string[] = ['meta_0', 'meta_1', 'meta_2', 'meta_3', 'meta_4', 'meta_5'];
  for (let i = 0; i < prevPendingShardCount; i++) shardIdsToDelete.push(`pending_${i}`);
  for (let i = 0; i < prevArchiveShardCount; i++) shardIdsToDelete.push(`archive_${i}`);

  for (const shardId of shardIdsToDelete) {
    try {
      await deleteDoc(doc(db, 'workspaces', workspaceId, 'shards', shardId));
    } catch (err) {
      if (isQuotaExceededFirestoreError(err)) {
        await pauseCloudWritesOnQuotaAsync();
        throw new CloudQuotaExceededError();
      }
      // Ignore if shard did not exist
    }
  }
  clearWorkspaceSyncCache(workspaceId);

  const wsRef = doc(db, 'workspaces', workspaceId);
  try {
    await updateDoc(wsRef, {
      colorCounter: 0,
      defaultBagWeightKg: 50,
      pendingShardCount: 0,
      archiveShardCount: 0,
      lastSyncedBy: sanitizeDisplayName(user),
      updatedAt: serverTimestamp(),
    });
    syncedWorkspaceHeaderCache.set(workspaceId, '0:50:0:0');
  } catch (err) {
    if (isQuotaExceededFirestoreError(err)) {
      await pauseCloudWritesOnQuotaAsync();
      throw new CloudQuotaExceededError();
    }
    handleFirestoreError(err, OperationType.UPDATE, `workspaces/${workspaceId}`);
  }
}

function mapDocToUserProfile(docId: string, data: Record<string, unknown>): AppUserProfile {
  const email = String(data.email || '');
  const rawRole = String(data.role || 'operator');
  const role: UserRole =
    email.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL
      ? 'admin'
      : rawRole === 'admin' || rawRole === 'supervisor' || rawRole === 'operator'
      ? rawRole
      : 'operator';
  const rawStatus = String(data.accountStatus || 'active');
  const accountStatus: UserAccountStatus = rawStatus === 'disabled' ? 'disabled' : 'active';
  return {
    uid: String(data.uid || docId),
    displayName: String(data.displayName || email || 'Operator'),
    email,
    activeWorkspaceId: typeof data.activeWorkspaceId === 'string' ? data.activeWorkspaceId : '',
    role,
    accountStatus,
    lastLoginAtIso: data.lastLoginAt ? timestampToIso(data.lastLoginAt) : '',
    createdAtIso: timestampToIso(data.createdAt),
    updatedAtIso: timestampToIso(data.updatedAt),
  };
}

export async function loadCurrentUserProfile(user: User): Promise<AppUserProfile | null> {
  const userRef = doc(db, 'users', user.uid);
  try {
    const snap = await getDoc(userRef);
    if (!snap.exists()) return null;
    return mapDocToUserProfile(snap.id, snap.data() as Record<string, unknown>);
  } catch (err) {
    handleFirestoreError(err, OperationType.GET, `users/${user.uid}`);
  }
}

export async function syncSelfProfileDisplayName(user: User, displayName: string): Promise<void> {
  if (isCloudWritePaused()) return;
  const clean = displayName.trim().slice(0, 120);
  if (!clean) return;
  const userRef = doc(db, 'users', user.uid);
  try {
    const snap = await getDoc(userRef);
    if (snap.exists()) {
      await updateDoc(userRef, {
        displayName: clean,
        updatedAt: serverTimestamp(),
      });
    }
  } catch (err) {
    if (isQuotaExceededFirestoreError(err)) {
      await pauseCloudWritesOnQuotaAsync();
      return;
    }
    handleFirestoreError(err, OperationType.UPDATE, `users/${user.uid}`);
  }
}

export async function listAllUserProfiles(): Promise<AppUserProfile[]> {
  try {
    const q = query(collection(db, 'users'), limit(100));
    const snap = await getDocs(q);
    return snap.docs
      .map((d) => mapDocToUserProfile(d.id, d.data() as Record<string, unknown>))
      .sort((a, b) => a.displayName.localeCompare(b.displayName));
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, 'users');
  }
}

export async function listAllWorkspacesAdmin(): Promise<CloudWorkspaceInfo[]> {
  try {
    const q = query(collection(db, 'workspaces'), limit(50));
    const snap = await getDocs(q);
    return snap.docs.map((d) => {
      const ws = d.data();
      return {
        workspaceId: d.id,
        name: String(ws.name || 'Dispatch Desk'),
        joinCode: String(ws.joinCode || ''),
        ownerId: String(ws.ownerId || ''),
        memberCount: Array.isArray(ws.memberUids) ? ws.memberUids.length : 1,
        lastSyncedBy: String(ws.lastSyncedBy || ''),
        updatedAtIso: timestampToIso(ws.updatedAt),
      };
    });
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, 'workspaces');
  }
}

export async function adminUpdateUserAccess(
  targetUid: string,
  patch: { role?: UserRole; accountStatus?: UserAccountStatus; displayName?: string }
): Promise<void> {
  if (isCloudWritePaused()) {
    throw new CloudQuotaExceededError();
  }
  const userRef = doc(db, 'users', targetUid);
  const updateBody: Record<string, unknown> = {
    updatedAt: serverTimestamp(),
  };
  if (patch.role) updateBody.role = patch.role;
  if (patch.accountStatus) updateBody.accountStatus = patch.accountStatus;
  if (patch.displayName && patch.displayName.trim()) {
    updateBody.displayName = patch.displayName.trim().slice(0, 120);
  }
  try {
    await updateDoc(userRef, updateBody);
  } catch (err) {
    if (isQuotaExceededFirestoreError(err)) {
      await pauseCloudWritesOnQuotaAsync();
      throw new CloudQuotaExceededError();
    }
    handleFirestoreError(err, OperationType.UPDATE, `users/${targetUid}`);
  }
}

export async function adminDeleteUserProfile(targetUid: string): Promise<void> {
  if (isCloudWritePaused()) {
    throw new CloudQuotaExceededError();
  }
  const userRef = doc(db, 'users', targetUid);
  try {
    await deleteDoc(userRef);
  } catch (err) {
    if (isQuotaExceededFirestoreError(err)) {
      await pauseCloudWritesOnQuotaAsync();
      throw new CloudQuotaExceededError();
    }
    handleFirestoreError(err, OperationType.DELETE, `users/${targetUid}`);
  }
}

export async function bootstrapUserWorkspace(
  user: User,
  initialLocalData: SyncedWorkspacePayload
): Promise<{
  workspace: CloudWorkspaceInfo;
  profile: AppUserProfile;
  isBrandNew: boolean;
}> {
  const userRef = doc(db, 'users', user.uid);
  const displayName = sanitizeDisplayName(user);
  const email = sanitizeEmail(user);
  const isBootstrappedAdmin = email.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL;

  let activeWorkspaceId = '';
  let existingProfile: AppUserProfile | null = null;
  try {
    existingProfile = await withFirestoreRetry(async (): Promise<AppUserProfile | null> => {
      const userSnap = await getDoc(userRef);
      if (!userSnap.exists()) return null;
      const mapped = mapDocToUserProfile(
        userSnap.id,
        userSnap.data() as Record<string, unknown>
      );
      if (mapped.accountStatus === 'disabled' && !isBootstrappedAdmin) {
        throw new Error(
          `Your account (${email}) is currently disabled by Admin. Contact ${BOOTSTRAPPED_ADMIN_EMAIL}.`
        );
      }
      const profileChanged = mapped.displayName !== displayName || mapped.email !== email;
      if (profileChanged && !isCloudWritePaused()) {
        try {
          await updateDoc(userRef, {
            displayName,
            email,
            lastLoginAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
        } catch (touchErr) {
          if (isQuotaExceededFirestoreError(touchErr)) {
            pauseCloudWritesOnQuota();
          }
          // Non-critical login touch must not fail boot or waste quota retries
        }
      }
      return {
        ...mapped,
        displayName,
        email,
        lastLoginAtIso:
          profileChanged ? new Date().toISOString() : mapped.lastLoginAtIso,
        updatedAtIso:
          profileChanged ? new Date().toISOString() : mapped.updatedAtIso,
      };
    }, 2, true);
    activeWorkspaceId = existingProfile?.activeWorkspaceId || '';
  } catch (err) {
    if (err instanceof Error && err.message.includes('disabled by Admin')) {
      throw err;
    }
    if (isQuotaExceededFirestoreError(err)) {
      pauseCloudWritesOnQuota();
    }
    handleFirestoreError(err, OperationType.GET, `users/${user.uid}`);
  }

  // If user already has an active workspace, verify it still exists and is readable
  if (activeWorkspaceId) {
    try {
      const wsSnap = await getDoc(doc(db, 'workspaces', activeWorkspaceId));
      if (wsSnap.exists()) {
        const ws = wsSnap.data();
        const resolvedProfile: AppUserProfile = existingProfile || {
          uid: user.uid,
          displayName,
          email,
          activeWorkspaceId,
          role: isBootstrappedAdmin ? 'admin' : 'operator',
          accountStatus: 'active',
          lastLoginAtIso: new Date().toISOString(),
          createdAtIso: new Date().toISOString(),
          updatedAtIso: new Date().toISOString(),
        };
        return {
          workspace: {
            workspaceId: activeWorkspaceId,
            name: String(ws.name || 'Dispatch Desk'),
            joinCode: String(ws.joinCode || ''),
            ownerId: String(ws.ownerId || user.uid),
            memberCount: Array.isArray(ws.memberUids) ? ws.memberUids.length : 1,
            lastSyncedBy: String(ws.lastSyncedBy || displayName),
            updatedAtIso: timestampToIso(ws.updatedAt),
          },
          profile: resolvedProfile,
          isBrandNew: false,
        };
      }
    } catch (err) {
      if (isQuotaExceededFirestoreError(err)) {
        pauseCloudWritesOnQuota();
        handleFirestoreError(err, OperationType.GET, `workspaces/${activeWorkspaceId}`);
      }
      if (isTransientOfflineFirestoreError(err)) {
        handleFirestoreError(err, OperationType.GET, `workspaces/${activeWorkspaceId}`);
      }
      // Only fall through to create fresh personal workspace if old workspace was deleted/inaccessible
    }
  }

  if (isCloudWritePaused()) {
    throw new CloudQuotaExceededError();
  }

  // Create a brand new personal dispatch workspace + Master Gate member doc + invite doc + user profile
  const workspaceId = `ws_${user.uid.slice(0, 10)}_${Date.now().toString(36)}`;
  const joinCode = generateJoinCode();
  const workspaceName = `${displayName.split(' ')[0]}'s Dispatch Desk`.slice(0, 120);

  try {
    await setDoc(doc(db, 'workspaces', workspaceId), {
      ownerId: user.uid,
      name: workspaceName,
      joinCode,
      colorCounter: Math.max(0, Math.floor(initialLocalData.colorCounter)),
      defaultBagWeightKg: Math.max(0.1, Math.min(5000, initialLocalData.defaultBagWeightKg || 50)),
      pendingShardCount: 0,
      archiveShardCount: 0,
      memberUids: [user.uid],
      lastSyncedBy: displayName,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
  } catch (err) {
    if (isQuotaExceededFirestoreError(err)) {
      pauseCloudWritesOnQuota();
    }
    handleFirestoreError(err, OperationType.CREATE, `workspaces/${workspaceId}`);
  }

  try {
    await setDoc(doc(db, 'workspaces', workspaceId, 'members', user.uid), {
      uid: user.uid,
      workspaceOwnerId: user.uid,
      displayName,
      role: 'owner',
      joinCode,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
  } catch (err) {
    handleFirestoreError(err, OperationType.CREATE, `workspaces/${workspaceId}/members/${user.uid}`);
  }

  try {
    await setDoc(doc(db, 'workspaceInvites', joinCode), {
      joinCode,
      workspaceId,
      workspaceName,
      ownerId: user.uid,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
  } catch (err) {
    handleFirestoreError(err, OperationType.CREATE, `workspaceInvites/${joinCode}`);
  }

  const assignedRole: UserRole = isBootstrappedAdmin ? 'admin' : existingProfile?.role || 'operator';
  try {
    await withFirestoreRetry(async () => {
      if (existingProfile) {
        await updateDoc(userRef, {
          displayName,
          email,
          activeWorkspaceId: workspaceId,
          lastLoginAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      } else {
        await setDoc(userRef, {
          uid: user.uid,
          displayName,
          email,
          activeWorkspaceId: workspaceId,
          role: assignedRole,
          accountStatus: 'active',
          lastLoginAt: serverTimestamp(),
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      }
    });
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, `users/${user.uid}`);
  }

  // Push local data into the newly created cloud workspace
  await pushWorkspaceStateToCloud(user, workspaceId, initialLocalData, 0, 0);

  return {
    workspace: {
      workspaceId,
      name: workspaceName,
      joinCode,
      ownerId: user.uid,
      memberCount: 1,
      lastSyncedBy: displayName,
      updatedAtIso: new Date().toISOString(),
    },
    profile: {
      uid: user.uid,
      displayName,
      email,
      activeWorkspaceId: workspaceId,
      role: assignedRole,
      accountStatus: 'active',
      lastLoginAtIso: new Date().toISOString(),
      createdAtIso: new Date().toISOString(),
      updatedAtIso: new Date().toISOString(),
    },
    isBrandNew: true,
  };
}

export async function joinWorkspaceByCode(
  user: User,
  rawJoinCode: string
): Promise<CloudWorkspaceInfo> {
  if (isCloudWritePaused()) {
    throw new CloudQuotaExceededError();
  }
  const code = rawJoinCode.trim().toUpperCase();
  if (!code || code.length < 4) {
    throw new Error('Please enter a valid Workspace Join Code (e.g. GD-7K4M9P).');
  }

  const inviteRef = doc(db, 'workspaceInvites', code);
  const inviteSnap = await getDoc(inviteRef);
  if (!inviteSnap.exists()) {
    throw new Error(`Join Code "${code}" not found. Ask the workspace owner for the exact code.`);
  }

  const invite = inviteSnap.data();
  const workspaceId = String(invite.workspaceId || '');
  const workspaceOwnerId = String(invite.ownerId || '');
  const displayName = sanitizeDisplayName(user);

  if (!workspaceId) {
    throw new Error('Invalid workspace invite record.');
  }

  // Create Master Gate member record (verified against parent workspace joinCode by Firestore rules)
  const memberRef = doc(db, 'workspaces', workspaceId, 'members', user.uid);
  const memberSnap = await getDoc(memberRef);
  if (!memberSnap.exists()) {
    try {
      await setDoc(memberRef, {
        uid: user.uid,
        workspaceOwnerId,
        displayName,
        role: workspaceOwnerId === user.uid ? 'owner' : 'operator',
        joinCode: code,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } catch (err) {
      handleFirestoreError(
        err,
        OperationType.CREATE,
        `workspaces/${workspaceId}/members/${user.uid}`
      );
    }
  }

  // Append self to workspace.memberUids if not already present
  const wsRef = doc(db, 'workspaces', workspaceId);
  const wsSnap = await getDoc(wsRef);
  if (!wsSnap.exists()) {
    throw new Error('Target workspace no longer exists.');
  }
  const wsData = wsSnap.data();
  const currentMembers: string[] = Array.isArray(wsData.memberUids) ? wsData.memberUids : [];
  if (!currentMembers.includes(user.uid) && currentMembers.length < 20) {
    try {
      await updateDoc(wsRef, {
        memberUids: arrayUnion(user.uid),
        updatedAt: serverTimestamp(),
      });
    } catch (err) {
      handleFirestoreError(err, OperationType.UPDATE, `workspaces/${workspaceId}`);
    }
  }

  // Save activeWorkspaceId on user profile
  const userRef = doc(db, 'users', user.uid);
  try {
    const userSnap = await getDoc(userRef);
    if (userSnap.exists()) {
      await updateDoc(userRef, {
        activeWorkspaceId: workspaceId,
        updatedAt: serverTimestamp(),
      });
    } else {
      const userEmail = sanitizeEmail(user);
      await setDoc(userRef, {
        uid: user.uid,
        displayName,
        email: userEmail,
        activeWorkspaceId: workspaceId,
        role: userEmail.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL ? 'admin' : 'operator',
        accountStatus: 'active',
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
  } catch (err) {
    if (isQuotaExceededFirestoreError(err)) {
      pauseCloudWritesOnQuota();
    }
    handleFirestoreError(err, OperationType.WRITE, `users/${user.uid}`);
  }
  clearWorkspaceSyncCache(workspaceId);

  return {
    workspaceId,
    name: String(wsData.name || invite.workspaceName || 'Team Dispatch Desk'),
    joinCode: String(wsData.joinCode || code),
    ownerId: workspaceOwnerId,
    memberCount: currentMembers.includes(user.uid)
      ? currentMembers.length
      : currentMembers.length + 1,
    lastSyncedBy: String(wsData.lastSyncedBy || displayName),
    updatedAtIso: timestampToIso(wsData.updatedAt),
  };
}

export function subscribeToCloudWorkspace(
  workspaceId: string,
  callbacks: {
    onWorkspaceInfo: (
      info: CloudWorkspaceInfo,
      meta: {
        colorCounter: number;
        defaultBagWeightKg: number;
        pendingShardCount: number;
        archiveShardCount: number;
      }
    ) => void;
    onDataLoaded: (data: {
      cleanedData?: CleanedOrderRow[];
      archive?: ArchiveRecord[];
      demandMeta?: Record<string, DemandLogisticsMeta>;
      fgStock?: FgStockItem[];
      opsConfig?: WorkspaceOpsConfig;
      botSyncState?: BotCloudSyncState;
      initialHydrationComplete?: boolean;
    }) => void;
    onError: (err: unknown) => void;
  }
): Unsubscribe {
  const shardUnsubs = new Map<string, Unsubscribe>();
  const pendingBuffers = new Map<number, CleanedOrderRow[]>();
  const archiveBuffers = new Map<number, ArchiveRecord[]>();
  const loadedPendingIdx = new Set<number>();
  const loadedArchiveIdx = new Set<number>();
  let metaLoaded = false;
  let fgStockLoaded = false;
  let opsConfigLoaded = false;
  let brandingLoaded = false;
  let activityLoaded = false;
  let wsLoaded = false;
  let expectedPending = 0;
  let expectedArchive = 0;
  let hydrationSignaled = false;
  let latestOpsBase: WorkspaceOpsConfig | null = null;
  let latestBranding: WorkspaceOpsConfig['branding'] | undefined = undefined;
  let latestActivity: WorkspaceOpsConfig['activityLog'] | undefined = undefined;

  const isHydratedNow = (): boolean => {
    if (
      !wsLoaded ||
      !metaLoaded ||
      !fgStockLoaded ||
      !opsConfigLoaded ||
      !brandingLoaded ||
      !activityLoaded
    ) {
      return false;
    }
    for (let i = 0; i < expectedPending; i++) {
      if (!loadedPendingIdx.has(i)) return false;
    }
    for (let i = 0; i < expectedArchive; i++) {
      if (!loadedArchiveIdx.has(i)) return false;
    }
    return true;
  };

  const checkSignalHydration = () => {
    if (!hydrationSignaled && isHydratedNow()) {
      hydrationSignaled = true;
      callbacks.onDataLoaded({ initialHydrationComplete: true });
    }
  };

  const emitCombinedOpsConfig = () => {
    if (!latestOpsBase) {
      checkSignalHydration();
      return;
    }
    const combinedBranding = latestBranding ?? latestOpsBase.branding;
    const combinedActivity = latestActivity ?? latestOpsBase.activityLog;
    const merged: WorkspaceOpsConfig = {
      ...latestOpsBase,
      ...(combinedBranding ? { branding: combinedBranding } : {}),
      activityLog: combinedActivity,
    };
    const hydrated = !hydrationSignaled && isHydratedNow();
    if (hydrated) hydrationSignaled = true;
    callbacks.onDataLoaded({
      opsConfig: merged,
      initialHydrationComplete: hydrated || hydrationSignaled,
    });
  };

  const emitPending = () => {
    const merged: CleanedOrderRow[] = [];
    for (let i = 0; i < expectedPending; i++) {
      const part = pendingBuffers.get(i);
      if (part) merged.push(...part);
    }
    const hydrated = !hydrationSignaled && isHydratedNow();
    if (hydrated) hydrationSignaled = true;
    callbacks.onDataLoaded({
      cleanedData: merged,
      initialHydrationComplete: hydrated || hydrationSignaled,
    });
  };

  const emitArchive = () => {
    const merged: ArchiveRecord[] = [];
    for (let i = 0; i < expectedArchive; i++) {
      const part = archiveBuffers.get(i);
      if (part) merged.push(...part);
    }
    const hydrated = !hydrationSignaled && isHydratedNow();
    if (hydrated) hydrationSignaled = true;
    callbacks.onDataLoaded({
      archive: merged,
      initialHydrationComplete: hydrated || hydrationSignaled,
    });
  };

  const ensureShardSub = (
    shardId: string,
    type: 'pending' | 'archive' | 'meta' | 'fg_stock' | 'ops_config' | 'branding' | 'activity' | 'bot_sync',
    idx: number
  ) => {
    if (shardUnsubs.has(shardId)) return;
    const unsub = onSnapshot(
      doc(db, 'workspaces', workspaceId, 'shards', shardId),
      (snap) => {
        const shardCacheKey = `${workspaceId}:${shardId}`;
        if (!snap.exists()) {
          syncedShardExistenceCache.delete(shardCacheKey);
          syncedShardPayloadCache.delete(shardCacheKey);
          if (type === 'pending') {
            loadedPendingIdx.add(idx);
            pendingBuffers.set(idx, []);
            emitPending();
          } else if (type === 'archive') {
            loadedArchiveIdx.add(idx);
            archiveBuffers.set(idx, []);
            emitArchive();
          } else if (type === 'meta') {
            metaLoaded = true;
            callbacks.onDataLoaded({ demandMeta: {} });
            checkSignalHydration();
          } else if (type === 'fg_stock') {
            fgStockLoaded = true;
            callbacks.onDataLoaded({ fgStock: [] });
            checkSignalHydration();
          } else if (type === 'ops_config') {
            opsConfigLoaded = true;
            checkSignalHydration();
          } else if (type === 'branding') {
            brandingLoaded = true;
            checkSignalHydration();
          } else if (type === 'activity') {
            activityLoaded = true;
            checkSignalHydration();
          } else if (type === 'bot_sync') {
            checkSignalHydration();
          }
          return;
        }
        const rawJson = String(snap.data().payloadJson || '');
        syncedShardExistenceCache.add(shardCacheKey);
        syncedShardPayloadCache.set(shardCacheKey, rawJson);
        try {
          if (type === 'pending') {
            loadedPendingIdx.add(idx);
            const parsed = rawJson ? (JSON.parse(rawJson) as CleanedOrderRow[]) : [];
            pendingBuffers.set(idx, Array.isArray(parsed) ? parsed : []);
            emitPending();
          } else if (type === 'archive') {
            loadedArchiveIdx.add(idx);
            const parsed = rawJson ? (JSON.parse(rawJson) as ArchiveRecord[]) : [];
            archiveBuffers.set(idx, Array.isArray(parsed) ? parsed : []);
            emitArchive();
          } else if (type === 'meta') {
            metaLoaded = true;
            const parsed = rawJson
              ? (JSON.parse(rawJson) as Record<string, DemandLogisticsMeta>)
              : {};
            const hydrated = !hydrationSignaled && isHydratedNow();
            if (hydrated) hydrationSignaled = true;
            callbacks.onDataLoaded({
              demandMeta: parsed && typeof parsed === 'object' ? parsed : {},
              initialHydrationComplete: hydrated || hydrationSignaled,
            });
          } else if (type === 'fg_stock') {
            fgStockLoaded = true;
            const parsed = rawJson ? (JSON.parse(rawJson) as FgStockItem[]) : [];
            const hydrated = !hydrationSignaled && isHydratedNow();
            if (hydrated) hydrationSignaled = true;
            callbacks.onDataLoaded({
              fgStock: Array.isArray(parsed) ? parsed : [],
              initialHydrationComplete: hydrated || hydrationSignaled,
            });
          } else if (type === 'ops_config') {
            opsConfigLoaded = true;
            const base = createEmptyWorkspaceOpsConfig();
            const parsed = rawJson ? (JSON.parse(rawJson) as Partial<WorkspaceOpsConfig>) : {};
            latestOpsBase = {
              productionReceipts: Array.isArray(parsed.productionReceipts)
                ? parsed.productionReceipts
                : base.productionReceipts,
              millPipeline: Array.isArray(parsed.millPipeline)
                ? parsed.millPipeline
                : base.millPipeline,
              agencyRules:
                parsed.agencyRules && typeof parsed.agencyRules === 'object'
                  ? parsed.agencyRules
                  : base.agencyRules,
              vehicleDirectory: Array.isArray(parsed.vehicleDirectory)
                ? parsed.vehicleDirectory
                : base.vehicleDirectory,
              skuSubstitutes: Array.isArray(parsed.skuSubstitutes)
                ? parsed.skuSubstitutes
                : base.skuSubstitutes,
              materialSlocs:
                parsed.materialSlocs && typeof parsed.materialSlocs === 'object'
                  ? parsed.materialSlocs
                  : base.materialSlocs,
              adjacentRoutePairs: Array.isArray(parsed.adjacentRoutePairs)
                ? parsed.adjacentRoutePairs
                : base.adjacentRoutePairs,
              milkRunTemplates: Array.isArray(parsed.milkRunTemplates)
                ? parsed.milkRunTemplates
                : base.milkRunTemplates,
              activityLog: Array.isArray(parsed.activityLog)
                ? parsed.activityLog
                : base.activityLog,
              fgBaselineAt:
                typeof parsed.fgBaselineAt === 'string'
                  ? parsed.fgBaselineAt
                  : base.fgBaselineAt,
              openingFgSnapshotBags:
                typeof parsed.openingFgSnapshotBags === 'number'
                  ? parsed.openingFgSnapshotBags
                  : base.openingFgSnapshotBags,
              openingFgSnapshotAt:
                typeof parsed.openingFgSnapshotAt === 'string'
                  ? parsed.openingFgSnapshotAt
                  : base.openingFgSnapshotAt,
              gateQueue: Array.isArray(parsed.gateQueue)
                ? parsed.gateQueue
                : base.gateQueue,
              partyRouteMaster: Array.isArray(parsed.partyRouteMaster)
                ? parsed.partyRouteMaster
                : base.partyRouteMaster,
              supervisorPin:
                typeof parsed.supervisorPin === 'string'
                  ? parsed.supervisorPin
                  : base.supervisorPin,
              ...(parsed.branding && typeof parsed.branding === 'object'
                ? { branding: parsed.branding }
                : {}),
              billingSkuRates:
                parsed.billingSkuRates && typeof parsed.billingSkuRates === 'object'
                  ? parsed.billingSkuRates
                  : base.billingSkuRates,
              partyBillingDetails:
                parsed.partyBillingDetails && typeof parsed.partyBillingDetails === 'object'
                  ? parsed.partyBillingDetails
                  : base.partyBillingDetails,
              routeRateCards: Array.isArray(parsed.routeRateCards)
                ? parsed.routeRateCards
                : base.routeRateCards,
            };
            emitCombinedOpsConfig();
          } else if (type === 'branding') {
            brandingLoaded = true;
            const parsed = rawJson ? (JSON.parse(rawJson) as WorkspaceOpsConfig['branding']) : undefined;
            if (parsed && typeof parsed === 'object') {
              latestBranding = parsed;
            }
            emitCombinedOpsConfig();
          } else if (type === 'activity') {
            activityLoaded = true;
            const parsed = rawJson ? (JSON.parse(rawJson) as WorkspaceOpsConfig['activityLog']) : [];
            if (Array.isArray(parsed)) {
              latestActivity = parsed;
            }
            emitCombinedOpsConfig();
          } else if (type === 'bot_sync') {
            const parsed = rawJson ? (JSON.parse(rawJson) as BotCloudSyncState) : undefined;
            if (parsed && typeof parsed === 'object') {
              callbacks.onDataLoaded({
                botSyncState: parsed,
                initialHydrationComplete: hydrationSignaled,
              });
            }
          }
        } catch {
          if (type === 'pending') loadedPendingIdx.add(idx);
          else if (type === 'archive') loadedArchiveIdx.add(idx);
          else if (type === 'meta') metaLoaded = true;
          else if (type === 'fg_stock') fgStockLoaded = true;
          else if (type === 'ops_config') opsConfigLoaded = true;
          else if (type === 'branding') brandingLoaded = true;
          else if (type === 'activity') activityLoaded = true;
          checkSignalHydration();
        }
      },
      (err) => {
        if (isQuotaExceededFirestoreError(err)) {
          void pauseCloudWritesOnQuotaAsync();
        }
        const msg = err instanceof Error ? err.message : String(err);
        if (msg.toLowerCase().includes('permission')) {
          try {
            handleFirestoreError(err, OperationType.GET, `workspaces/${workspaceId}/shards/${shardId}`);
          } catch (wrapped) {
            callbacks.onError(wrapped);
          }
          return;
        }
        callbacks.onError(err);
      }
    );
    shardUnsubs.set(shardId, unsub);
  };

  // Always subscribe to meta_0..meta_5 (demandMeta, fgStock, opsConfig, branding, activityLog, botSyncState)
  ensureShardSub('meta_0', 'meta', 0);
  ensureShardSub('meta_1', 'fg_stock', 1);
  ensureShardSub('meta_2', 'ops_config', 2);
  ensureShardSub('meta_3', 'branding', 3);
  ensureShardSub('meta_4', 'activity', 4);
  ensureShardSub('meta_5', 'bot_sync', 5);

  const wsUnsub = onSnapshot(
    doc(db, 'workspaces', workspaceId),
    (snap) => {
      if (!snap.exists()) return;
      wsLoaded = true;
      const ws = snap.data();
      const pendingCount = Math.max(0, Math.min(MAX_SHARDS, Number(ws.pendingShardCount) || 0));
      const archiveCount = Math.max(0, Math.min(MAX_SHARDS, Number(ws.archiveShardCount) || 0));
      const wsColor = Math.max(0, Math.min(10000000, Math.floor(Number(ws.colorCounter) || 0)));
      const wsBagWeight = Math.max(0.1, Math.min(5000, Number(ws.defaultBagWeightKg) || 50));
      syncedWorkspaceHeaderCache.set(
        workspaceId,
        `${wsColor}:${wsBagWeight}:${pendingCount}:${archiveCount}`
      );
      expectedPending = pendingCount;
      expectedArchive = archiveCount;

      callbacks.onWorkspaceInfo(
        {
          workspaceId,
          name: String(ws.name || 'Dispatch Desk'),
          joinCode: String(ws.joinCode || ''),
          ownerId: String(ws.ownerId || ''),
          memberCount: Array.isArray(ws.memberUids) ? ws.memberUids.length : 1,
          lastSyncedBy: String(ws.lastSyncedBy || ''),
          updatedAtIso: timestampToIso(ws.updatedAt),
        },
        {
          colorCounter: wsColor,
          defaultBagWeightKg: wsBagWeight,
          pendingShardCount: pendingCount,
          archiveShardCount: archiveCount,
        }
      );

      for (const [sid, unsubFn] of Array.from(shardUnsubs.entries())) {
        if (sid.startsWith('pending_')) {
          const idx = Number(sid.slice(8));
          if (!Number.isNaN(idx) && idx >= pendingCount) {
            unsubFn();
            shardUnsubs.delete(sid);
            pendingBuffers.delete(idx);
            loadedPendingIdx.delete(idx);
            syncedShardPayloadCache.delete(`${workspaceId}:${sid}`);
            syncedShardExistenceCache.delete(`${workspaceId}:${sid}`);
          }
        } else if (sid.startsWith('archive_')) {
          const idx = Number(sid.slice(8));
          if (!Number.isNaN(idx) && idx >= archiveCount) {
            unsubFn();
            shardUnsubs.delete(sid);
            archiveBuffers.delete(idx);
            loadedArchiveIdx.delete(idx);
            syncedShardPayloadCache.delete(`${workspaceId}:${sid}`);
            syncedShardExistenceCache.delete(`${workspaceId}:${sid}`);
          }
        }
      }

      if (pendingCount === 0) {
        pendingBuffers.clear();
        const hydrated = !hydrationSignaled && isHydratedNow();
        if (hydrated) hydrationSignaled = true;
        callbacks.onDataLoaded({
          cleanedData: [],
          initialHydrationComplete: hydrated || hydrationSignaled,
        });
      } else {
        for (let i = 0; i < pendingCount; i++) {
          ensureShardSub(`pending_${i}`, 'pending', i);
        }
      }

      if (archiveCount === 0) {
        archiveBuffers.clear();
        const hydrated = !hydrationSignaled && isHydratedNow();
        if (hydrated) hydrationSignaled = true;
        callbacks.onDataLoaded({
          archive: [],
          initialHydrationComplete: hydrated || hydrationSignaled,
        });
      } else {
        for (let i = 0; i < archiveCount; i++) {
          ensureShardSub(`archive_${i}`, 'archive', i);
        }
      }

      checkSignalHydration();
    },
    (err) => {
      if (isQuotaExceededFirestoreError(err)) {
        void pauseCloudWritesOnQuotaAsync();
      }
      const msg = err instanceof Error ? err.message : String(err);
      if (msg.toLowerCase().includes('permission')) {
        try {
          handleFirestoreError(err, OperationType.GET, `workspaces/${workspaceId}`);
        } catch (wrapped) {
          callbacks.onError(wrapped);
        }
        return;
      }
      callbacks.onError(err);
    }
  );

  return () => {
    wsUnsub();
    shardUnsubs.forEach((unsub) => unsub());
    shardUnsubs.clear();
  };
}

export interface PullWorkspaceResult {
  workspace: CloudWorkspaceInfo;
  meta: {
    colorCounter: number;
    defaultBagWeightKg: number;
    pendingShardCount: number;
    archiveShardCount: number;
  };
  data: {
    cleanedData: CleanedOrderRow[];
    archive: ArchiveRecord[];
    demandMeta: Record<string, DemandLogisticsMeta>;
    fgStock: FgStockItem[];
    opsConfig?: WorkspaceOpsConfig;
    botSyncState?: BotCloudSyncState;
    initialHydrationComplete: boolean;
  };
}

export async function pullWorkspaceStateFromCloud(
  workspaceId: string
): Promise<PullWorkspaceResult> {
  const wsSnap = await withFirestoreRetry(() =>
    getDocFromServer(doc(db, 'workspaces', workspaceId)),
    2,
    true
  );
  if (!wsSnap.exists()) {
    throw new Error('Cloud workspace not found or access removed.');
  }

  const ws = wsSnap.data();
  const pendingCount = Math.max(0, Math.min(MAX_SHARDS, Number(ws.pendingShardCount) || 0));
  const archiveCount = Math.max(0, Math.min(MAX_SHARDS, Number(ws.archiveShardCount) || 0));
  const wsColor = Math.max(0, Math.min(10000000, Math.floor(Number(ws.colorCounter) || 0)));
  const wsBagWeight = Math.max(0.1, Math.min(5000, Number(ws.defaultBagWeightKg) || 50));

  syncedWorkspaceHeaderCache.set(
    workspaceId,
    `${wsColor}:${wsBagWeight}:${pendingCount}:${archiveCount}`
  );

  const fetchShardJson = async (shardId: string): Promise<string | null> => {
    try {
      const snap = await withFirestoreRetry(() =>
        getDocFromServer(doc(db, 'workspaces', workspaceId, 'shards', shardId)),
        2,
        true
      );
      const cacheKey = `${workspaceId}:${shardId}`;
      if (!snap.exists()) {
        syncedShardExistenceCache.delete(cacheKey);
        syncedShardPayloadCache.delete(cacheKey);
        return null;
      }
      const rawJson = String(snap.data().payloadJson || '');
      syncedShardExistenceCache.add(cacheKey);
      syncedShardPayloadCache.set(cacheKey, rawJson);
      return rawJson;
    } catch (err) {
      if (isQuotaExceededFirestoreError(err)) {
        await pauseCloudWritesOnQuotaAsync();
        throw new CloudQuotaExceededError();
      }
      throw err;
    }
  };

  const pendingIds = Array.from({ length: pendingCount }, (_, i) => `pending_${i}`);
  const archiveIds = Array.from({ length: archiveCount }, (_, i) => `archive_${i}`);

  const [meta0, meta1, meta2, meta3, meta4, meta5, pendingRawList, archiveRawList] = await Promise.all([
    fetchShardJson('meta_0'),
    fetchShardJson('meta_1'),
    fetchShardJson('meta_2'),
    fetchShardJson('meta_3'),
    fetchShardJson('meta_4'),
    fetchShardJson('meta_5'),
    Promise.all(pendingIds.map((id) => fetchShardJson(id))),
    Promise.all(archiveIds.map((id) => fetchShardJson(id))),
  ]);

  const cleanedData: CleanedOrderRow[] = [];
  for (const raw of pendingRawList) {
    if (!raw) continue;
    try {
      const parsed = JSON.parse(raw) as CleanedOrderRow[];
      if (Array.isArray(parsed)) cleanedData.push(...parsed);
    } catch {
      // ignore malformed shard
    }
  }

  const archive: ArchiveRecord[] = [];
  for (const raw of archiveRawList) {
    if (!raw) continue;
    try {
      const parsed = JSON.parse(raw) as ArchiveRecord[];
      if (Array.isArray(parsed)) archive.push(...parsed);
    } catch {
      // ignore malformed shard
    }
  }

  let demandMeta: Record<string, DemandLogisticsMeta> = {};
  if (meta0) {
    try {
      const parsed = JSON.parse(meta0) as Record<string, DemandLogisticsMeta>;
      if (parsed && typeof parsed === 'object') demandMeta = parsed;
    } catch {
      // ignore
    }
  }

  let fgStock: FgStockItem[] = [];
  if (meta1) {
    try {
      const parsed = JSON.parse(meta1) as FgStockItem[];
      if (Array.isArray(parsed)) fgStock = parsed;
    } catch {
      // ignore
    }
  }

  let opsConfig: WorkspaceOpsConfig | undefined = undefined;
  if (meta2) {
    try {
      const base = createEmptyWorkspaceOpsConfig();
      const parsed = JSON.parse(meta2) as Partial<WorkspaceOpsConfig>;
      let parsedBranding: WorkspaceOpsConfig['branding'] | undefined =
        parsed.branding && typeof parsed.branding === 'object' ? parsed.branding : undefined;
      if (meta3) {
        try {
          const b = JSON.parse(meta3) as WorkspaceOpsConfig['branding'];
          if (b && typeof b === 'object') parsedBranding = b;
        } catch {
          // ignore
        }
      }
      let parsedActivity: WorkspaceOpsConfig['activityLog'] = Array.isArray(parsed.activityLog)
        ? parsed.activityLog
        : base.activityLog;
      if (meta4) {
        try {
          const a = JSON.parse(meta4) as WorkspaceOpsConfig['activityLog'];
          if (Array.isArray(a)) parsedActivity = a;
        } catch {
          // ignore
        }
      }
      opsConfig = {
        ...base,
        ...parsed,
        productionReceipts: Array.isArray(parsed.productionReceipts)
          ? parsed.productionReceipts
          : base.productionReceipts,
        millPipeline: Array.isArray(parsed.millPipeline)
          ? parsed.millPipeline
          : base.millPipeline,
        agencyRules:
          parsed.agencyRules && typeof parsed.agencyRules === 'object'
            ? parsed.agencyRules
            : base.agencyRules,
        vehicleDirectory: Array.isArray(parsed.vehicleDirectory)
          ? parsed.vehicleDirectory
          : base.vehicleDirectory,
        skuSubstitutes: Array.isArray(parsed.skuSubstitutes)
          ? parsed.skuSubstitutes
          : base.skuSubstitutes,
        materialSlocs:
          parsed.materialSlocs && typeof parsed.materialSlocs === 'object'
            ? parsed.materialSlocs
            : base.materialSlocs,
        adjacentRoutePairs: Array.isArray(parsed.adjacentRoutePairs)
          ? parsed.adjacentRoutePairs
          : base.adjacentRoutePairs,
        milkRunTemplates: Array.isArray(parsed.milkRunTemplates)
          ? parsed.milkRunTemplates
          : base.milkRunTemplates,
        activityLog: parsedActivity,
        ...(parsedBranding ? { branding: parsedBranding } : {}),
        billingSkuRates:
          parsed.billingSkuRates && typeof parsed.billingSkuRates === 'object'
            ? parsed.billingSkuRates
            : base.billingSkuRates,
        partyBillingDetails:
          parsed.partyBillingDetails && typeof parsed.partyBillingDetails === 'object'
            ? parsed.partyBillingDetails
            : base.partyBillingDetails,
        routeRateCards: Array.isArray(parsed.routeRateCards)
          ? parsed.routeRateCards
          : base.routeRateCards,
      };
    } catch {
      // ignore
    }
  }

  let botSyncState: BotCloudSyncState | undefined = undefined;
  if (meta5) {
    try {
      const parsed = JSON.parse(meta5) as BotCloudSyncState;
      if (parsed && typeof parsed === 'object') {
        botSyncState = parsed;
      }
    } catch {
      // ignore
    }
  }

  return {
    workspace: {
      workspaceId,
      name: String(ws.name || 'Dispatch Desk'),
      joinCode: String(ws.joinCode || ''),
      ownerId: String(ws.ownerId || ''),
      memberCount: Array.isArray(ws.memberUids) ? ws.memberUids.length : 1,
      lastSyncedBy: String(ws.lastSyncedBy || ''),
      updatedAtIso: timestampToIso(ws.updatedAt),
    },
    meta: {
      colorCounter: wsColor,
      defaultBagWeightKg: wsBagWeight,
      pendingShardCount: pendingCount,
      archiveShardCount: archiveCount,
    },
    data: {
      cleanedData,
      archive,
      demandMeta,
      fgStock,
      ...(opsConfig ? { opsConfig } : {}),
      ...(botSyncState ? { botSyncState } : {}),
      initialHydrationComplete: true,
    },
  };
}

export const AUTH_POLICY_DOC_PATH = 'appSettings/authPolicy';

export async function fetchGlobalAuthPolicy(): Promise<boolean | null> {
  if (typeof window !== 'undefined' && window.location.protocol === 'file:') {
    return null;
  }
  try {
    const snap = await withFirestoreRetry(
      () => getDoc(doc(db, 'appSettings', 'authPolicy')),
      1,
      true
    );
    if (!snap.exists()) return null;
    const data = snap.data();
    return typeof data?.requireLoginOnStartup === 'boolean'
      ? data.requireLoginOnStartup
      : Boolean(data?.requireLoginOnStartup);
  } catch (err) {
    const msg = err instanceof Error ? err.message.toLowerCase() : String(err).toLowerCase();
    if (msg.includes('permission')) {
      handleFirestoreError(err, OperationType.GET, AUTH_POLICY_DOC_PATH);
    }
    return null;
  }
}

export async function saveGlobalAuthPolicy(
  user: User,
  requireLoginOnStartup: boolean
): Promise<void> {
  if (isCloudWritePaused()) {
    throw new CloudQuotaExceededError();
  }
  const ref = doc(db, 'appSettings', 'authPolicy');
  const payload = {
    requireLoginOnStartup: Boolean(requireLoginOnStartup),
    updatedBy: user.uid,
    updatedAt: serverTimestamp(),
  };
  try {
    await withFirestoreRetry(async () => {
      const snap = await getDoc(ref);
      if (snap.exists()) {
        await updateDoc(ref, payload);
      } else {
        await setDoc(ref, payload);
      }
    });
  } catch (err) {
    if (isQuotaExceededFirestoreError(err)) {
      await pauseCloudWritesOnQuotaAsync();
      throw new CloudQuotaExceededError();
    }
    handleFirestoreError(err, OperationType.WRITE, AUTH_POLICY_DOC_PATH);
  }
}

