import { User } from 'firebase/auth';
import {
  arrayUnion,
  deleteDoc,
  doc,
  getDoc,
  onSnapshot,
  serverTimestamp,
  setDoc,
  Timestamp,
  Unsubscribe,
  updateDoc,
} from 'firebase/firestore';
import { db, handleFirestoreError, OperationType } from '../firebase';
import {
  ArchiveRecord,
  CleanedOrderRow,
  CloudWorkspaceInfo,
  DemandLogisticsMeta,
  FgStockItem,
  WorkspaceOpsConfig,
} from '../types/demand';
import { createEmptyWorkspaceOpsConfig } from './opsEngine';

const MAX_SHARD_CHARS = 340_000;
const MAX_SHARDS = 20;

export interface SyncedWorkspacePayload {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  fgStock: FgStockItem[];
  opsConfig?: WorkspaceOpsConfig;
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

function serializeOpsConfigSafely(cfg: WorkspaceOpsConfig, maxChars = 440_000): string {
  let json = JSON.stringify(cfg);
  if (json.length <= maxChars) return json;
  let working: WorkspaceOpsConfig = {
    ...cfg,
    activityLog: cfg.activityLog.slice(0, 40),
  };
  json = JSON.stringify(working);
  if (json.length <= maxChars) return json;
  working = { ...working, activityLog: [] };
  json = JSON.stringify(working);
  if (json.length <= maxChars) return json;
  working = {
    ...working,
    millPipeline: working.millPipeline.filter((b) => b.status !== 'READY' && b.status !== 'CANCELLED'),
    productionReceipts: working.productionReceipts.slice(0, 80),
  };
  return JSON.stringify(working);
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
      (approxLen + serialized.length + 1 > MAX_SHARD_CHARS || batch.length >= 900)
    ) {
      chunks.push({ json: JSON.stringify(batch), count: batch.length });
      batch = [];
      approxLen = 2;
      if (chunks.length >= MAX_SHARDS - 1) break;
    }
    batch.push(item);
    approxLen += serialized.length + 1;
  }

  if (batch.length > 0 && chunks.length < MAX_SHARDS) {
    chunks.push({ json: JSON.stringify(batch), count: batch.length });
  }

  return chunks;
}

async function upsertShard(
  workspaceId: string,
  shardId: string,
  shardType: 'pending' | 'archive' | 'meta',
  shardIndex: number,
  itemCount: number,
  payloadJson: string,
  uid: string
): Promise<void> {
  const ref = doc(db, 'workspaces', workspaceId, 'shards', shardId);
  const path = `workspaces/${workspaceId}/shards/${shardId}`;
  const safePayload = payloadJson.length <= 450000 ? payloadJson : serializeBoundedJson(payloadJson, 445000);
  try {
    const snap = await getDoc(ref);
    if (snap.exists()) {
      await updateDoc(ref, {
        itemCount: Math.min(1000, Math.max(0, Math.floor(itemCount))),
        payloadJson: safePayload,
        updatedBy: uid,
        updatedAt: serverTimestamp(),
      });
    } else {
      await setDoc(ref, {
        shardType,
        shardIndex,
        itemCount: Math.min(1000, Math.max(0, Math.floor(itemCount))),
        payloadJson: safePayload,
        updatedBy: uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, path);
  }
}

export async function pushWorkspaceStateToCloud(
  user: User,
  workspaceId: string,
  payload: SyncedWorkspacePayload,
  prevPendingShardCount = 0,
  prevArchiveShardCount = 0
): Promise<{ pendingShardCount: number; archiveShardCount: number }> {
  const pendingShards = chunkArrayIntoJsonShards(payload.cleanedData);
  const archiveShards = chunkArrayIntoJsonShards(payload.archive);
  const metaJson = JSON.stringify(payload.demandMeta || {});
  const metaCount = Object.keys(payload.demandMeta || {}).length;

  for (let i = 0; i < pendingShards.length; i++) {
    await upsertShard(
      workspaceId,
      `pending_${i}`,
      'pending',
      i,
      pendingShards[i].count,
      pendingShards[i].json,
      user.uid
    );
  }
  for (let i = pendingShards.length; i < prevPendingShardCount; i++) {
    try {
      await deleteDoc(doc(db, 'workspaces', workspaceId, 'shards', `pending_${i}`));
    } catch {
      // Ignore missing stale shard
    }
  }

  for (let i = 0; i < archiveShards.length; i++) {
    await upsertShard(
      workspaceId,
      `archive_${i}`,
      'archive',
      i,
      archiveShards[i].count,
      archiveShards[i].json,
      user.uid
    );
  }
  for (let i = archiveShards.length; i < prevArchiveShardCount; i++) {
    try {
      await deleteDoc(doc(db, 'workspaces', workspaceId, 'shards', `archive_${i}`));
    } catch {
      // Ignore missing stale shard
    }
  }

  const fgJson = JSON.stringify(payload.fgStock || []);
  const fgCount = Math.min(1000, (payload.fgStock || []).length);

  await upsertShard(workspaceId, 'meta_0', 'meta', 0, metaCount, metaJson, user.uid);
  await upsertShard(workspaceId, 'meta_1', 'meta', 1, fgCount, fgJson, user.uid);

  if (payload.opsConfig) {
    const opsJson = serializeOpsConfigSafely(payload.opsConfig, 440_000);
    const opsCount = Math.min(
      1000,
      (payload.opsConfig.productionReceipts?.length || 0) +
        (payload.opsConfig.millPipeline?.length || 0) +
        (payload.opsConfig.vehicleDirectory?.length || 0)
    );
    await upsertShard(workspaceId, 'meta_2', 'meta', 2, opsCount, opsJson, user.uid);
  }

  const wsRef = doc(db, 'workspaces', workspaceId);
  try {
    await updateDoc(wsRef, {
      colorCounter: Math.max(0, Math.min(10000000, Math.floor(payload.colorCounter))),
      defaultBagWeightKg: Math.max(0.1, Math.min(5000, Number(payload.defaultBagWeightKg) || 50)),
      pendingShardCount: pendingShards.length,
      archiveShardCount: archiveShards.length,
      lastSyncedBy: sanitizeDisplayName(user),
      updatedAt: serverTimestamp(),
    });
  } catch (err) {
    handleFirestoreError(err, OperationType.UPDATE, `workspaces/${workspaceId}`);
  }

  return {
    pendingShardCount: pendingShards.length,
    archiveShardCount: archiveShards.length,
  };
}

export async function hardResetCloudWorkspace(
  user: User,
  workspaceId: string,
  prevPendingShardCount = 0,
  prevArchiveShardCount = 0
): Promise<void> {
  const maxPending = Math.max(prevPendingShardCount, 5);
  const maxArchive = Math.max(prevArchiveShardCount, 5);

  const shardIdsToDelete: string[] = ['meta_0', 'meta_1', 'meta_2'];
  for (let i = 0; i < maxPending; i++) shardIdsToDelete.push(`pending_${i}`);
  for (let i = 0; i < maxArchive; i++) shardIdsToDelete.push(`archive_${i}`);

  await Promise.all(
    shardIdsToDelete.map(async (shardId) => {
      try {
        await deleteDoc(doc(db, 'workspaces', workspaceId, 'shards', shardId));
      } catch {
        // Ignore if shard did not exist
      }
    })
  );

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
  } catch (err) {
    handleFirestoreError(err, OperationType.UPDATE, `workspaces/${workspaceId}`);
  }
}

export async function bootstrapUserWorkspace(
  user: User,
  initialLocalData: SyncedWorkspacePayload
): Promise<{
  workspace: CloudWorkspaceInfo;
  isBrandNew: boolean;
}> {
  const userRef = doc(db, 'users', user.uid);
  const displayName = sanitizeDisplayName(user);
  const email = sanitizeEmail(user);

  let activeWorkspaceId = '';
  try {
    const userSnap = await getDoc(userRef);
    if (userSnap.exists()) {
      const data = userSnap.data();
      activeWorkspaceId = typeof data.activeWorkspaceId === 'string' ? data.activeWorkspaceId : '';
    }
  } catch (err) {
    handleFirestoreError(err, OperationType.GET, `users/${user.uid}`);
  }

  // If user already has an active workspace, verify it still exists and is readable
  if (activeWorkspaceId) {
    try {
      const wsSnap = await getDoc(doc(db, 'workspaces', activeWorkspaceId));
      if (wsSnap.exists()) {
        const ws = wsSnap.data();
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
          isBrandNew: false,
        };
      }
    } catch {
      // Fall through and create fresh personal workspace
    }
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

  try {
    const existingUser = await getDoc(userRef);
    if (existingUser.exists()) {
      await updateDoc(userRef, {
        displayName,
        email,
        activeWorkspaceId: workspaceId,
        updatedAt: serverTimestamp(),
      });
    } else {
      await setDoc(userRef, {
        uid: user.uid,
        displayName,
        email,
        activeWorkspaceId: workspaceId,
        role: 'operator',
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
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
    isBrandNew: true,
  };
}

export async function joinWorkspaceByCode(
  user: User,
  rawJoinCode: string
): Promise<CloudWorkspaceInfo> {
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
  const userSnap = await getDoc(userRef);
  if (userSnap.exists()) {
    await updateDoc(userRef, {
      activeWorkspaceId: workspaceId,
      updatedAt: serverTimestamp(),
    });
  } else {
    await setDoc(userRef, {
      uid: user.uid,
      displayName,
      email: sanitizeEmail(user),
      activeWorkspaceId: workspaceId,
      role: 'operator',
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
  }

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
  let wsLoaded = false;
  let expectedPending = 0;
  let expectedArchive = 0;
  let hydrationSignaled = false;

  const isHydratedNow = (): boolean => {
    if (!wsLoaded || !metaLoaded || !fgStockLoaded || !opsConfigLoaded) return false;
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
    type: 'pending' | 'archive' | 'meta' | 'fg_stock' | 'ops_config',
    idx: number
  ) => {
    if (shardUnsubs.has(shardId)) return;
    const unsub = onSnapshot(
      doc(db, 'workspaces', workspaceId, 'shards', shardId),
      (snap) => {
        if (!snap.exists()) {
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
          }
          return;
        }
        const rawJson = String(snap.data().payloadJson || '');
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
            const merged: WorkspaceOpsConfig = {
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
              supervisorPin:
                typeof parsed.supervisorPin === 'string'
                  ? parsed.supervisorPin
                  : base.supervisorPin,
            };
            const hydrated = !hydrationSignaled && isHydratedNow();
            if (hydrated) hydrationSignaled = true;
            callbacks.onDataLoaded({
              opsConfig: merged,
              initialHydrationComplete: hydrated || hydrationSignaled,
            });
          }
        } catch {
          if (type === 'pending') loadedPendingIdx.add(idx);
          else if (type === 'archive') loadedArchiveIdx.add(idx);
          else if (type === 'meta') metaLoaded = true;
          else if (type === 'fg_stock') fgStockLoaded = true;
          else if (type === 'ops_config') opsConfigLoaded = true;
          checkSignalHydration();
        }
      },
      (err) => {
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

  // Always subscribe to meta_0, meta_1 (FG Stock), and meta_2 (Ops & Pipeline Config)
  ensureShardSub('meta_0', 'meta', 0);
  ensureShardSub('meta_1', 'fg_stock', 1);
  ensureShardSub('meta_2', 'ops_config', 2);

  const wsUnsub = onSnapshot(
    doc(db, 'workspaces', workspaceId),
    (snap) => {
      if (!snap.exists()) return;
      wsLoaded = true;
      const ws = snap.data();
      const pendingCount = Math.max(0, Math.min(MAX_SHARDS, Number(ws.pendingShardCount) || 0));
      const archiveCount = Math.max(0, Math.min(MAX_SHARDS, Number(ws.archiveShardCount) || 0));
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
          colorCounter: Number(ws.colorCounter) || 0,
          defaultBagWeightKg: Number(ws.defaultBagWeightKg) || 50,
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
          }
        } else if (sid.startsWith('archive_')) {
          const idx = Number(sid.slice(8));
          if (!Number.isNaN(idx) && idx >= archiveCount) {
            unsubFn();
            shardUnsubs.delete(sid);
            archiveBuffers.delete(idx);
            loadedArchiveIdx.delete(idx);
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
