import { getApp, getApps, initializeApp } from 'firebase/app';
import {
  createUserWithEmailAndPassword,
  EmailAuthProvider,
  getAuth,
  GoogleAuthProvider,
  reauthenticateWithCredential,
  reload,
  sendEmailVerification,
  sendPasswordResetEmail,
  signInWithEmailAndPassword,
  signInWithPopup,
  signOut,
  updatePassword,
  updateProfile,
  User,
} from 'firebase/auth';
import {
  disableNetwork,
  doc,
  enableNetwork,
  getDocFromServer,
  getFirestore,
  initializeFirestore,
  memoryLocalCache,
} from 'firebase/firestore';
import firebaseConfig from '../firebase-applet-config.json';

const app = getApps().length > 0 ? getApp() : initializeApp(firebaseConfig);

function clearLegacyFirestoreIndexedDb(): void {
  if (typeof window === 'undefined' || typeof indexedDB === 'undefined') return;
  try {
    const idbAny = indexedDB as IDBFactory & {
      databases?: () => Promise<Array<{ name?: string }>>;
    };
    if (typeof idbAny.databases === 'function') {
      void idbAny
        .databases()
        .then((list) => {
          for (const entry of list || []) {
            if (entry?.name && entry.name.startsWith('firestore/')) {
              try {
                indexedDB.deleteDatabase(entry.name);
              } catch {
                // Ignore delete failures
              }
            }
          }
        })
        .catch(() => {});
    }
  } catch {
    // Ignore unsupported environments
  }
}

clearLegacyFirestoreIndexedDb();

function createResilientFirestore() {
  if (typeof window === 'undefined') {
    return getFirestore(app, firebaseConfig.firestoreDatabaseId);
  }
  try {
    return initializeFirestore(
      app,
      {
        localCache: memoryLocalCache(),
        experimentalAutoDetectLongPolling: true,
      },
      firebaseConfig.firestoreDatabaseId
    );
  } catch {
    return getFirestore(app, firebaseConfig.firestoreDatabaseId);
  }
}

export function hasActiveFirestoreQuotaPause(): boolean {
  if (typeof window === 'undefined') return false;
  try {
    const raw =
      window.localStorage.getItem('gaadidispatch_cloud_quota_paused_until_v2') ||
      window.localStorage.getItem('gaadidispatch_cloud_quota_paused_until_v1');
    const parsed = raw ? Number(raw) : 0;
    return Number.isFinite(parsed) && parsed > Date.now();
  } catch {
    return false;
  }
}

export const db = createResilientFirestore();

let firestoreNetworkPaused = false;

export async function haltFirestoreWriteBackoff(): Promise<void> {
  if (firestoreNetworkPaused) return;
  firestoreNetworkPaused = true;
  await disableNetwork(db).catch(() => {});
}

export async function resumeFirestoreNetwork(force = false): Promise<void> {
  if (!firestoreNetworkPaused) return;
  if (!force && hasActiveFirestoreQuotaPause()) return;
  firestoreNetworkPaused = false;
  await enableNetwork(db).catch(() => {});
}
export const auth = getAuth(app);
export const FIREBASE_PROJECT_ID = firebaseConfig.projectId;
export const FIREBASE_DATABASE_ID = firebaseConfig.firestoreDatabaseId;
export const FIRESTORE_QUOTA_UPGRADE_URL = `https://console.firebase.google.com/project/${FIREBASE_PROJECT_ID}/firestore/databases/${FIREBASE_DATABASE_ID}/data?openUpgradeDialog=true`;

const googleProvider = new GoogleAuthProvider();
googleProvider.setCustomParameters({ prompt: 'select_account' });

export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

export interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId: string | undefined;
    email: string | null | undefined;
    emailVerified: boolean | undefined;
    isAnonymous: boolean | undefined;
    tenantId: string | null | undefined;
    providerInfo: Array<{
      providerId: string;
      displayName: string | null;
      email: string | null;
      photoUrl: string | null;
    }>;
  };
}

export class CloudOfflineError extends Error {
  readonly isOffline = true;
  constructor(message = 'Cloud temporarily offline — local browser desk me kaam continue hai.') {
    super(message);
    this.name = 'CloudOfflineError';
  }
}

export class CloudQuotaExceededError extends Error {
  readonly isQuotaExceeded = true;
  constructor(
    message = 'Firestore free daily write quota limit exceeded. Auto-sync temporarily paused; local browser desk is 100% safe and cloud quota resets daily at midnight Pacific time.'
  ) {
    super(message);
    this.name = 'CloudQuotaExceededError';
  }
}

export function isQuotaExceededFirestoreError(error: unknown): boolean {
  if (error instanceof CloudQuotaExceededError) return true;
  const code =
    typeof error === 'object' && error !== null && 'code' in error
      ? String((error as { code?: unknown }).code || '').toLowerCase()
      : '';
  const msg = (error instanceof Error ? error.message : String(error || '')).toLowerCase();
  return (
    code === 'resource-exhausted' ||
    code === 'firestore/resource-exhausted' ||
    msg.includes('resource-exhausted') ||
    msg.includes('quota limit exceeded') ||
    msg.includes('quota exceeded')
  );
}

export function isTransientOfflineFirestoreError(error: unknown): boolean {
  if (error instanceof CloudOfflineError) return true;
  const code =
    typeof error === 'object' && error !== null && 'code' in error
      ? String((error as { code?: unknown }).code || '').toLowerCase()
      : '';
  const msg = (error instanceof Error ? error.message : String(error || '')).toLowerCase();
  return (
    code === 'unavailable' ||
    code === 'firestore/unavailable' ||
    msg.includes('client is offline') ||
    msg.includes('failed to get document because the client is offline') ||
    msg.includes('could not reach cloud firestore backend') ||
    msg.includes('network-request-failed')
  );
}

export function isFirestoreInternalAssertionError(error: unknown): boolean {
  const msg = (error instanceof Error ? error.message : String(error || '')).toLowerCase();
  return (
    msg.includes('internal assertion failed') ||
    msg.includes('unexpected state (id: b815)') ||
    msg.includes('unexpected state (id: ca9)')
  );
}

export async function withFirestoreRetry<T>(
  fn: () => Promise<T>,
  maxRetries = 2,
  allowDuringQuotaPause = false
): Promise<T> {
  let lastError: unknown;
  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    if (!allowDuringQuotaPause && hasActiveFirestoreQuotaPause()) {
      throw new CloudQuotaExceededError();
    }
    try {
      return await fn();
    } catch (err) {
      lastError = err;
      if (isFirestoreInternalAssertionError(err)) {
        throw err;
      }
      if (isQuotaExceededFirestoreError(err)) {
        throw err;
      }
      if (!isTransientOfflineFirestoreError(err)) {
        throw err;
      }
      if (typeof navigator !== 'undefined' && navigator.onLine === false) {
        throw err;
      }
      if (attempt < maxRetries) {
        await resumeFirestoreNetwork(true);
        await new Promise((resolve) => setTimeout(resolve, 1100 * (attempt + 1)));
      }
    }
  }
  throw lastError;
}

export function handleFirestoreError(
  error: unknown,
  operationType: OperationType,
  path: string | null
): never {
  if (isQuotaExceededFirestoreError(error)) {
    throw new CloudQuotaExceededError();
  }
  if (isTransientOfflineFirestoreError(error)) {
    throw new CloudOfflineError(
      'Cloud Firestore temporarily unreachable — local browser desk me kaam safe hai aur online hote hi auto-sync hoga.'
    );
  }
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo:
        auth.currentUser?.providerData.map((provider) => ({
          providerId: provider.providerId,
          displayName: provider.displayName,
          email: provider.email,
          photoUrl: provider.photoURL,
        })) || [],
    },
    operationType,
    path,
  };
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

function assertCloudAuthSupported(): void {
  if (typeof window !== 'undefined' && window.location.protocol === 'file:') {
    throw new Error(
      'Offline standalone .html file se Cloud Login nahi chalta — local workspace, Print/PDF, Excel aur QR sab offline kaam karte hain.'
    );
  }
}

export function formatFirebaseAuthError(err: unknown): string {
  const code =
    typeof err === 'object' && err !== null && 'code' in err
      ? String((err as { code?: unknown }).code || '')
      : '';
  const rawMsg = err instanceof Error ? err.message : String(err || '');

  switch (code) {
    case 'auth/operation-not-allowed':
      return `Firebase Console me Email/Password sign-in abhi ON nahi hai (Project: ${FIREBASE_PROJECT_ID}). Firebase Console -> Authentication -> Sign-in method -> Email/Password enable karein, ya Google Sign-In use karein.`;
    case 'auth/invalid-credential':
    case 'auth/wrong-password':
    case 'auth/user-not-found':
      return 'Email ya Password galat hai. Sahi credentials daalein ya Forgot Password use karein.';
    case 'auth/email-already-in-use':
      return 'Yeh email pehle se registered hai. Current User tab se Sign In karein ya Forgot Password use karein.';
    case 'auth/weak-password':
      return 'Password kam se kam 6 characters ka strong password rakhein.';
    case 'auth/invalid-email':
      return 'Valid email address daalein (e.g. name@company.com).';
    case 'auth/too-many-requests':
      return 'Bahut zyada failed attempts hue hain. Thodi der baad try karein ya Forgot Password karein.';
    case 'auth/requires-recent-login':
      return 'Security ke liye password badalne se pehle apna current password daal kar verify karein.';
    case 'auth/popup-closed-by-user':
      return 'Google Sign-In popup band ho gaya. Dobara click karke complete karein.';
    case 'auth/network-request-failed':
      return 'Internet connection check karein — auth server unreachable hai.';
    default:
      return rawMsg || 'Authentication failed. Please try again.';
  }
}

export async function signInWithGoogle(): Promise<User> {
  assertCloudAuthSupported();
  try {
    const cred = await signInWithPopup(auth, googleProvider);
    return cred.user;
  } catch (err) {
    if (typeof window !== 'undefined' && window.GaadiAndroidBridge) {
      const code = String((err as { code?: unknown })?.code || '');
      if (
        code === 'auth/popup-blocked' ||
        code === 'auth/popup-closed-by-user' ||
        code === 'auth/operation-not-supported-in-this-environment' ||
        code === 'auth/unauthorized-domain'
      ) {
        throw new Error(
          'Android App (.apk) me Google Popup login block hota hai — kripya upar Email & Password se Sign In karein (Email login 100% chalta hai).'
        );
      }
    }
    throw new Error(formatFirebaseAuthError(err));
  }
}

export async function signInWithEmail(email: string, password: string): Promise<User> {
  assertCloudAuthSupported();
  try {
    const cred = await signInWithEmailAndPassword(auth, email.trim(), password);
    return cred.user;
  } catch (err) {
    throw new Error(formatFirebaseAuthError(err));
  }
}

export async function registerNewUserWithEmail(
  displayName: string,
  email: string,
  password: string
): Promise<User> {
  assertCloudAuthSupported();
  try {
    const cred = await createUserWithEmailAndPassword(auth, email.trim(), password);
    const cleanName = displayName.trim().slice(0, 120);
    if (cleanName) {
      await updateProfile(cred.user, { displayName: cleanName });
    }
    try {
      await sendEmailVerification(cred.user);
    } catch {
      // Verification send failure shouldn't lose created user reference
    }
    return cred.user;
  } catch (err) {
    throw new Error(formatFirebaseAuthError(err));
  }
}

export async function sendForgotPasswordEmail(email: string): Promise<void> {
  assertCloudAuthSupported();
  try {
    await sendPasswordResetEmail(auth, email.trim());
  } catch (err) {
    throw new Error(formatFirebaseAuthError(err));
  }
}

export async function changeCurrentUserPassword(
  currentPassword: string,
  newPassword: string
): Promise<void> {
  assertCloudAuthSupported();
  const user = auth.currentUser;
  if (!user || !user.email) {
    throw new Error('Password change karne ke liye pehle Email/Password se Sign In hona zaroori hai.');
  }
  try {
    const cred = EmailAuthProvider.credential(user.email, currentPassword);
    await reauthenticateWithCredential(user, cred);
    await updatePassword(user, newPassword);
  } catch (err) {
    throw new Error(formatFirebaseAuthError(err));
  }
}

export async function resendVerificationEmail(): Promise<void> {
  assertCloudAuthSupported();
  const user = auth.currentUser;
  if (!user) throw new Error('Koi active user signed in nahi hai.');
  try {
    await sendEmailVerification(user);
  } catch (err) {
    throw new Error(formatFirebaseAuthError(err));
  }
}

export async function refreshCurrentAuthUser(): Promise<User | null> {
  assertCloudAuthSupported();
  const user = auth.currentUser;
  if (!user) return null;
  await reload(user);
  return auth.currentUser;
}

export async function updateCurrentUserDisplayName(displayName: string): Promise<void> {
  assertCloudAuthSupported();
  const user = auth.currentUser;
  if (!user) throw new Error('No user signed in.');
  const clean = displayName.trim().slice(0, 120);
  if (!clean) throw new Error('Display name khali nahi ho sakta.');
  await updateProfile(user, { displayName: clean });
}

export async function signOutUser(): Promise<void> {
  await signOut(auth);
}

async function probeFirestoreConfigReachable(): Promise<'reachable' | 'misconfigured' | 'network_error'> {
  if (typeof fetch !== 'function') return 'network_error';
  if (!FIREBASE_PROJECT_ID || !FIREBASE_DATABASE_ID || !firebaseConfig.apiKey) {
    return 'misconfigured';
  }
  const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timer = controller ? setTimeout(() => controller.abort(), 5000) : null;
  try {
    const url = `https://firestore.googleapis.com/v1/projects/${encodeURIComponent(
      FIREBASE_PROJECT_ID
    )}/databases/${encodeURIComponent(
      FIREBASE_DATABASE_ID
    )}/documents/appSettings/authPolicy?key=${encodeURIComponent(firebaseConfig.apiKey)}`;
    const res = await fetch(url, {
      method: 'GET',
      cache: 'no-store',
      signal: controller ? controller.signal : undefined,
    });
    if (res.status === 200 || res.status === 401 || res.status === 403) {
      return 'reachable';
    }
    if (res.status === 400 || res.status === 404) {
      const body = await res.text().catch(() => '');
      if (
        body.toLowerCase().includes('database') ||
        body.toLowerCase().includes('project') ||
        body.toLowerCase().includes('api key')
      ) {
        return 'misconfigured';
      }
      return 'reachable';
    }
    return 'network_error';
  } catch {
    return 'network_error';
  } finally {
    if (timer) clearTimeout(timer);
  }
}

async function testConnection(attempt = 0): Promise<void> {
  if (typeof window !== 'undefined' && window.location.protocol === 'file:') {
    return;
  }
  if (hasActiveFirestoreQuotaPause()) {
    return;
  }
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    if (typeof window !== 'undefined') {
      window.addEventListener(
        'online',
        () => {
          void testConnection(0);
        },
        { once: true }
      );
    }
    return;
  }
  if (typeof document !== 'undefined' && document.visibilityState === 'hidden') {
    const onVisible = () => {
      if (document.visibilityState === 'visible') {
        document.removeEventListener('visibilitychange', onVisible);
        void testConnection(attempt);
      }
    };
    document.addEventListener('visibilitychange', onVisible);
    return;
  }

  try {
    await getDocFromServer(doc(db, 'test', 'connection'));
  } catch (error) {
    if (isQuotaExceededFirestoreError(error) || hasActiveFirestoreQuotaPause()) {
      return;
    }
    if (isTransientOfflineFirestoreError(error)) {
      if (attempt < 2 && (typeof navigator === 'undefined' || navigator.onLine)) {
        await enableNetwork(db).catch(() => {});
        await new Promise((resolve) => setTimeout(resolve, 2500));
        return testConnection(attempt + 1);
      }
      if (typeof navigator === 'undefined' || navigator.onLine) {
        const restStatus = await probeFirestoreConfigReachable();
        if (restStatus === 'misconfigured') {
          console.error('Please check your Firebase configuration.');
        } else if (restStatus === 'reachable') {
          await enableNetwork(db).catch(() => {});
        }
      }
    }
  }
}

void testConnection();
