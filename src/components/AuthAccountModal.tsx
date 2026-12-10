import React, { useEffect, useMemo, useState } from 'react';
import { User } from 'firebase/auth';
import {
  Activity,
  AlertTriangle,
  Check,
  CheckCircle2,
  Cloud,
  Copy,
  Database,
  Eye,
  EyeOff,
  KeyRound,
  Lock,
  LogIn,
  LogOut,
  Mail,
  RefreshCw,
  Shield,
  ShieldAlert,
  ShieldCheck,
  Trash2,
  Unlock,
  UserCheck,
  UserPlus,
  Users,
  X,
} from 'lucide-react';
import { FIREBASE_PROJECT_ID } from '../firebase';
import { CloudWorkspaceInfo, SheetTabId } from '../types/demand';
import { copyTextToClipboard } from '../utils/clipboard';
import {
  adminDeleteUserProfile,
  adminUpdateUserAccess,
  AppUserProfile,
  BOOTSTRAPPED_ADMIN_EMAIL,
  listAllUserProfiles,
  listAllWorkspacesAdmin,
  UserAccountStatus,
  UserRole,
} from '../utils/cloudSync';

export type AuthModalTab = 'login' | 'signup' | 'forgot' | 'profile';

export interface AppHealthSnapshot {
  cleanedRowsCount: number;
  missingNestleRoutesCount: number;
  archiveRecordsCount: number;
  archiveDemandsCount: number;
  fgStockItemsCount: number;
  negativeStockCount: number;
  productionReceiptsCount: number;
  pendingPipelineCount: number;
  backupsCount: number;
  storageUsedKb: number;
  watchActive: boolean;
  cloudConnected: boolean;
  cloudJoinCode: string;
  lastFileName: string;
}

interface AuthAccountModalProps {
  open: boolean;
  isStartupGate?: boolean;
  requireLoginOnStartup: boolean;
  initialTab?: AuthModalTab;
  firebaseUser: User | null;
  userProfile: AppUserProfile | null;
  cloudWorkspace: CloudWorkspaceInfo | null;
  authBusy: boolean;
  isAdmin: boolean;
  onClose: () => void;
  onContinueOffline?: () => void;
  onSignInGoogle: () => Promise<void>;
  onSignInEmail: (email: string, password: string) => Promise<void>;
  onRegisterNewUser: (displayName: string, email: string, password: string) => Promise<void>;
  onSendForgotPassword: (email: string) => Promise<void>;
  onChangePassword: (currentPassword: string, newPassword: string) => Promise<void>;
  onUpdateDisplayName: (nextName: string) => Promise<void>;
  onResendVerification: () => Promise<void>;
  onRefreshVerification: () => Promise<void>;
  onSignOut: () => Promise<void>;
  onOpenAdminConsole: () => void;
  onOpenCloudSync: () => void;
  brandName?: string;
}

export const AuthAccountModal: React.FC<AuthAccountModalProps> = ({
  open,
  isStartupGate = false,
  requireLoginOnStartup,
  initialTab = 'login',
  firebaseUser,
  userProfile,
  cloudWorkspace,
  authBusy,
  isAdmin,
  onClose,
  onContinueOffline,
  onSignInGoogle,
  onSignInEmail,
  onRegisterNewUser,
  onSendForgotPassword,
  onChangePassword,
  onUpdateDisplayName,
  onResendVerification,
  onRefreshVerification,
  onSignOut,
  onOpenAdminConsole,
  onOpenCloudSync,
  brandName,
}) => {
  const [activeTab, setActiveTab] = useState<AuthModalTab>(
    firebaseUser ? 'profile' : initialTab
  );
  const [loginEmail, setLoginEmail] = useState('');
  const [loginPassword, setLoginPassword] = useState('');
  const [showLoginPwd, setShowLoginPwd] = useState(false);

  const [signupName, setSignupName] = useState('');
  const [signupEmail, setSignupEmail] = useState('');
  const [signupPassword, setSignupPassword] = useState('');
  const [signupConfirm, setSignupConfirm] = useState('');
  const [showSignupPwd, setShowSignupPwd] = useState(false);

  const [forgotEmail, setForgotEmail] = useState('');
  const [forgotSentTo, setForgotSentTo] = useState('');

  const [editName, setEditName] = useState('');
  const [currPwd, setCurrPwd] = useState('');
  const [newPwd, setNewPwd] = useState('');
  const [confirmNewPwd, setConfirmNewPwd] = useState('');
  const [showProfilePwd, setShowProfilePwd] = useState(false);

  const [localError, setLocalError] = useState('');
  const [localSuccess, setLocalSuccess] = useState('');

  const isFileProtocol =
    typeof window !== 'undefined' && window.location.protocol === 'file:';

  useEffect(() => {
    if (!open) return;
    setLocalError('');
    setLocalSuccess('');
    setForgotSentTo('');
    if (firebaseUser) {
      setActiveTab(initialTab === 'forgot' ? 'forgot' : 'profile');
      setEditName(firebaseUser.displayName || userProfile?.displayName || '');
      setForgotEmail(firebaseUser.email || '');
    } else {
      setActiveTab(initialTab === 'profile' ? 'login' : initialTab);
    }
  }, [open, firebaseUser, initialTab, userProfile?.displayName]);

  if (!open) return null;

  const hasPasswordProvider = Boolean(
    firebaseUser?.providerData.some((p) => p.providerId === 'password')
  );

  const handleLoginSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setLocalError('');
    setLocalSuccess('');
    if (!loginEmail.trim() || !loginPassword) {
      setLocalError('Email aur Password dono enter karein.');
      return;
    }
    try {
      await onSignInEmail(loginEmail.trim(), loginPassword);
      setLoginPassword('');
      setLocalSuccess('Signed in successfully!');
    } catch (err) {
      setLocalError(err instanceof Error ? err.message : 'Login failed.');
    }
  };

  const handleSignupSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setLocalError('');
    setLocalSuccess('');
    if (!signupName.trim()) {
      setLocalError('Apna Full Name / Operator Name daalein.');
      return;
    }
    if (!signupEmail.trim()) {
      setLocalError('Valid Email address daalein.');
      return;
    }
    if (signupPassword.length < 6) {
      setLocalError('Password kam se kam 6 characters ka hona chahiye.');
      return;
    }
    if (signupPassword !== signupConfirm) {
      setLocalError('Password aur Confirm Password match nahi kar rahe.');
      return;
    }
    try {
      await onRegisterNewUser(signupName.trim(), signupEmail.trim(), signupPassword);
      setSignupPassword('');
      setSignupConfirm('');
      setLocalSuccess(
        'New User account ban gaya! Verification email bhej diya gaya hai — inbox/spam check karke link click karein.'
      );
      setActiveTab('profile');
    } catch (err) {
      setLocalError(err instanceof Error ? err.message : 'Account create nahi ho saka.');
    }
  };

  const handleForgotSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setLocalError('');
    setLocalSuccess('');
    if (!forgotEmail.trim()) {
      setLocalError('Apna registered Email address enter karein.');
      return;
    }
    try {
      await onSendForgotPassword(forgotEmail.trim());
      setForgotSentTo(forgotEmail.trim());
      setLocalSuccess(
        `Password reset email ${forgotEmail.trim()} par bhej diya gaya hai. Inbox aur Spam folder check karein.`
      );
    } catch (err) {
      setLocalError(err instanceof Error ? err.message : 'Reset email send nahi ho saka.');
    }
  };

  const handleChangePasswordSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setLocalError('');
    setLocalSuccess('');
    if (!currPwd || !newPwd) {
      setLocalError('Current Password aur New Password dono bharein.');
      return;
    }
    if (newPwd.length < 6) {
      setLocalError('New Password kam se kam 6 characters ka rakhein.');
      return;
    }
    if (newPwd !== confirmNewPwd) {
      setLocalError('New Password aur Confirm Password match nahi karte.');
      return;
    }
    try {
      await onChangePassword(currPwd, newPwd);
      setCurrPwd('');
      setNewPwd('');
      setConfirmNewPwd('');
      setLocalSuccess('Password successfully change / reset ho gaya!');
    } catch (err) {
      setLocalError(err instanceof Error ? err.message : 'Password change failed.');
    }
  };

  const handleSaveName = async (e: React.FormEvent) => {
    e.preventDefault();
    setLocalError('');
    setLocalSuccess('');
    if (!editName.trim()) {
      setLocalError('Display name khali nahi ho sakta.');
      return;
    }
    try {
      await onUpdateDisplayName(editName.trim());
      setLocalSuccess('Display Name update ho gaya.');
    } catch (err) {
      setLocalError(err instanceof Error ? err.message : 'Name update nahi ho saka.');
    }
  };

  const roleBadgeClass =
    userProfile?.role === 'admin' || isAdmin
      ? 'bg-purple-100 text-purple-900 border-purple-300'
      : userProfile?.role === 'supervisor'
      ? 'bg-blue-100 text-blue-900 border-blue-300'
      : 'bg-slate-100 text-slate-800 border-slate-300';

  return (
    <div
      className={`fixed inset-0 z-50 flex items-center justify-center p-3 sm:p-4 ${
        isStartupGate
          ? 'bg-slate-950/95 backdrop-blur-md'
          : 'bg-slate-900/70 backdrop-blur-[2px]'
      }`}
    >
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-xl max-h-[92vh] flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-5 py-4 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-9 h-9 rounded-lg bg-blue-700 text-white flex items-center justify-center shrink-0">
              <KeyRound className="w-4 h-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-base font-bold text-slate-900 truncate">
                {isStartupGate
                  ? `${(brandName || '').trim() || 'GaadiDispatch'} User Login`
                  : firebaseUser
                  ? 'Current User, Password Reset & Security'
                  : 'User Login, New Account & Password Reset'}
              </h2>
              <p className="text-xs text-slate-500 truncate">
                {firebaseUser
                  ? `${firebaseUser.email || 'Signed In'} · ${
                      firebaseUser.emailVerified ? 'Verified' : 'Verification Pending'
                    }`
                  : 'Sign In, New User Register, Forgot Password & Admin Access'}
              </p>
            </div>
          </div>

          {!isStartupGate && (
            <button
              type="button"
              onClick={onClose}
              aria-label="Close User Login Modal"
              className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-200/70 rounded-lg transition-colors"
            >
              <X className="w-4 h-4" />
            </button>
          )}
        </div>

        {/* Navigation Tabs */}
        <div className="px-5 pt-3 pb-2 border-b border-slate-200 bg-white flex flex-wrap items-center gap-1.5">
          {firebaseUser && (
            <button
              type="button"
              onClick={() => {
                setLocalError('');
                setLocalSuccess('');
                setActiveTab('profile');
              }}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                activeTab === 'profile'
                  ? 'bg-blue-700 text-white border-blue-700'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <UserCheck className="w-3.5 h-3.5" />
              Current User &amp; Reset Pwd
            </button>
          )}
          {!firebaseUser && (
            <button
              type="button"
              onClick={() => {
                setLocalError('');
                setLocalSuccess('');
                setActiveTab('login');
              }}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                activeTab === 'login'
                  ? 'bg-blue-700 text-white border-blue-700'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <LogIn className="w-3.5 h-3.5" />
              Current User Login
            </button>
          )}
          {!firebaseUser && (
            <button
              type="button"
              onClick={() => {
                setLocalError('');
                setLocalSuccess('');
                setActiveTab('signup');
              }}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                activeTab === 'signup'
                  ? 'bg-emerald-700 text-white border-emerald-700'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <UserPlus className="w-3.5 h-3.5" />
              New User Sign Up
            </button>
          )}
          <button
            type="button"
            onClick={() => {
              setLocalError('');
              setLocalSuccess('');
              setActiveTab('forgot');
            }}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
              activeTab === 'forgot'
                ? 'bg-amber-600 text-white border-amber-600'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            <Mail className="w-3.5 h-3.5" />
            Forgot Password
          </button>
        </div>

        {/* Body */}
        <div className="p-5 overflow-y-auto flex-1 space-y-4 text-xs">
          {isFileProtocol && (
            <div className="p-3 rounded-lg bg-amber-50 border border-amber-300 text-amber-950 flex items-start gap-2">
              <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
              <div className="leading-relaxed">
                Aap offline standalone <b>.html</b> file chala rahe hain. Cloud Login &amp; Admin User Sync web URL par kaam karta hai — local Desk aur Print/Excel offline ready hain.
              </div>
            </div>
          )}

          {localError && (
            <div className="p-3 rounded-lg bg-red-50 border border-red-300 text-red-900 flex items-start gap-2">
              <AlertTriangle className="w-4 h-4 text-red-700 shrink-0 mt-0.5" />
              <div className="leading-relaxed">{localError}</div>
            </div>
          )}

          {localSuccess && (
            <div className="p-3 rounded-lg bg-emerald-50 border border-emerald-300 text-emerald-950 flex items-start gap-2">
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
              <div className="leading-relaxed">{localSuccess}</div>
            </div>
          )}

          {activeTab === 'login' && !firebaseUser && (
            <div className="space-y-4">
              <form onSubmit={(e) => void handleLoginSubmit(e)} className="space-y-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Registered Email
                  </label>
                  <input
                    type="email"
                    autoComplete="email"
                    value={loginEmail}
                    onChange={(e) => setLoginEmail(e.target.value)}
                    placeholder="operator@company.com"
                    className="w-full px-3 py-2 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                  />
                </div>
                <div>
                  <div className="flex items-center justify-between mb-1">
                    <label className="font-semibold text-slate-700">Password</label>
                    <button
                      type="button"
                      onClick={() => {
                        setForgotEmail(loginEmail);
                        setActiveTab('forgot');
                      }}
                      className="text-[11px] font-semibold text-blue-700 hover:underline"
                    >
                      Forgot Password?
                    </button>
                  </div>
                  <div className="relative">
                    <input
                      type={showLoginPwd ? 'text' : 'password'}
                      autoComplete="current-password"
                      value={loginPassword}
                      onChange={(e) => setLoginPassword(e.target.value)}
                      placeholder="Enter password"
                      className="w-full px-3 py-2 pr-9 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                    />
                    <button
                      type="button"
                      onClick={() => setShowLoginPwd((v) => !v)}
                      aria-label={showLoginPwd ? 'Hide password' : 'Show password'}
                      className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                    >
                      {showLoginPwd ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                    </button>
                  </div>
                </div>
                <button
                  type="submit"
                  disabled={authBusy}
                  className="w-full py-2.5 text-xs font-bold text-white bg-blue-700 hover:bg-blue-800 disabled:opacity-50 rounded-md flex items-center justify-center gap-2 transition-colors"
                >
                  <LogIn className="w-4 h-4" />
                  {authBusy ? 'Signing In...' : 'Sign In with Email & Password'}
                </button>
              </form>

              <div className="relative flex items-center py-1">
                <div className="flex-grow border-t border-slate-200" />
                <span className="shrink mx-3 text-[11px] font-semibold text-slate-400 uppercase">
                  OR
                </span>
                <div className="flex-grow border-t border-slate-200" />
              </div>

              <button
                type="button"
                disabled={authBusy}
                onClick={() => {
                  setLocalError('');
                  void onSignInGoogle().catch((err) =>
                    setLocalError(err instanceof Error ? err.message : 'Google Sign-In failed.')
                  );
                }}
                className="w-full py-2.5 text-xs font-semibold text-slate-800 bg-white border border-slate-300 hover:bg-slate-50 rounded-md flex items-center justify-center gap-2 transition-colors"
              >
                <Shield className="w-4 h-4 text-blue-600" />
                Continue with Google (Instant Verified)
              </button>

              <div className="flex flex-wrap items-center justify-between gap-2 pt-1 text-[11px] text-slate-600">
                <span>
                  Naya operator hain?{' '}
                  <button
                    type="button"
                    onClick={() => setActiveTab('signup')}
                    className="font-bold text-emerald-700 hover:underline"
                  >
                    New User Register Karein
                  </button>
                </span>
                {(!isStartupGate || !requireLoginOnStartup) && (
                  <button
                    type="button"
                    onClick={onContinueOffline || onClose}
                    className="font-semibold text-slate-600 hover:text-slate-900 underline"
                  >
                    Continue in Local / Offline Desk
                  </button>
                )}
              </div>
            </div>
          )}

          {activeTab === 'signup' && !firebaseUser && (
            <form onSubmit={(e) => void handleSignupSubmit(e)} className="space-y-3">
              <div className="p-3 rounded-lg bg-emerald-50/70 border border-emerald-200 text-[11px] text-emerald-900 leading-relaxed">
                Naya user account banne par verification email jayega. Email verify hote hi aapka personal/team Cloud Workspace aur role permissions activate ho jayenge.
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">
                  Full Name / Operator Name
                </label>
                <input
                  type="text"
                  value={signupName}
                  onChange={(e) => setSignupName(e.target.value)}
                  placeholder="e.g. Rajesh Kumar (Shift A)"
                  className="w-full px-3 py-2 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-emerald-600"
                />
              </div>

              <div>
                <label className="block font-semibold text-slate-700 mb-1">
                  Email Address
                </label>
                <input
                  type="email"
                  autoComplete="email"
                  value={signupEmail}
                  onChange={(e) => setSignupEmail(e.target.value)}
                  placeholder="operator@company.com"
                  className="w-full px-3 py-2 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-emerald-600"
                />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Password (min 6 chars)
                  </label>
                  <div className="relative">
                    <input
                      type={showSignupPwd ? 'text' : 'password'}
                      autoComplete="new-password"
                      value={signupPassword}
                      onChange={(e) => setSignupPassword(e.target.value)}
                      placeholder="Create password"
                      className="w-full px-3 py-2 pr-9 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-emerald-600"
                    />
                    <button
                      type="button"
                      onClick={() => setShowSignupPwd((v) => !v)}
                      className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                    >
                      {showSignupPwd ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                    </button>
                  </div>
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Confirm Password
                  </label>
                  <input
                    type={showSignupPwd ? 'text' : 'password'}
                    autoComplete="new-password"
                    value={signupConfirm}
                    onChange={(e) => setSignupConfirm(e.target.value)}
                    placeholder="Repeat password"
                    className="w-full px-3 py-2 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-emerald-600"
                  />
                </div>
              </div>

              <button
                type="submit"
                disabled={authBusy}
                className="w-full py-2.5 text-xs font-bold text-white bg-emerald-700 hover:bg-emerald-800 disabled:opacity-50 rounded-md flex items-center justify-center gap-2 transition-colors"
              >
                <UserPlus className="w-4 h-4" />
                {authBusy ? 'Creating Account...' : 'Create New User Account'}
              </button>
            </form>
          )}

          {activeTab === 'forgot' && (
            <form onSubmit={(e) => void handleForgotSubmit(e)} className="space-y-3">
              <div className="p-3 rounded-lg bg-amber-50 border border-amber-200 text-amber-950 text-[11px] leading-relaxed">
                Agar aap password bhool gaye hain to apna registered Email daalein — turant official Firebase Password Reset link mail ho jayega.
              </div>
              <div>
                <label className="block font-semibold text-slate-700 mb-1">
                  Registered Email Address
                </label>
                <input
                  type="email"
                  value={forgotEmail}
                  onChange={(e) => setForgotEmail(e.target.value)}
                  placeholder="user@company.com"
                  className="w-full px-3 py-2 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-amber-600"
                />
              </div>
              <button
                type="submit"
                disabled={authBusy}
                className="w-full py-2.5 text-xs font-bold text-white bg-amber-600 hover:bg-amber-700 disabled:opacity-50 rounded-md flex items-center justify-center gap-2 transition-colors"
              >
                <Mail className="w-4 h-4" />
                {authBusy ? 'Sending Email...' : 'Send Password Reset Link'}
              </button>
              {forgotSentTo && (
                <div className="text-[11px] text-slate-600">
                  Reset email sent to <b>{forgotSentTo}</b>. Reset ke baad{' '}
                  {!firebaseUser && (
                    <button
                      type="button"
                      onClick={() => setActiveTab('login')}
                      className="font-bold text-blue-700 hover:underline"
                    >
                      Login Tab
                    </button>
                  )}{' '}
                  se sign in karein.
                </div>
              )}
            </form>
          )}

          {activeTab === 'profile' && firebaseUser && (
            <div className="space-y-4">
              {/* Current User Card */}
              <div className="p-4 rounded-lg bg-slate-50 border border-slate-200 space-y-3">
                <div className="flex flex-wrap items-start justify-between gap-2">
                  <div className="min-w-0">
                    <div className="flex items-center gap-2 flex-wrap">
                      <span className="text-sm font-bold text-slate-900 truncate">
                        {firebaseUser.displayName || userProfile?.displayName || 'Dispatch Operator'}
                      </span>
                      <span
                        className={`px-2 py-0.5 text-[10px] font-bold uppercase border rounded ${roleBadgeClass}`}
                      >
                        {isAdmin ? 'ADMIN' : (userProfile?.role || 'operator').toUpperCase()}
                      </span>
                      {userProfile?.accountStatus === 'disabled' && (
                        <span className="px-2 py-0.5 text-[10px] font-bold uppercase bg-red-100 text-red-900 border border-red-300 rounded">
                          DISABLED
                        </span>
                      )}
                    </div>
                    <div className="text-slate-600 mt-0.5 truncate">{firebaseUser.email}</div>
                    <div className="text-[10px] font-mono-num text-slate-400 mt-0.5">
                      UID: {firebaseUser.uid}
                    </div>
                  </div>

                  <div className="flex items-center gap-1.5 shrink-0">
                    {isAdmin && (
                      <button
                        type="button"
                        onClick={() => {
                          onClose();
                          onOpenAdminConsole();
                        }}
                        className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[11px] font-bold text-purple-900 bg-purple-100 hover:bg-purple-200 border border-purple-300 rounded-md"
                      >
                        <ShieldAlert className="w-3.5 h-3.5" />
                        Admin Console
                      </button>
                    )}
                    <button
                      type="button"
                      disabled={authBusy}
                      onClick={() => {
                        void onSignOut().then(() => setActiveTab('login'));
                      }}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[11px] font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
                    >
                      <LogOut className="w-3.5 h-3.5" />
                      Switch / Sign Out
                    </button>
                  </div>
                </div>

                {/* Email Verification Gate Banner */}
                {!firebaseUser.emailVerified && (
                  <div className="p-3 rounded-lg bg-amber-50 border border-amber-300 text-amber-950 space-y-2">
                    <div className="font-bold flex items-center gap-1.5">
                      <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
                      Email Verification Pending — Cloud Sync Paused
                    </div>
                    <p className="text-[11px] leading-relaxed">
                      Security rules ke hisaab se aapke email <b>{firebaseUser.email}</b> par aaya verification link click karne ke baad hi Cloud Workspace sync start hoga. Link click karke niche Refresh dabayein:
                    </p>
                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        disabled={authBusy}
                        onClick={() => {
                          setLocalError('');
                          void onRefreshVerification()
                            .then(() =>
                              setLocalSuccess('Verification status checked — Cloud Workspace syncing!')
                            )
                            .catch((err) =>
                              setLocalError(
                                err instanceof Error ? err.message : 'Abhi verify nahi hua.'
                              )
                            );
                        }}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 text-[11px] font-bold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md"
                      >
                        <RefreshCw className="w-3.5 h-3.5" />
                        I Verified — Refresh Status
                      </button>
                      <button
                        type="button"
                        disabled={authBusy}
                        onClick={() => {
                          setLocalError('');
                          void onResendVerification()
                            .then(() =>
                              setLocalSuccess('Naya verification email bhej diya gaya hai!')
                            )
                            .catch((err) =>
                              setLocalError(err instanceof Error ? err.message : 'Resend failed.')
                            );
                        }}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 text-[11px] font-semibold text-amber-950 bg-white border border-amber-300 hover:bg-amber-100 rounded-md"
                      >
                        <Mail className="w-3.5 h-3.5" />
                        Resend Verification Email
                      </button>
                    </div>
                  </div>
                )}

                {cloudWorkspace && (
                  <div className="pt-2 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2 text-[11px]">
                    <span className="text-slate-600">
                      Workspace: <b className="text-slate-900">{cloudWorkspace.name}</b> · Code:{' '}
                      <b className="font-mono-num text-blue-800">{cloudWorkspace.joinCode}</b>
                    </span>
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onOpenCloudSync();
                      }}
                      className="inline-flex items-center gap-1 font-semibold text-blue-700 hover:underline"
                    >
                      <Cloud className="w-3.5 h-3.5" />
                      Team Sync / Join Code
                    </button>
                  </div>
                )}
              </div>

              {/* Edit Display Name */}
              <form
                onSubmit={(e) => void handleSaveName(e)}
                className="p-3.5 rounded-lg border border-slate-200 bg-white space-y-2"
              >
                <div className="font-bold text-slate-900">Update Display Name</div>
                <div className="flex items-center gap-2">
                  <input
                    type="text"
                    value={editName}
                    onChange={(e) => setEditName(e.target.value)}
                    placeholder="Your Display Name"
                    className="flex-1 px-3 py-1.5 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                  />
                  <button
                    type="submit"
                    disabled={authBusy || !editName.trim()}
                    className="px-3.5 py-1.5 text-xs font-semibold text-white bg-slate-800 hover:bg-slate-900 disabled:opacity-45 rounded-md"
                  >
                    Save Name
                  </button>
                </div>
              </form>

              {/* Change / Reset Password */}
              <div className="p-3.5 rounded-lg border border-slate-200 bg-white space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="font-bold text-slate-900 flex items-center gap-1.5">
                    <KeyRound className="w-3.5 h-3.5 text-blue-700" />
                    Reset / Change Password
                  </div>
                  {firebaseUser.email && (
                    <button
                      type="button"
                      disabled={authBusy}
                      onClick={() => {
                        setLocalError('');
                        void onSendForgotPassword(firebaseUser.email || '')
                          .then(() =>
                            setLocalSuccess(
                              `Password reset email ${firebaseUser.email} par bhej diya gaya hai.`
                            )
                          )
                          .catch((err) =>
                            setLocalError(
                              err instanceof Error ? err.message : 'Reset email failed.'
                            )
                          );
                      }}
                      className="text-[11px] font-semibold text-amber-700 hover:underline"
                    >
                      Email Me Reset Link Instead
                    </button>
                  )}
                </div>

                {hasPasswordProvider ? (
                  <form onSubmit={(e) => void handleChangePasswordSubmit(e)} className="space-y-2.5">
                    <div>
                      <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                        Current Password
                      </label>
                      <div className="relative">
                        <input
                          type={showProfilePwd ? 'text' : 'password'}
                          value={currPwd}
                          onChange={(e) => setCurrPwd(e.target.value)}
                          placeholder="Current password"
                          className="w-full px-3 py-1.5 pr-9 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                        />
                        <button
                          type="button"
                          onClick={() => setShowProfilePwd((v) => !v)}
                          className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                        >
                          {showProfilePwd ? <EyeOff className="w-3.5 h-3.5" /> : <Eye className="w-3.5 h-3.5" />}
                        </button>
                      </div>
                    </div>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                      <div>
                        <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                          New Password (6+ chars)
                        </label>
                        <input
                          type={showProfilePwd ? 'text' : 'password'}
                          value={newPwd}
                          onChange={(e) => setNewPwd(e.target.value)}
                          placeholder="New password"
                          className="w-full px-3 py-1.5 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                        />
                      </div>
                      <div>
                        <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                          Confirm New Password
                        </label>
                        <input
                          type={showProfilePwd ? 'text' : 'password'}
                          value={confirmNewPwd}
                          onChange={(e) => setConfirmNewPwd(e.target.value)}
                          placeholder="Confirm new password"
                          className="w-full px-3 py-1.5 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                        />
                      </div>
                    </div>
                    <button
                      type="submit"
                      disabled={authBusy}
                      className="px-4 py-2 text-xs font-bold text-white bg-blue-700 hover:bg-blue-800 disabled:opacity-50 rounded-md"
                    >
                      Update Password
                    </button>
                  </form>
                ) : (
                  <p className="text-[11px] text-slate-600 leading-relaxed">
                    Aap <b>Google Sign-In</b> se connected hain. Password Google account ke through managed hota hai (agar chaahein to upar <b>&quot;Email Me Reset Link Instead&quot;</b> se Email/Password login bhi add kar sakte hain).
                  </p>
                )}
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

/* =========================================================
   ADMIN CONSOLE & FULL SYSTEM DIAGNOSTIC HEALTH CHECK MODAL
   ========================================================= */
interface AdminConsoleModalProps {
  open: boolean;
  firebaseUser: User | null;
  userProfile: AppUserProfile | null;
  isCloudAdmin: boolean;
  hasActiveSupervisorPin: boolean;
  requireLoginOnStartup: boolean;
  authPolicySaving?: boolean;
  appHealth: AppHealthSnapshot;
  onClose: () => void;
  onToggleRequireLoginOnStartup: (next: boolean) => void | Promise<void>;
  onOpenSupervisorPin: () => void;
  onOpenSapRouteFix: () => void;
  onNavigateTab: (tab: SheetTabId) => void;
  onCreateBackupNow: () => void;
  onOpenAuthModal: (tab: AuthModalTab) => void;
  onSendPasswordResetToEmail: (email: string) => Promise<void>;
  onNotify: (type: 'success' | 'error' | 'info', title: string, msg: string) => void;
}

export const AdminConsoleModal: React.FC<AdminConsoleModalProps> = ({
  open,
  firebaseUser,
  userProfile,
  isCloudAdmin,
  hasActiveSupervisorPin,
  requireLoginOnStartup,
  authPolicySaving = false,
  appHealth,
  onClose,
  onToggleRequireLoginOnStartup,
  onOpenSupervisorPin,
  onOpenSapRouteFix,
  onNavigateTab,
  onCreateBackupNow,
  onOpenAuthModal,
  onSendPasswordResetToEmail,
  onNotify,
}) => {
  const [adminTab, setAdminTab] = useState<'users' | 'workspaces' | 'health'>(
    isCloudAdmin ? 'users' : 'health'
  );
  const [usersList, setUsersList] = useState<AppUserProfile[]>([]);
  const [workspacesList, setWorkspacesList] = useState<CloudWorkspaceInfo[]>([]);
  const [loadingDirectory, setLoadingDirectory] = useState(false);
  const [directoryError, setDirectoryError] = useState('');
  const [userSearch, setUserSearch] = useState('');
  const [busyUid, setBusyUid] = useState<string | null>(null);
  const [copiedCode, setCopiedCode] = useState<string | null>(null);

  const loadAdminDirectory = async () => {
    if (!isCloudAdmin || !firebaseUser?.emailVerified) return;
    setLoadingDirectory(true);
    setDirectoryError('');
    try {
      const [users, workspaces] = await Promise.all([
        listAllUserProfiles(),
        listAllWorkspacesAdmin(),
      ]);
      setUsersList(users);
      setWorkspacesList(workspaces);
    } catch (err) {
      setDirectoryError(
        err instanceof Error ? err.message : 'Unable to load Cloud Admin directory.'
      );
    } finally {
      setLoadingDirectory(false);
    }
  };

  useEffect(() => {
    if (!open) return;
    setAdminTab(isCloudAdmin && firebaseUser?.emailVerified ? 'users' : 'health');
    if (isCloudAdmin && firebaseUser?.emailVerified) {
      void loadAdminDirectory();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, isCloudAdmin, firebaseUser?.uid, firebaseUser?.emailVerified]);

  const filteredUsers = useMemo(() => {
    const q = userSearch.trim().toLowerCase();
    if (!q) return usersList;
    return usersList.filter(
      (u) =>
        u.displayName.toLowerCase().includes(q) ||
        u.email.toLowerCase().includes(q) ||
        u.role.toLowerCase().includes(q)
    );
  }, [usersList, userSearch]);

  if (!open) return null;

  const handleRoleChange = async (target: AppUserProfile, nextRole: UserRole) => {
    if (target.email.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL && nextRole !== 'admin') {
      onNotify('error', 'Protected Admin', `${BOOTSTRAPPED_ADMIN_EMAIL} role cannot be downgraded.`);
      return;
    }
    setBusyUid(target.uid);
    try {
      await adminUpdateUserAccess(target.uid, { role: nextRole });
      setUsersList((prev) =>
        prev.map((u) => (u.uid === target.uid ? { ...u, role: nextRole } : u))
      );
      onNotify('success', 'User Role Updated', `${target.displayName} is now ${nextRole.toUpperCase()}.`);
    } catch (err) {
      onNotify('error', 'Update Failed', err instanceof Error ? err.message : 'Could not update role.');
    } finally {
      setBusyUid(null);
    }
  };

  const handleToggleStatus = async (target: AppUserProfile) => {
    if (target.uid === firebaseUser?.uid || target.email.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL) {
      onNotify('error', 'Protected Account', 'Active Admin account cannot be disabled.');
      return;
    }
    const nextStatus: UserAccountStatus =
      target.accountStatus === 'disabled' ? 'active' : 'disabled';
    setBusyUid(target.uid);
    try {
      await adminUpdateUserAccess(target.uid, { accountStatus: nextStatus });
      setUsersList((prev) =>
        prev.map((u) => (u.uid === target.uid ? { ...u, accountStatus: nextStatus } : u))
      );
      onNotify(
        nextStatus === 'active' ? 'success' : 'info',
        `User ${nextStatus === 'active' ? 'Enabled' : 'Disabled'}`,
        `${target.email} is now ${nextStatus.toUpperCase()}.`
      );
    } catch (err) {
      onNotify('error', 'Status Update Failed', err instanceof Error ? err.message : 'Failed.');
    } finally {
      setBusyUid(null);
    }
  };

  const handleDeleteProfile = async (target: AppUserProfile) => {
    if (target.uid === firebaseUser?.uid || target.email.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL) {
      onNotify('error', 'Protected Account', 'Cannot remove active or root Admin.');
      return;
    }
    setBusyUid(target.uid);
    try {
      await adminDeleteUserProfile(target.uid);
      setUsersList((prev) => prev.filter((u) => u.uid !== target.uid));
      onNotify('info', 'User Profile Removed', `Removed profile for ${target.email}.`);
    } catch (err) {
      onNotify('error', 'Remove Failed', err instanceof Error ? err.message : 'Could not remove.');
    } finally {
      setBusyUid(null);
    }
  };

  const healthChecks: Array<{
    title: string;
    status: 'ok' | 'warn';
    detail: string;
    actionLabel?: string;
    onAction?: () => void;
  }> = [
    {
      title: 'SAP Pending Orders & Auto-Clean Data',
      status: appHealth.cleanedRowsCount > 0 ? 'ok' : 'warn',
      detail: `${appHealth.cleanedRowsCount.toLocaleString()} active pending order rows loaded${
        appHealth.lastFileName ? ` (${appHealth.lastFileName})` : ''
      }.`,
      actionLabel: 'Open Pending',
      onAction: () => {
        onClose();
        onNavigateTab('cleaned_data');
      },
    },
    {
      title: 'Nestle Missing Routes (#)',
      status: appHealth.missingNestleRoutesCount === 0 ? 'ok' : 'warn',
      detail:
        appHealth.missingNestleRoutesCount === 0
          ? 'Sabhi Nestle orders par valid Route Numbers assigned hain.'
          : `${appHealth.missingNestleRoutesCount} Nestle order row(s) par Route "#" missing hai — quick fill karein.`,
      actionLabel: appHealth.missingNestleRoutesCount > 0 ? 'Fix Routes' : undefined,
      onAction: () => {
        onClose();
        onOpenSapRouteFix();
      },
    },
    {
      title: 'FG Stock & Negative Balance Audit',
      status: appHealth.negativeStockCount === 0 ? 'ok' : 'warn',
      detail:
        appHealth.negativeStockCount === 0
          ? `${appHealth.fgStockItemsCount} SKUs · ${appHealth.productionReceiptsCount} daytime receipts · ${appHealth.pendingPipelineCount} active mill pipeline.`
          : `${appHealth.negativeStockCount} material(s) negative/short stock par hain — FG & Mill Hub check karein.`,
      actionLabel: 'Open FG Hub',
      onAction: () => {
        onClose();
        onNavigateTab('fg_pipeline');
      },
    },
    {
      title: 'Archived Demands & History Backups',
      status: appHealth.archiveDemandsCount === 0 || appHealth.backupsCount > 0 ? 'ok' : 'warn',
      detail: `${appHealth.archiveDemandsCount} demand sheets (${appHealth.archiveRecordsCount} lines) · ${appHealth.backupsCount} backup snapshots saved.`,
      actionLabel: 'Save Backup Now',
      onAction: onCreateBackupNow,
    },
    {
      title: 'Browser Storage Health',
      status: appHealth.storageUsedKb < 3500 ? 'ok' : 'warn',
      detail: `Using ~${appHealth.storageUsedKb.toLocaleString()} KB of browser storage. ${
        appHealth.storageUsedKb >= 3500
          ? 'Storage heavy ho rahi hai — old demands export karke EOD cleanup karein.'
          : 'Healthy headroom available.'
      }`,
    },
    {
      title: 'Multi-PC Cloud Sync & SAP Watch Folder',
      status: 'ok',
      detail: `Cloud: ${
        appHealth.cloudConnected
          ? `LIVE (${appHealth.cloudJoinCode || 'Connected'})`
          : 'Local Browser Mode'
      } · Watch Folder: ${appHealth.watchActive ? 'WATCHING' : 'Standby'}`,
      actionLabel: 'Quick Input',
      onAction: () => {
        onClose();
        onNavigateTab('quick_input');
      },
    },
  ];

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/65 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-5xl max-h-[92vh] flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-5 py-4 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-9 h-9 rounded-lg bg-purple-700 text-white flex items-center justify-center shrink-0">
              <ShieldAlert className="w-5 h-5" />
            </div>
            <div className="min-w-0">
              <div className="flex items-center gap-2 flex-wrap">
                <h2 className="text-base font-bold text-slate-900">
                  Admin Console, Desk Security &amp; System Health
                </h2>
                <span
                  className={`px-2 py-0.5 text-[10px] font-bold rounded border ${
                    isCloudAdmin
                      ? 'bg-purple-100 text-purple-900 border-purple-300'
                      : 'bg-slate-100 text-slate-700 border-slate-300'
                  }`}
                >
                  {isCloudAdmin ? 'CLOUD ADMIN VERIFIED' : 'LOCAL DESK MODE'}
                </span>
              </div>
              <p className="text-xs text-slate-500 mt-0.5 truncate">
                {firebaseUser?.email
                  ? `Signed in: ${firebaseUser.email} (${userProfile?.role || 'operator'})`
                  : `Root Cloud Admin: ${BOOTSTRAPPED_ADMIN_EMAIL}`}
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            {isCloudAdmin && firebaseUser?.emailVerified && (
              <button
                type="button"
                disabled={loadingDirectory}
                onClick={() => void loadAdminDirectory()}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${loadingDirectory ? 'animate-spin' : ''}`} />
                Refresh Directory
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              aria-label="Close Admin Console"
              className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-200/70 rounded-lg transition-colors"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Sub-Tabs */}
        <div className="px-5 pt-3 pb-2 border-b border-slate-200 bg-white flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => setAdminTab('users')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border ${
              adminTab === 'users'
                ? 'bg-purple-700 text-white border-purple-700'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            <Users className="w-3.5 h-3.5" />
            Users &amp; Roles ({usersList.length})
          </button>
          <button
            type="button"
            onClick={() => setAdminTab('workspaces')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border ${
              adminTab === 'workspaces'
                ? 'bg-blue-700 text-white border-blue-700'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            <Database className="w-3.5 h-3.5" />
            Cloud Workspaces ({workspacesList.length})
          </button>
          <button
            type="button"
            onClick={() => setAdminTab('health')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border ${
              adminTab === 'health'
                ? 'bg-emerald-700 text-white border-emerald-700'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            <Activity className="w-3.5 h-3.5" />
            Security &amp; App Health Check
          </button>
        </div>

        {/* Body */}
        <div className="p-5 overflow-y-auto flex-1 text-xs space-y-4">
          {adminTab === 'users' && (
            !isCloudAdmin || !firebaseUser?.emailVerified ? (
              <div className="p-6 rounded-lg border border-slate-200 bg-slate-50 text-center space-y-3">
                <Lock className="w-8 h-8 text-purple-700 mx-auto" />
                <div className="text-sm font-bold text-slate-900">
                  Cloud Admin Sign-In Required for User Directory
                </div>
                <p className="text-xs text-slate-600 max-w-lg mx-auto leading-relaxed">
                  All-User Roles, Enable/Disable aur Password Reset emails manage karne ke liye verified Admin account (<b>{BOOTSTRAPPED_ADMIN_EMAIL}</b> ya Admin-promoted email) se Sign In hona zaroori hai. Local security &amp; health check ke liye <b>Security &amp; App Health Check</b> tab kholein.
                </p>
                <div className="flex flex-wrap items-center justify-center gap-2">
                  <button
                    type="button"
                    onClick={() => {
                      onClose();
                      onOpenAuthModal(firebaseUser ? 'profile' : 'login');
                    }}
                    className="px-4 py-2 text-xs font-bold text-white bg-purple-700 hover:bg-purple-800 rounded-md"
                  >
                    {firebaseUser ? 'Check Verification / Switch to Admin' : 'Sign In as Admin'}
                  </button>
                  <button
                    type="button"
                    onClick={() => setAdminTab('health')}
                    className="px-4 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
                  >
                    Open Local Security &amp; Health Check
                  </button>
                </div>
              </div>
            ) : (
              <div className="space-y-3">
                {directoryError && (
                  <div className="p-3 rounded-lg bg-red-50 border border-red-300 text-red-900">
                    {directoryError}
                  </div>
                )}

                <div className="flex flex-wrap items-center justify-between gap-2">
                  <input
                    type="text"
                    value={userSearch}
                    onChange={(e) => setUserSearch(e.target.value)}
                    placeholder="Search user name, email, or role..."
                    className="w-full sm:w-72 px-3 py-1.5 border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-purple-600"
                  />
                  <div className="flex flex-wrap items-center gap-2 text-[11px] text-slate-600">
                    <span className="px-2 py-0.5 rounded bg-slate-100 border border-slate-200">
                      Total: <b>{usersList.length}</b>
                    </span>
                    <span className="px-2 py-0.5 rounded bg-purple-50 text-purple-900 border border-purple-200">
                      Admins: <b>{usersList.filter((u) => u.role === 'admin').length}</b>
                    </span>
                    <span className="px-2 py-0.5 rounded bg-red-50 text-red-900 border border-red-200">
                      Disabled: <b>{usersList.filter((u) => u.accountStatus === 'disabled').length}</b>
                    </span>
                  </div>
                </div>

                <div className="border border-slate-200 rounded-lg overflow-hidden bg-white">
                  <table className="w-full text-left border-collapse">
                    <thead className="bg-slate-100 text-slate-700 text-[11px] uppercase">
                      <tr>
                        <th className="px-3 py-2 border-b border-slate-200">User</th>
                        <th className="px-3 py-2 border-b border-slate-200">Role</th>
                        <th className="px-3 py-2 border-b border-slate-200">Status</th>
                        <th className="px-3 py-2 border-b border-slate-200">Workspace</th>
                        <th className="px-3 py-2 border-b border-slate-200 text-right">Actions</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {filteredUsers.map((u) => {
                        const isRootAdmin =
                          u.email.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL ||
                          u.uid === firebaseUser?.uid;
                        const isBusy = busyUid === u.uid;
                        return (
                          <tr key={u.uid} className="hover:bg-slate-50">
                            <td className="px-3 py-2">
                              <div className="font-semibold text-slate-900">{u.displayName}</div>
                              <div className="text-[11px] text-slate-500">{u.email}</div>
                            </td>
                            <td className="px-3 py-2">
                              <select
                                disabled={isBusy || u.email.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL}
                                value={u.role}
                                onChange={(e) =>
                                  void handleRoleChange(u, e.target.value as UserRole)
                                }
                                className="px-2 py-1 text-xs border border-slate-300 rounded bg-white disabled:opacity-60"
                              >
                                <option value="operator">Operator</option>
                                <option value="supervisor">Supervisor</option>
                                <option value="admin">Admin</option>
                              </select>
                            </td>
                            <td className="px-3 py-2">
                              <span
                                className={`inline-block px-2 py-0.5 text-[10px] font-bold uppercase rounded border ${
                                  u.accountStatus === 'disabled'
                                    ? 'bg-red-50 text-red-800 border-red-300'
                                    : 'bg-emerald-50 text-emerald-800 border-emerald-300'
                                }`}
                              >
                                {u.accountStatus}
                              </span>
                            </td>
                            <td className="px-3 py-2 text-[11px] font-mono-num text-slate-600">
                              {u.activeWorkspaceId ? u.activeWorkspaceId.slice(0, 14) : '—'}
                            </td>
                            <td className="px-3 py-2 text-right space-x-1.5 whitespace-nowrap">
                              {u.email && !u.email.endsWith('@user.local') && (
                                <button
                                  type="button"
                                  disabled={isBusy}
                                  onClick={() => {
                                    void onSendPasswordResetToEmail(u.email)
                                      .then(() =>
                                        onNotify(
                                          'success',
                                          'Reset Link Sent',
                                          `Password reset mail ${u.email} ko bhej diya gaya hai.`
                                        )
                                      )
                                      .catch((err) =>
                                        onNotify(
                                          'error',
                                          'Send Failed',
                                          err instanceof Error ? err.message : 'Failed.'
                                        )
                                      );
                                  }}
                                  title="Send Password Reset Email"
                                  className="px-2 py-1 text-[11px] font-semibold text-amber-800 bg-amber-50 hover:bg-amber-100 border border-amber-300 rounded"
                                >
                                  Reset Pwd
                                </button>
                              )}
                              {!isRootAdmin && (
                                <>
                                  <button
                                    type="button"
                                    disabled={isBusy}
                                    onClick={() => void handleToggleStatus(u)}
                                    className="px-2 py-1 text-[11px] font-semibold text-slate-700 bg-white hover:bg-slate-100 border border-slate-300 rounded"
                                  >
                                    {u.accountStatus === 'disabled' ? 'Enable' : 'Disable'}
                                  </button>
                                  <button
                                    type="button"
                                    disabled={isBusy}
                                    onClick={() => void handleDeleteProfile(u)}
                                    title="Remove User Profile"
                                    className="p-1 text-red-600 hover:bg-red-50 border border-red-200 rounded align-middle"
                                  >
                                    <Trash2 className="w-3.5 h-3.5" />
                                  </button>
                                </>
                              )}
                            </td>
                          </tr>
                        );
                      })}
                      {filteredUsers.length === 0 && (
                        <tr>
                          <td colSpan={5} className="p-6 text-center text-slate-500">
                            {loadingDirectory ? 'Loading user accounts...' : 'No matching users found.'}
                          </td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            )
          )}

          {adminTab === 'workspaces' && (
            !isCloudAdmin || !firebaseUser?.emailVerified ? (
              <div className="p-6 rounded-lg border border-slate-200 bg-slate-50 text-center space-y-2">
                <Database className="w-7 h-7 text-blue-700 mx-auto" />
                <div className="font-bold text-slate-900">
                  Cloud Admin Sign-In Required for All Workspaces
                </div>
                <p className="text-slate-600">
                  Sabhi team workspaces aur unke Join Codes dekhne ke liye Admin account se Sign In karein.
                </p>
              </div>
            ) : (
              <div className="border border-slate-200 rounded-lg overflow-hidden bg-white">
                <table className="w-full text-left border-collapse">
                  <thead className="bg-slate-100 text-slate-700 text-[11px] uppercase">
                    <tr>
                      <th className="px-3 py-2 border-b border-slate-200">Workspace</th>
                      <th className="px-3 py-2 border-b border-slate-200">Join Code</th>
                      <th className="px-3 py-2 border-b border-slate-200">Members</th>
                      <th className="px-3 py-2 border-b border-slate-200">Last Synced By</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {workspacesList.map((ws) => (
                      <tr key={ws.workspaceId} className="hover:bg-slate-50">
                        <td className="px-3 py-2">
                          <div className="font-semibold text-slate-900">{ws.name}</div>
                          <div className="text-[10px] font-mono-num text-slate-400">
                            {ws.workspaceId}
                          </div>
                        </td>
                        <td className="px-3 py-2">
                          <div className="inline-flex items-center gap-1.5 font-mono-num font-bold text-blue-800">
                            <span>{ws.joinCode || '—'}</span>
                            {ws.joinCode && (
                              <button
                                type="button"
                                onClick={() => {
                                  void copyTextToClipboard(ws.joinCode, 'Join Code').then((ok) => {
                                    if (ok) {
                                      setCopiedCode(ws.workspaceId);
                                      setTimeout(() => setCopiedCode(null), 1500);
                                    }
                                  });
                                }}
                                className="p-1 text-slate-400 hover:text-blue-700"
                              >
                                {copiedCode === ws.workspaceId ? (
                                  <Check className="w-3 h-3 text-emerald-600" />
                                ) : (
                                  <Copy className="w-3 h-3" />
                                )}
                              </button>
                            )}
                          </div>
                        </td>
                        <td className="px-3 py-2 font-mono-num">{ws.memberCount}</td>
                        <td className="px-3 py-2 text-slate-600">
                          {ws.lastSyncedBy || '—'}
                        </td>
                      </tr>
                    ))}
                    {workspacesList.length === 0 && (
                      <tr>
                        <td colSpan={4} className="p-6 text-center text-slate-500">
                          {loadingDirectory ? 'Loading workspaces...' : 'No cloud workspaces found yet.'}
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            )
          )}

          {adminTab === 'health' && (
            <div className="space-y-4">
              {/* Desk Security Controls */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                <div className="p-4 rounded-lg border border-slate-200 bg-slate-50 flex items-start justify-between gap-3">
                  <div>
                    <div className="font-bold text-slate-900 flex items-center gap-1.5 flex-wrap">
                      {requireLoginOnStartup ? (
                        <Lock className="w-4 h-4 text-purple-700" />
                      ) : (
                        <Unlock className="w-4 h-4 text-slate-500" />
                      )}
                      Require Login Screen on App Start
                      <span
                        className={`px-1.5 py-0.5 text-[10px] font-bold rounded border ${
                          isCloudAdmin && firebaseUser?.emailVerified
                            ? 'bg-emerald-50 text-emerald-800 border-emerald-300'
                            : 'bg-amber-50 text-amber-800 border-amber-300'
                        }`}
                      >
                        {isCloudAdmin && firebaseUser?.emailVerified
                          ? 'GLOBAL CLOUD SYNC'
                          : 'LOCAL ONLY UNTIL ADMIN SIGN-IN'}
                      </span>
                    </div>
                    <p className="text-[11px] text-slate-600 mt-1 leading-relaxed">
                      ON karne par kisi bhi PC ya mobile browser me bina verified User Sign-In ke dispatch desk nahi khulega.{' '}
                      {!isCloudAdmin || !firebaseUser?.emailVerified ? (
                        <span className="font-semibold text-amber-800">
                          Sabhi devices (mobile + PC) par apply karne ke liye pehle Admin ({BOOTSTRAPPED_ADMIN_EMAIL}) se Sign In karke toggle karein.
                        </span>
                      ) : (
                        'Setting Cloud par save hoti hai aur turant sabhi devices par enforce hoti hai.'
                      )}
                    </p>
                  </div>
                  <button
                    type="button"
                    disabled={authPolicySaving}
                    onClick={() => void onToggleRequireLoginOnStartup(!requireLoginOnStartup)}
                    className={`px-3 py-1.5 text-xs font-bold rounded-md border shrink-0 transition-colors disabled:opacity-50 ${
                      requireLoginOnStartup
                        ? 'bg-purple-700 text-white border-purple-700'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                    }`}
                  >
                    {authPolicySaving
                      ? 'SAVING...'
                      : requireLoginOnStartup
                      ? 'LOCKED (ON)'
                      : 'OPEN (OFF)'}
                  </button>
                </div>

                <div className="p-4 rounded-lg border border-slate-200 bg-slate-50 flex items-start justify-between gap-3">
                  <div>
                    <div className="font-bold text-slate-900 flex items-center gap-1.5">
                      <ShieldCheck className="w-4 h-4 text-emerald-700" />
                      Supervisor 4-Digit PIN Guard
                    </div>
                    <p className="text-[11px] text-slate-600 mt-1 leading-relaxed">
                      Hard Reset, Clear Archive, Delete Demand aur Unlock actions ko 4-digit supervisor PIN se protect karta hai (Offline bhi chalta hai).
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      onClose();
                      onOpenSupervisorPin();
                    }}
                    className={`px-3 py-1.5 text-xs font-bold rounded-md border shrink-0 ${
                      hasActiveSupervisorPin
                        ? 'bg-emerald-700 text-white border-emerald-700'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                    }`}
                  >
                    {hasActiveSupervisorPin ? 'PIN ACTIVE' : 'SET PIN'}
                  </button>
                </div>
              </div>

              {/* Firebase Auth Provider Setup Checklist */}
              <div className="p-3.5 rounded-lg bg-blue-50 border border-blue-200 text-blue-950 text-[11px] leading-relaxed">
                <b>Firebase Console Email/Password Provider Check ({FIREBASE_PROJECT_ID}):</b> Google Sign-In default se active hai. Email/Password Login, New User Sign-Up aur Forgot Password emails ke liye ensure karein ki Firebase Console &rarr; <b>Authentication</b> &rarr; <b>Sign-in method</b> &rarr; <b>Email/Password</b> enabled ho.
              </div>

              {/* Live Full-App Feature & Data Health Self-Check */}
              <div className="space-y-2">
                <div className="font-bold text-slate-900 flex items-center gap-1.5">
                  <Activity className="w-4 h-4 text-emerald-700" />
                  Live App &amp; Data Health Audit
                </div>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5">
                  {healthChecks.map((chk) => (
                    <div
                      key={chk.title}
                      className={`p-3 rounded-lg border flex items-start justify-between gap-2.5 ${
                        chk.status === 'ok'
                          ? 'bg-white border-slate-200'
                          : 'bg-amber-50/80 border-amber-300'
                      }`}
                    >
                      <div className="min-w-0">
                        <div className="font-semibold text-slate-900 flex items-center gap-1.5">
                          {chk.status === 'ok' ? (
                            <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                          ) : (
                            <AlertTriangle className="w-3.5 h-3.5 text-amber-600 shrink-0" />
                          )}
                          <span className="truncate">{chk.title}</span>
                        </div>
                        <div className="text-[11px] text-slate-600 mt-0.5 leading-relaxed">
                          {chk.detail}
                        </div>
                      </div>
                      {chk.actionLabel && chk.onAction && (
                        <button
                          type="button"
                          onClick={chk.onAction}
                          className="px-2.5 py-1 text-[11px] font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded shrink-0"
                        >
                          {chk.actionLabel}
                        </button>
                      )}
                    </div>
                  ))}
                </div>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
