import React, { useEffect, useState } from 'react';
import { KeyRound, Lock, ShieldCheck, Unlock, X } from 'lucide-react';

export interface SupervisorPinVerifyRequest {
  actionTitle: string;
  actionDescription: string;
  onVerified: () => void;
}

interface SupervisorPinModalProps {
  mode: 'verify' | 'manage' | null;
  currentPin: string;
  verifyRequest: SupervisorPinVerifyRequest | null;
  onSavePin: (nextPin: string) => void;
  onClose: () => void;
}

export const SupervisorPinModal: React.FC<SupervisorPinModalProps> = ({
  mode,
  currentPin,
  verifyRequest,
  onSavePin,
  onClose,
}) => {
  const [enteredPin, setEnteredPin] = useState('');
  const [oldPinInput, setOldPinInput] = useState('');
  const [newPinInput, setNewPinInput] = useState('');
  const [confirmPinInput, setConfirmPinInput] = useState('');
  const [errorMsg, setErrorMsg] = useState('');

  useEffect(() => {
    setEnteredPin('');
    setOldPinInput('');
    setNewPinInput('');
    setConfirmPinInput('');
    setErrorMsg('');
  }, [mode, verifyRequest]);

  if (!mode) return null;

  const hasPin = Boolean(currentPin && currentPin.trim().length >= 4);

  const handleVerifySubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (enteredPin.trim() !== currentPin.trim()) {
      setErrorMsg('Galat Supervisor PIN. Sahi 4-digit PIN daalein.');
      return;
    }
    const cb = verifyRequest?.onVerified;
    onClose();
    if (cb) cb();
  };

  const handleSaveNewPin = (e: React.FormEvent) => {
    e.preventDefault();
    if (hasPin && oldPinInput.trim() !== currentPin.trim()) {
      setErrorMsg('Purana Supervisor PIN sahi nahi hai.');
      return;
    }
    const cleanNew = newPinInput.replace(/\D/g, '').slice(0, 6);
    if (cleanNew.length < 4) {
      setErrorMsg('Kam se kam 4 digits ka numeric PIN daalein (e.g. 1234).');
      return;
    }
    if (cleanNew !== confirmPinInput.replace(/\D/g, '').slice(0, 6)) {
      setErrorMsg('Naya PIN aur Confirm PIN match nahi kar rahe.');
      return;
    }
    onSavePin(cleanNew);
    onClose();
  };

  const handleRemovePin = () => {
    if (hasPin && oldPinInput.trim() !== currentPin.trim()) {
      setErrorMsg('PIN hatane ke liye pehle current Supervisor PIN daalein.');
      return;
    }
    onSavePin('');
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/55 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-md max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between shrink-0">
          <div className="flex items-center gap-2">
            {mode === 'verify' ? (
              <Lock className="w-4 h-4 text-amber-700" />
            ) : (
              <ShieldCheck className="w-4 h-4 text-blue-700" />
            )}
            <h2 className="text-sm font-semibold text-slate-900">
              {mode === 'verify'
                ? `Supervisor PIN Required — ${verifyRequest?.actionTitle || 'Protected Action'}`
                : hasPin
                ? 'Manage / Change Supervisor PIN'
                : 'Set 4-Digit Supervisor PIN'}
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close Supervisor PIN Dialog"
            className="p-1 text-slate-500 hover:text-slate-900 rounded"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {mode === 'verify' ? (
          <form onSubmit={handleVerifySubmit} className="p-5 space-y-4 text-xs overflow-y-auto flex-1">
            <div className="bg-amber-50 border border-amber-200 rounded-md px-3 py-2.5 text-amber-950 leading-relaxed">
              {verifyRequest?.actionDescription ||
                'Yeh sensitive action Supervisor PIN se protected hai.'}
            </div>

            <div>
              <label
                htmlFor="verify-sup-pin"
                className="block font-medium text-slate-700 mb-1"
              >
                Enter Supervisor PIN
              </label>
              <input
                id="verify-sup-pin"
                type="password"
                inputMode="numeric"
                autoFocus
                maxLength={6}
                value={enteredPin}
                onChange={(e) => {
                  setEnteredPin(e.target.value.replace(/\D/g, ''));
                  setErrorMsg('');
                }}
                placeholder="4-digit PIN"
                className="w-full px-3 py-2 text-base font-mono-num tracking-[0.35em] text-center border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            {errorMsg && (
              <div className="text-red-700 font-medium bg-red-50 border border-red-200 rounded px-3 py-2">
                {errorMsg}
              </div>
            )}

            <div className="flex justify-end gap-2 pt-2 border-t border-slate-100">
              <button
                type="button"
                onClick={onClose}
                className="px-3 py-1.5 font-medium text-slate-700 border border-slate-300 rounded-md hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                type="submit"
                disabled={enteredPin.length < 4}
                className="inline-flex items-center gap-1.5 px-4 py-1.5 font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-45"
              >
                <Unlock className="w-3.5 h-3.5" />
                Verify &amp; Proceed
              </button>
            </div>
          </form>
        ) : (
          <form onSubmit={handleSaveNewPin} className="p-5 space-y-4 text-xs overflow-y-auto flex-1">
            <p className="text-slate-600 leading-relaxed">
              Supervisor PIN set karne par <strong>Hard Reset, Clear Workspace, Start New Day, Delete Demand</strong> aur{' '}
              <strong>Locked Demand Unlock</strong> bina PIN ke nahi ho payenge.
            </p>

            {hasPin && (
              <div>
                <label className="block font-medium text-slate-700 mb-1">
                  Current Supervisor PIN
                </label>
                <input
                  type="password"
                  inputMode="numeric"
                  maxLength={6}
                  value={oldPinInput}
                  onChange={(e) => {
                    setOldPinInput(e.target.value.replace(/\D/g, ''));
                    setErrorMsg('');
                  }}
                  placeholder="Current PIN"
                  className="w-full px-3 py-2 font-mono-num tracking-[0.25em] border border-slate-300 rounded-md"
                />
              </div>
            )}

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block font-medium text-slate-700 mb-1">
                  New PIN (4-6 digits)
                </label>
                <input
                  type="password"
                  inputMode="numeric"
                  maxLength={6}
                  value={newPinInput}
                  onChange={(e) => {
                    setNewPinInput(e.target.value.replace(/\D/g, ''));
                    setErrorMsg('');
                  }}
                  placeholder="e.g. 2580"
                  className="w-full px-3 py-2 font-mono-num tracking-[0.25em] border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block font-medium text-slate-700 mb-1">
                  Confirm New PIN
                </label>
                <input
                  type="password"
                  inputMode="numeric"
                  maxLength={6}
                  value={confirmPinInput}
                  onChange={(e) => {
                    setConfirmPinInput(e.target.value.replace(/\D/g, ''));
                    setErrorMsg('');
                  }}
                  placeholder="Re-enter PIN"
                  className="w-full px-3 py-2 font-mono-num tracking-[0.25em] border border-slate-300 rounded-md"
                />
              </div>
            </div>

            {errorMsg && (
              <div className="text-red-700 font-medium bg-red-50 border border-red-200 rounded px-3 py-2">
                {errorMsg}
              </div>
            )}

            <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
              {hasPin ? (
                <button
                  type="button"
                  onClick={handleRemovePin}
                  className="px-3 py-1.5 font-medium text-red-700 bg-red-50 border border-red-200 hover:bg-red-100 rounded-md"
                >
                  Remove PIN Guard
                </button>
              ) : (
                <span className="text-[11px] text-slate-400">Workspace Synced PIN</span>
              )}
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={onClose}
                  className="px-3 py-1.5 font-medium text-slate-700 border border-slate-300 rounded-md hover:bg-slate-50"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="inline-flex items-center gap-1.5 px-4 py-1.5 font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
                >
                  <KeyRound className="w-3.5 h-3.5" />
                  {hasPin ? 'Update PIN' : 'Enable PIN Guard'}
                </button>
              </div>
            </div>
          </form>
        )}
      </div>
    </div>
  );
};
