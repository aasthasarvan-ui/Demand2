import React, { useEffect, useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  ScanBarcode,
  Sparkles,
  Truck,
  Volume2,
  VolumeX,
  X,
} from 'lucide-react';
import { DockStageId } from '../types/demand';
import {
  loadSoundSettings,
  playSoundFx,
  saveSoundSettings,
  SoundProfile,
  SoundSettings,
  speakAlert,
  subscribeSoundSettings,
} from '../utils/soundFx';

/* =========================================================
   1. ANIMATED TABULAR NUMBER COUNTER
   ========================================================= */

interface AnimatedNumberProps {
  value: number;
  decimals?: number;
  durationMs?: number;
  className?: string;
}

export const AnimatedNumber: React.FC<AnimatedNumberProps> = ({
  value,
  decimals = 0,
  durationMs = 340,
  className = '',
}) => {
  const safeTarget = Number.isFinite(value) ? value : 0;
  const [displayValue, setDisplayValue] = useState<number>(safeTarget);
  const prevTargetRef = useRef<number>(safeTarget);

  useEffect(() => {
    const startVal = prevTargetRef.current;
    prevTargetRef.current = safeTarget;

    if (startVal === safeTarget) {
      setDisplayValue(safeTarget);
      return;
    }

    if (
      typeof window === 'undefined' ||
      window.matchMedia?.('(prefers-reduced-motion: reduce)').matches
    ) {
      setDisplayValue(safeTarget);
      return;
    }

    let rafId = 0;
    const startTime = performance.now();

    const step = (now: number) => {
      const elapsed = now - startTime;
      const t = Math.min(1, elapsed / Math.max(120, durationMs));
      // Ease-out cubic
      const eased = 1 - Math.pow(1 - t, 3);
      const current = startVal + (safeTarget - startVal) * eased;
      setDisplayValue(current);
      if (t < 1) {
        rafId = window.requestAnimationFrame(step);
      } else {
        setDisplayValue(safeTarget);
      }
    };

    rafId = window.requestAnimationFrame(step);
    return () => {
      if (rafId) window.cancelAnimationFrame(rafId);
    };
  }, [safeTarget, durationMs]);

  const formatted =
    decimals > 0
      ? displayValue.toLocaleString('en-IN', {
          minimumFractionDigits: decimals,
          maximumFractionDigits: decimals,
        })
      : Math.round(displayValue).toLocaleString('en-IN');

  return <span className={`font-mono-num ${className}`}>{formatted}</span>;
};

/* =========================================================
   2. TRUCK STAGE STEPPER TRACK (Gliding Truck Indicator)
   ========================================================= */

const TRACK_STAGES: Array<{
  id: DockStageId;
  shortLabel: string;
  pct: number;
}> = [
  { id: 'PLANNED', shortLabel: 'Planned', pct: 0 },
  { id: 'GATE_IN', shortLabel: 'Gate In', pct: 25 },
  { id: 'LOADING', shortLabel: 'Loading', pct: 50 },
  { id: 'KANTA', shortLabel: 'At Kanta', pct: 75 },
  { id: 'OUT', shortLabel: 'Gate Out', pct: 100 },
];

interface TruckStageTrackProps {
  stage: DockStageId;
  onSelectStage?: (nextStage: DockStageId) => void;
  compact?: boolean;
  className?: string;
}

export const TruckStageTrack: React.FC<TruckStageTrackProps> = ({
  stage,
  onSelectStage,
  compact = false,
  className = '',
}) => {
  const activeIdx = Math.max(
    0,
    TRACK_STAGES.findIndex((s) => s.id === stage)
  );
  const currentPct = TRACK_STAGES[activeIdx]?.pct ?? 0;
  const isOut = stage === 'OUT';

  const barColorClass =
    stage === 'OUT'
      ? 'bg-emerald-600'
      : stage === 'KANTA'
      ? 'bg-amber-500'
      : stage === 'LOADING'
      ? 'bg-blue-600'
      : stage === 'GATE_IN'
      ? 'bg-sky-600'
      : 'bg-slate-400';

  const truckTextClass =
    stage === 'OUT'
      ? 'text-emerald-700'
      : stage === 'KANTA'
      ? 'text-amber-700'
      : stage === 'LOADING'
      ? 'text-blue-700'
      : stage === 'GATE_IN'
      ? 'text-sky-700'
      : 'text-slate-600';

  return (
    <div
      className={`no-print select-none ${compact ? 'py-1' : 'py-1.5'} ${className}`}
      aria-label={`Truck dock stage: ${TRACK_STAGES[activeIdx]?.shortLabel || stage}`}
    >
      <div className="relative h-6 flex items-center mx-2">
        {/* Track Base */}
        <div className="w-full h-1.5 bg-slate-200 dark:bg-slate-700 rounded-full overflow-hidden">
          <div
            className={`gd-gauge-fill h-full rounded-full ${barColorClass} ${
              stage === 'LOADING' || stage === 'KANTA' ? 'gd-gauge-fill-active' : ''
            }`}
            style={{ width: `${Math.max(4, currentPct)}%` }}
          />
        </div>

        {/* Stage Nodes */}
        {TRACK_STAGES.map((st, idx) => {
          const passed = idx <= activeIdx;
          const isCurrent = idx === activeIdx;
          const cls = `w-2.5 h-2.5 rounded-full border transition-colors ${
            passed
              ? isOut
                ? 'bg-emerald-600 border-emerald-700'
                : 'bg-blue-600 border-blue-700'
              : 'bg-white border-slate-300'
          } ${isCurrent ? 'scale-125' : ''}`;
          return onSelectStage ? (
            <button
              key={st.id}
              type="button"
              onClick={() => onSelectStage(st.id)}
              title={`Set stage: ${st.shortLabel}`}
              className="absolute -translate-x-1/2 p-1 cursor-pointer focus:outline-none"
              style={{ left: `${st.pct}%` }}
            >
              <span className={`block ${cls}`} />
            </button>
          ) : (
            <span
              key={st.id}
              className={`absolute -translate-x-1/2 block ${cls}`}
              style={{ left: `${st.pct}%` }}
            />
          );
        })}

        {/* Gliding Truck Icon */}
        <div
          className={`gd-truck-track-marker absolute -translate-x-1/2 -top-0.5 pointer-events-none bg-white border border-slate-300 rounded px-1 py-0.2 shadow-2xs flex items-center ${truckTextClass}`}
          style={{ left: `${currentPct}%` }}
        >
          <Truck className="w-3.5 h-3.5" />
        </div>
      </div>

      {/* Stage Labels */}
      <div className="flex items-center justify-between text-[10px] font-medium px-0.5 mt-0.5">
        {TRACK_STAGES.map((st, idx) => {
          const isCurrent = idx === activeIdx;
          const textCls = isCurrent
            ? isOut
              ? 'text-emerald-800 font-bold'
              : 'text-slate-900 font-bold'
            : idx < activeIdx
            ? 'text-slate-600'
            : 'text-slate-400';
          return onSelectStage ? (
            <button
              key={st.id}
              type="button"
              onClick={() => onSelectStage(st.id)}
              className={`hover:underline cursor-pointer ${textCls}`}
            >
              {st.shortLabel}
            </button>
          ) : (
            <span key={st.id} className={textCls}>
              {st.shortLabel}
            </span>
          );
        })}
      </div>
    </div>
  );
};

/* =========================================================
   3. TRUCK WEIGHT / CAPACITY FUEL GAUGE
   ========================================================= */

interface TruckLoadGaugeProps {
  totalMt: number;
  capacityMt: number;
  totalBags: number;
  maxBags?: number;
  className?: string;
}

export const TruckLoadGauge: React.FC<TruckLoadGaugeProps> = ({
  totalMt,
  capacityMt,
  totalBags,
  maxBags = 0,
  className = '',
}) => {
  const hasCap = capacityMt > 0;
  const pct = hasCap ? Math.round((totalMt / capacityMt) * 100) : 0;
  const clampedWidth = hasCap ? Math.min(100, Math.max(3, pct)) : totalMt > 0 ? 45 : 0;
  const isOverMt = hasCap && totalMt > capacityMt + 0.001;
  const isOverBags = maxBags > 0 && totalBags > maxBags;
  const isOverloaded = isOverMt || isOverBags;
  const isOptimal = hasCap && !isOverloaded && pct >= 85;

  const fillClass = isOverloaded
    ? 'bg-red-600 gd-gauge-fill-active'
    : isOptimal
    ? 'bg-emerald-600'
    : hasCap && pct >= 60
    ? 'bg-blue-600'
    : 'bg-amber-500';

  return (
    <div className={`no-print flex items-center gap-2.5 text-[11px] ${className}`}>
      <div className="flex-1 min-w-[110px] max-w-[200px]">
        <div className="h-2 bg-slate-200 rounded-full overflow-hidden border border-slate-300/60">
          <div
            className={`gd-gauge-fill h-full rounded-full ${fillClass}`}
            style={{ width: `${clampedWidth}%` }}
          />
        </div>
      </div>
      <div className="font-mono-num whitespace-nowrap flex items-center gap-1.5">
        <span
          className={`font-bold ${
            isOverloaded
              ? 'text-red-700'
              : isOptimal
              ? 'text-emerald-700'
              : 'text-slate-800'
          }`}
        >
          {totalMt.toFixed(2)} MT
          {hasCap ? ` / ${capacityMt} MT (${pct}%)` : ''}
        </span>
        {isOverloaded && (
          <span className="gd-radar-pulse inline-flex items-center gap-1 px-1.5 py-0.2 rounded bg-red-100 text-red-800 border border-red-300 text-[10px] font-bold">
            <AlertTriangle className="w-2.5 h-2.5" />
            OVERLOAD
          </span>
        )}
      </div>
    </div>
  );
};

/* =========================================================
   4. VERIFIED MILESTONE STAMP BADGE
   ========================================================= */

interface VerifiedStampBadgeProps {
  label: string;
  sublabel?: string;
  tone?: 'emerald' | 'blue';
}

export const VerifiedStampBadge: React.FC<VerifiedStampBadgeProps> = ({
  label,
  sublabel,
  tone = 'emerald',
}) => {
  const cls =
    tone === 'emerald'
      ? 'bg-emerald-50 text-emerald-900 border-emerald-400'
      : 'bg-blue-50 text-blue-900 border-blue-400';

  return (
    <span
      className={`gd-milestone-pop no-print inline-flex items-center gap-1 px-2 py-0.5 rounded border text-[10px] font-bold uppercase tracking-wide whitespace-nowrap ${cls}`}
    >
      <CheckCircle2 className="w-3 h-3 shrink-0" />
      <span>{label}</span>
      {sublabel && <span className="font-mono-num opacity-80">· {sublabel}</span>}
    </span>
  );
};

/* =========================================================
   5. HEADER SOUND & VOICE CONTROLS POPOVER
   ========================================================= */

export const SoundControlsPopover: React.FC = () => {
  const [open, setOpen] = useState(false);
  const [settings, setSettings] = useState<SoundSettings>(() => loadSoundSettings());
  const containerRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => subscribeSoundSettings(setSettings), []);

  useEffect(() => {
    if (!open) return;
    const onPointerDown = (ev: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(ev.target as Node)) {
        setOpen(false);
      }
    };
    const onKeyDown = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') setOpen(false);
    };
    document.addEventListener('mousedown', onPointerDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [open]);

  const updateSettings = (patch: Partial<SoundSettings>) => {
    const next = saveSoundSettings({ ...settings, ...patch });
    setSettings(next);
  };

  return (
    <div ref={containerRef} className="relative shrink-0 no-print">
      <button
        type="button"
        onClick={() => setOpen((v) => !v)}
        title={`Sound & Voice Alerts (${
          settings.soundEnabled
            ? `${settings.soundProfile === 'scanner' ? 'Scanner' : 'Studio'}${
                settings.voiceAlertsEnabled ? ' + Voice' : ''
              }`
            : 'Muted'
        })`}
        aria-label="Sound and voice alert settings"
        className={`gd-action-btn inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium border rounded-md transition-colors whitespace-nowrap shrink-0 ${
          settings.soundEnabled
            ? 'text-teal-900 bg-teal-50 border-teal-300 hover:bg-teal-100 dark:text-teal-200 dark:bg-teal-950/60 dark:border-teal-700 dark:hover:bg-teal-900/60'
            : 'text-slate-500 bg-white border-slate-300 hover:bg-slate-50'
        }`}
      >
        {settings.soundEnabled ? (
          <Volume2 className="w-3.5 h-3.5 text-teal-700 dark:text-teal-300" />
        ) : (
          <VolumeX className="w-3.5 h-3.5 text-slate-400" />
        )}
        <span className="hidden xl:inline">
          {settings.soundEnabled
            ? settings.soundProfile === 'scanner'
              ? 'Scanner'
              : 'Sound'
            : 'Muted'}
        </span>
      </button>

      {open && (
        <div className="gd-toast-enter fixed inset-x-3 top-14 max-h-[82vh] overflow-y-auto md:inset-x-auto md:right-4 md:top-16 md:w-80 bg-white border border-slate-200 rounded-lg shadow-2xl p-3.5 z-50 text-xs space-y-3">
          <div className="flex items-center justify-between gap-2 border-b border-slate-100 pb-2">
            <span className="font-bold text-slate-900 flex items-center gap-1.5">
              <Volume2 className="w-3.5 h-3.5 text-teal-700" />
              Sound &amp; Voice Alerts
            </span>
            <button
              type="button"
              onClick={() => setOpen(false)}
              className="p-0.5 text-slate-400 hover:text-slate-700 rounded"
              aria-label="Close sound controls"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>

          {/* Master Mute Toggle */}
          <label className="flex items-center justify-between gap-2 cursor-pointer py-1">
            <div>
              <div className="font-semibold text-slate-800">Action Sound Effects</div>
              <div className="text-[11px] text-slate-500">
                SAP Clean, Demand Ready, QR Scan &amp; Alerts
              </div>
            </div>
            <input
              type="checkbox"
              checked={settings.soundEnabled}
              onChange={(e) => {
                const enabled = e.target.checked;
                updateSettings({ soundEnabled: enabled });
                if (enabled) playSoundFx('ui_step', { soundEnabled: true });
              }}
              className="w-4 h-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
            />
          </label>

          {/* Profile Switcher */}
          <div className="space-y-1.5">
            <div className="font-semibold text-slate-700">Sound Profile</div>
            <div className="grid grid-cols-2 gap-1.5">
              {(
                [
                  {
                    id: 'studio' as SoundProfile,
                    label: 'Soft Studio',
                    sub: 'Office desk chime',
                    icon: Sparkles,
                  },
                  {
                    id: 'scanner' as SoundProfile,
                    label: 'Godown Scanner',
                    sub: 'Crisp POS beep',
                    icon: ScanBarcode,
                  },
                ] as const
              ).map((opt) => {
                const Icon = opt.icon;
                const active = settings.soundProfile === opt.id;
                return (
                  <button
                    key={opt.id}
                    type="button"
                    disabled={!settings.soundEnabled}
                    onClick={() => {
                      updateSettings({ soundProfile: opt.id });
                      playSoundFx('clean_done', {
                        soundEnabled: true,
                        soundProfile: opt.id,
                      });
                    }}
                    className={`p-2 rounded-md border text-left transition-colors disabled:opacity-45 ${
                      active
                        ? 'bg-teal-50 border-teal-500 text-teal-950 dark:bg-teal-950/70 dark:border-teal-500 dark:text-teal-100'
                        : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100'
                    }`}
                  >
                    <div className="flex items-center gap-1 font-semibold text-[11px]">
                      <Icon className="w-3 h-3 shrink-0" />
                      <span>{opt.label}</span>
                    </div>
                    <div className="text-[10px] text-slate-500 mt-0.5">{opt.sub}</div>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Voice Alerts Toggle */}
          <label className="flex items-center justify-between gap-2 cursor-pointer py-1 border-t border-slate-100 pt-2">
            <div>
              <div className="font-semibold text-slate-800">Spoken Voice Alerts</div>
              <div className="text-[11px] text-slate-500">
                Speaks key status (e.g. Demand Ready, Overload Alert)
              </div>
            </div>
            <input
              type="checkbox"
              disabled={!settings.soundEnabled}
              checked={settings.voiceAlertsEnabled}
              onChange={(e) => {
                const on = e.target.checked;
                updateSettings({ voiceAlertsEnabled: on });
                if (on) speakAlert('Voice alerts enabled', { force: true });
              }}
              className="w-4 h-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600 disabled:opacity-45"
            />
          </label>

          {/* Volume Slider */}
          <div className="space-y-1 border-t border-slate-100 pt-2">
            <div className="flex items-center justify-between">
              <span className="font-semibold text-slate-700">Volume</span>
              <span className="font-mono-num text-[11px] font-bold text-slate-800">
                {Math.round(settings.volume * 100)}%
              </span>
            </div>
            <input
              type="range"
              min={20}
              max={100}
              step={5}
              disabled={!settings.soundEnabled}
              value={Math.round(settings.volume * 100)}
              onChange={(e) => updateSettings({ volume: Number(e.target.value) / 100 })}
              className="w-full accent-teal-700 disabled:opacity-45"
            />
          </div>

          {/* Test Audio Buttons */}
          <div className="flex items-center justify-between gap-2 pt-1">
            <button
              type="button"
              disabled={!settings.soundEnabled}
              onClick={() => {
                playSoundFx('clean_done');
                if (settings.voiceAlertsEnabled) {
                  speakAlert('Gaadi Dispatch sound check ready', { force: true });
                }
              }}
              className="flex-1 px-2.5 py-1.5 text-[11px] font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded disabled:opacity-45 transition-colors"
            >
              Test Chime
            </button>
            <button
              type="button"
              disabled={!settings.soundEnabled}
              onClick={() => playSoundFx('alert_warn')}
              className="px-2.5 py-1.5 text-[11px] font-semibold text-amber-900 bg-amber-50 hover:bg-amber-100 border border-amber-300 rounded disabled:opacity-45 transition-colors"
            >
              Test Alert
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
