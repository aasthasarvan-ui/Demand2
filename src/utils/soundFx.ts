export type SoundProfile = 'studio' | 'scanner';

export type SoundFxEvent =
  | 'clean_done'
  | 'demand_created'
  | 'obd_done'
  | 'scanner_beep'
  | 'export_ready'
  | 'cloud_sync'
  | 'alert_warn'
  | 'ui_step';

export interface SoundSettings {
  soundEnabled: boolean;
  soundProfile: SoundProfile;
  voiceAlertsEnabled: boolean;
  volume: number; // 0.2 .. 1.0
}

export const SOUND_SETTINGS_STORAGE_KEY = 'gaadidispatch_sound_settings_v1';
const SOUND_SETTINGS_EVENT = 'gaadidispatch_sound_settings_changed';

export const DEFAULT_SOUND_SETTINGS: SoundSettings = {
  soundEnabled: true,
  soundProfile: 'studio',
  voiceAlertsEnabled: false,
  volume: 0.75,
};

let sharedAudioCtx: AudioContext | null = null;
const lastPlayedAt = new Map<string, number>();

export function loadSoundSettings(): SoundSettings {
  if (typeof window === 'undefined') return { ...DEFAULT_SOUND_SETTINGS };
  try {
    const raw = window.localStorage.getItem(SOUND_SETTINGS_STORAGE_KEY);
    if (!raw) return { ...DEFAULT_SOUND_SETTINGS };
    const parsed = JSON.parse(raw) as Partial<SoundSettings>;
    const profile: SoundProfile =
      parsed.soundProfile === 'scanner' ? 'scanner' : 'studio';
    const vol = Number(parsed.volume);
    return {
      soundEnabled:
        typeof parsed.soundEnabled === 'boolean'
          ? parsed.soundEnabled
          : DEFAULT_SOUND_SETTINGS.soundEnabled,
      soundProfile: profile,
      voiceAlertsEnabled:
        typeof parsed.voiceAlertsEnabled === 'boolean'
          ? parsed.voiceAlertsEnabled
          : DEFAULT_SOUND_SETTINGS.voiceAlertsEnabled,
      volume:
        Number.isFinite(vol) && vol >= 0.1 && vol <= 1
          ? Math.round(vol * 100) / 100
          : DEFAULT_SOUND_SETTINGS.volume,
    };
  } catch {
    return { ...DEFAULT_SOUND_SETTINGS };
  }
}

export function saveSoundSettings(next: SoundSettings): SoundSettings {
  const sanitized: SoundSettings = {
    soundEnabled: Boolean(next.soundEnabled),
    soundProfile: next.soundProfile === 'scanner' ? 'scanner' : 'studio',
    voiceAlertsEnabled: Boolean(next.voiceAlertsEnabled),
    volume: Math.min(1, Math.max(0.15, Number(next.volume) || 0.75)),
  };
  if (typeof window !== 'undefined') {
    try {
      window.localStorage.setItem(
        SOUND_SETTINGS_STORAGE_KEY,
        JSON.stringify(sanitized)
      );
      window.dispatchEvent(
        new CustomEvent(SOUND_SETTINGS_EVENT, { detail: sanitized })
      );
    } catch {
      // Ignore storage quota errors
    }
  }
  return sanitized;
}

export function subscribeSoundSettings(
  cb: (settings: SoundSettings) => void
): () => void {
  if (typeof window === 'undefined') return () => {};
  const handler = () => cb(loadSoundSettings());
  window.addEventListener(SOUND_SETTINGS_EVENT, handler);
  window.addEventListener('storage', handler);
  return () => {
    window.removeEventListener(SOUND_SETTINGS_EVENT, handler);
    window.removeEventListener('storage', handler);
  };
}

function getAudioContext(): AudioContext | null {
  if (typeof window === 'undefined') return null;
  try {
    const win = window as unknown as {
      AudioContext?: typeof AudioContext;
      webkitAudioContext?: typeof AudioContext;
    };
    const Ctor = win.AudioContext || win.webkitAudioContext;
    if (!Ctor) return null;
    if (!sharedAudioCtx || sharedAudioCtx.state === 'closed') {
      sharedAudioCtx = new Ctor();
    }
    if (sharedAudioCtx.state === 'suspended') {
      void sharedAudioCtx.resume().catch(() => {});
    }
    return sharedAudioCtx;
  } catch {
    return null;
  }
}

interface ToneStep {
  freq: number;
  endFreq?: number;
  delayMs: number;
  durationMs: number;
  type: OscillatorType;
  gain: number;
}

function scheduleToneSequence(steps: ToneStep[], masterVolume: number): void {
  const ctx = getAudioContext();
  if (!ctx) return;
  try {
    const now = ctx.currentTime;
    const master = ctx.createGain();
    master.gain.setValueAtTime(
      Math.min(1, Math.max(0.1, masterVolume)),
      now
    );
    master.connect(ctx.destination);

    for (const s of steps) {
      const start = now + s.delayMs / 1000;
      const dur = Math.max(0.03, s.durationMs / 1000);
      const osc = ctx.createOscillator();
      const env = ctx.createGain();
      osc.type = s.type;
      osc.frequency.setValueAtTime(s.freq, start);
      if (s.endFreq && s.endFreq !== s.freq) {
        osc.frequency.exponentialRampToValueAtTime(
          Math.max(40, s.endFreq),
          start + dur
        );
      }

      const peak = Math.min(0.24, Math.max(0.01, s.gain));
      env.gain.setValueAtTime(0.0001, start);
      env.gain.exponentialRampToValueAtTime(peak, start + Math.min(0.014, dur * 0.25));
      env.gain.exponentialRampToValueAtTime(0.0001, start + dur);

      osc.connect(env);
      env.connect(master);
      osc.start(start);
      osc.stop(start + dur + 0.02);
    }
  } catch {
    // Web Audio API unavailable or blocked before user gesture
  }
}

function getToneSequence(
  event: SoundFxEvent,
  profile: SoundProfile
): ToneStep[] {
  if (profile === 'scanner') {
    // Crisp Godown / Zebra POS Scanner beeps
    switch (event) {
      case 'clean_done':
        return [
          { freq: 1320, delayMs: 0, durationMs: 70, type: 'triangle', gain: 0.11 },
          { freq: 1760, delayMs: 75, durationMs: 75, type: 'triangle', gain: 0.12 },
          { freq: 2349, delayMs: 155, durationMs: 110, type: 'sine', gain: 0.12 },
        ];
      case 'demand_created':
        return [
          { freq: 1568, delayMs: 0, durationMs: 65, type: 'triangle', gain: 0.11 },
          { freq: 2093, delayMs: 80, durationMs: 120, type: 'triangle', gain: 0.12 },
        ];
      case 'obd_done':
        return [
          { freq: 1975, delayMs: 0, durationMs: 55, type: 'square', gain: 0.06 },
          { freq: 2637, delayMs: 70, durationMs: 110, type: 'triangle', gain: 0.12 },
        ];
      case 'scanner_beep':
        return [
          { freq: 2250, delayMs: 0, durationMs: 65, type: 'square', gain: 0.065 },
        ];
      case 'export_ready':
        return [
          { freq: 1480, delayMs: 0, durationMs: 60, type: 'sine', gain: 0.1 },
          { freq: 1975, delayMs: 65, durationMs: 90, type: 'sine', gain: 0.1 },
        ];
      case 'cloud_sync':
        return [
          { freq: 880, endFreq: 1320, delayMs: 0, durationMs: 95, type: 'sine', gain: 0.085 },
        ];
      case 'alert_warn':
        return [
          { freq: 520, delayMs: 0, durationMs: 95, type: 'sawtooth', gain: 0.075 },
          { freq: 410, delayMs: 120, durationMs: 145, type: 'sawtooth', gain: 0.075 },
        ];
      case 'ui_step':
      default:
        return [
          { freq: 1650, delayMs: 0, durationMs: 38, type: 'sine', gain: 0.06 },
        ];
    }
  }

  // Soft Studio (default): warm marimba / glass chimes suitable for billing desk
  switch (event) {
    case 'clean_done':
      return [
        { freq: 523.25, delayMs: 0, durationMs: 110, type: 'sine', gain: 0.11 },
        { freq: 659.25, delayMs: 85, durationMs: 115, type: 'sine', gain: 0.11 },
        { freq: 783.99, delayMs: 170, durationMs: 190, type: 'triangle', gain: 0.12 },
      ];
    case 'demand_created':
      return [
        { freq: 587.33, delayMs: 0, durationMs: 105, type: 'sine', gain: 0.11 },
        { freq: 880, delayMs: 90, durationMs: 185, type: 'triangle', gain: 0.12 },
      ];
    case 'obd_done':
      return [
        { freq: 659.25, delayMs: 0, durationMs: 80, type: 'sine', gain: 0.1 },
        { freq: 987.77, delayMs: 78, durationMs: 95, type: 'sine', gain: 0.11 },
        { freq: 1318.5, delayMs: 165, durationMs: 170, type: 'sine', gain: 0.11 },
      ];
    case 'scanner_beep':
      return [
        { freq: 1046.5, endFreq: 1318.5, delayMs: 0, durationMs: 75, type: 'sine', gain: 0.1 },
      ];
    case 'export_ready':
      return [
        { freq: 698.46, delayMs: 0, durationMs: 90, type: 'sine', gain: 0.095 },
        { freq: 1046.5, delayMs: 85, durationMs: 135, type: 'sine', gain: 0.1 },
      ];
    case 'cloud_sync':
      return [
        { freq: 587.33, endFreq: 783.99, delayMs: 0, durationMs: 115, type: 'sine', gain: 0.075 },
      ];
    case 'alert_warn':
      return [
        { freq: 349.23, delayMs: 0, durationMs: 120, type: 'triangle', gain: 0.1 },
        { freq: 293.66, delayMs: 145, durationMs: 170, type: 'triangle', gain: 0.1 },
      ];
    case 'ui_step':
    default:
      return [
        { freq: 720, endFreq: 860, delayMs: 0, durationMs: 48, type: 'sine', gain: 0.055 },
      ];
  }
}

export function playSoundFx(
  event: SoundFxEvent,
  overrideSettings?: Partial<SoundSettings>
): void {
  if (typeof window === 'undefined') return;
  const settings = { ...loadSoundSettings(), ...overrideSettings };
  if (!settings.soundEnabled) return;

  const nowMs = Date.now();
  const minCooldown = event === 'ui_step' ? 80 : 160;
  const prev = lastPlayedAt.get(event) || 0;
  if (nowMs - prev < minCooldown) return;
  lastPlayedAt.set(event, nowMs);

  const steps = getToneSequence(event, settings.soundProfile);
  scheduleToneSequence(steps, settings.volume);
}

export function speakAlert(
  text: string,
  options?: { force?: boolean }
): void {
  if (typeof window === 'undefined') return;
  const clean = text.trim();
  if (!clean) return;

  const settings = loadSoundSettings();
  if (!options?.force && (!settings.soundEnabled || !settings.voiceAlertsEnabled)) {
    return;
  }

  const nowMs = Date.now();
  const prev = lastPlayedAt.get('__voice__') || 0;
  if (!options?.force && nowMs - prev < 1800) return;
  lastPlayedAt.set('__voice__', nowMs);

  try {
    const synth = window.speechSynthesis;
    if (!synth || typeof SpeechSynthesisUtterance === 'undefined') return;
    synth.cancel();
    const utter = new SpeechSynthesisUtterance(clean);
    utter.lang = 'en-IN';
    utter.rate = 1.05;
    utter.pitch = 1.0;
    utter.volume = Math.min(1, Math.max(0.25, settings.volume));
    synth.speak(utter);
  } catch {
    // Speech synthesis unavailable in current runtime
  }
}

export function classifyToastSound(
  type: 'info' | 'success' | 'warning' | 'error',
  title: string,
  message: string
): { sound: SoundFxEvent | null; spokenText?: string } {
  const t = `${title} ${message}`.toLowerCase();

  // Keep background/passive messages quiet so office desk isn't disturbed
  if (
    t.includes('offline mode') ||
    t.includes('auto-save paused') ||
    t.includes('auto-save enabled')
  ) {
    return { sound: null };
  }

  if (type === 'error' || type === 'warning') {
    const spoken =
      type === 'error'
        ? `Error. ${title}`
        : t.includes('overload') || t.includes('short') || t.includes('credit') || t.includes('kanta')
        ? `Alert. ${title}`
        : undefined;
    return { sound: 'alert_warn', spokenText: spoken };
  }

  if (t.includes('cleaned') || t.includes('pending') && t.includes('import')) {
    return { sound: 'clean_done', spokenText: `${title}` };
  }
  if (t.includes('obd') || t.includes('dispatched') || t.includes('gate out')) {
    return { sound: 'obd_done', spokenText: title };
  }
  if (t.includes('demand') && (t.includes('generated') || t.includes('created') || t.includes('saved') || t.includes('split'))) {
    return { sound: 'demand_created', spokenText: title };
  }
  if (t.includes('qr') && (t.includes('decoded') || t.includes('scanned') || t.includes('loaded'))) {
    return { sound: 'scanner_beep', spokenText: 'QR decoded' };
  }
  if (t.includes('.xlsx') || t.includes('.pdf') || t.includes('.json') || t.includes('exported') || t.includes('downloaded') || t.includes('backup')) {
    return { sound: 'export_ready' };
  }
  if (t.includes('cloud') || t.includes('synced')) {
    return { sound: 'cloud_sync' };
  }
  if (type === 'success') {
    return { sound: 'ui_step' };
  }
  return { sound: null };
}
