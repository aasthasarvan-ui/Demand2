import {
  ArchiveRecord,
  BulkObdPairMatch,
  CleanedOrderRow,
  DayCloseRecord,
  DemandLogisticsMeta,
  DuplicatePendingGroup,
  MultiTruckBatchLine,
  PartyRouteMasterEntry,
  QuickInputDraftSnapshot,
  QuickPlanMode,
  ShortNameAliases,
  UndoActionSnapshot,
  VehicleDirectoryEntry,
  VehicleWarningEntry,
} from '../types/demand';
import { extractDigits } from './colorEngine';
import {
  buildOrderPlanKey,
  buildPlannedQtyMap,
  generateDemandInTypedSequence,
  getDistinctDemandSummaries,
  normalizeDateIso,
  parseUnitWeightKg,
  routeMatches,
  tokenizeInSequence,
} from './demandEngine';

const SHORT_NAME_ALIASES_KEY = 'gd_short_name_aliases_v1';
const SHORT_NAME_DISMISSED_KEY = 'gd_short_name_dismissed_v1';
const AUTO_DRAFT_KEY = 'gd_quick_input_auto_draft_v1';
const UNDO_SNAPSHOTS_KEY = 'gd_recent_undo_snapshots_v1';
const DAY_CLOSE_RECORDS_KEY = 'gd_day_close_records_v1';
const VEHICLE_WARNINGS_KEY = 'gd_vehicle_warnings_v1';

function readJsonStorage<T>(key: string, fallback: T): T {
  try {
    if (typeof localStorage === 'undefined') return fallback;
    const raw = localStorage.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

function writeJsonStorage<T>(key: string, value: T): void {
  try {
    if (typeof localStorage === 'undefined') return;
    localStorage.setItem(key, JSON.stringify(value));
  } catch {
    // ignore storage quota errors
  }
}

/* =========================================================
   #2 SHORT-NAME / NICKNAME MAPPING (MATERIALS & PARTIES)
   ========================================================= */

export function normalizeAliasCode(raw?: string): string {
  return String(raw ?? '').trim().toUpperCase();
}

export function loadShortNameAliases(): ShortNameAliases {
  const parsed = readJsonStorage<Partial<ShortNameAliases>>(SHORT_NAME_ALIASES_KEY, {});
  return {
    materials: parsed?.materials && typeof parsed.materials === 'object' ? parsed.materials : {},
    parties: parsed?.parties && typeof parsed.parties === 'object' ? parsed.parties : {},
  };
}

export function saveShortNameAliases(next: ShortNameAliases): ShortNameAliases {
  const clean: ShortNameAliases = {
    materials: {},
    parties: {},
  };
  for (const [k, v] of Object.entries(next.materials || {})) {
    const ck = normalizeAliasCode(k);
    const cv = String(v || '').trim().toUpperCase();
    if (ck && cv) clean.materials[ck] = cv;
  }
  for (const [k, v] of Object.entries(next.parties || {})) {
    const ck = normalizeAliasCode(k);
    const cv = String(v || '').trim();
    if (ck && cv) clean.parties[ck] = cv;
  }
  writeJsonStorage(SHORT_NAME_ALIASES_KEY, clean);
  return clean;
}

export interface DismissedShortNameKeys {
  materials: string[];
  parties: string[];
}

export function loadDismissedShortNameKeys(): DismissedShortNameKeys {
  const parsed = readJsonStorage<Partial<DismissedShortNameKeys>>(SHORT_NAME_DISMISSED_KEY, {});
  return {
    materials: Array.isArray(parsed?.materials)
      ? Array.from(new Set(parsed.materials.map((x) => normalizeAliasCode(x)).filter(Boolean)))
      : [],
    parties: Array.isArray(parsed?.parties)
      ? Array.from(new Set(parsed.parties.map((x) => normalizeAliasCode(x)).filter(Boolean)))
      : [],
  };
}

export function saveDismissedShortNameKeys(next: DismissedShortNameKeys): DismissedShortNameKeys {
  const clean: DismissedShortNameKeys = {
    materials: Array.from(new Set((next.materials || []).map((x) => normalizeAliasCode(x)).filter(Boolean))),
    parties: Array.from(new Set((next.parties || []).map((x) => normalizeAliasCode(x)).filter(Boolean))),
  };
  writeJsonStorage(SHORT_NAME_DISMISSED_KEY, clean);
  return clean;
}

export function getMaterialShortLabel(
  materialCode: string,
  aliases?: ShortNameAliases
): string {
  if (!aliases) return '';
  const code = normalizeAliasCode(materialCode);
  if (!code) return '';
  return aliases.materials[code] || aliases.materials[code.replace(/^0+/, '')] || '';
}

export function getPartyShortLabel(
  drCode: string,
  agNo?: string,
  aliases?: ShortNameAliases
): string {
  if (!aliases) return '';
  const dr = normalizeAliasCode(drCode);
  if (dr && aliases.parties[dr]) return aliases.parties[dr];
  const ag = normalizeAliasCode(agNo);
  if (ag && aliases.parties[ag]) return aliases.parties[ag];
  return '';
}

export function expandAliasTokensInInput(
  rawParties: string,
  aliases: ShortNameAliases
): string {
  const tokens = tokenizeInSequence(rawParties);
  if (tokens.length === 0) return rawParties;

  const partyReverseMap = new Map<string, string>();
  for (const [drOrAg, nick] of Object.entries(aliases.parties || {})) {
    const cleanNick = nick.trim().toUpperCase().replace(/\s+/g, '');
    if (cleanNick && !partyReverseMap.has(cleanNick)) {
      partyReverseMap.set(cleanNick, drOrAg.trim().toUpperCase());
    }
  }

  const matReverseMap = new Map<string, string>();
  for (const [matCode, nick] of Object.entries(aliases.materials || {})) {
    const cleanNick = nick.trim().toUpperCase().replace(/\s+/g, '');
    if (cleanNick && !matReverseMap.has(cleanNick)) {
      matReverseMap.set(cleanNick, matCode.trim().toUpperCase());
    }
  }

  let changed = false;
  const resolved = tokens.map((tok) => {
    const suffixMatch = tok.match(/^(.+?)(\s*(?:\([^)]*\)|\[[^\]]*\]))$/);
    const mainPart = suffixMatch ? suffixMatch[1] : tok;
    let suffixPart = suffixMatch ? suffixMatch[2] : '';

    const capMatch = mainPart.match(/^(.+?)(\s*[=:]\s*\d+)$/);
    const headRaw = capMatch ? capMatch[1] : mainPart;
    const capSuffix = capMatch ? capMatch[2] : '';

    const cleanHead = headRaw.trim().toUpperCase().replace(/\s+/g, '');
    const mappedParty = partyReverseMap.get(cleanHead);
    let nextHead = headRaw;
    if (mappedParty && mappedParty !== cleanHead) {
      changed = true;
      nextHead = mappedParty;
    }

    if (suffixPart && matReverseMap.size > 0) {
      const openCh = suffixPart.trim()[0];
      const closeCh = openCh === '[' ? ']' : ')';
      const inner = suffixPart.trim().slice(1, -1);
      const parts = inner.split(/([,;/+\s]+)/);
      let innerChanged = false;
      const expandedParts = parts.map((seg) => {
        if (!seg || /^[,;/+\s]+$/.test(seg)) return seg;
        const m = seg.match(/^([-!]?)(.+?)(\s*[=:]\s*\d+)?$/);
        if (!m) return seg;
        const prefix = m[1] || '';
        const skuKey = (m[2] || '').trim().toUpperCase().replace(/\s+/g, '');
        const qtyTail = m[3] || '';
        const mappedMat = matReverseMap.get(skuKey);
        if (mappedMat && mappedMat !== skuKey) {
          innerChanged = true;
          return `${prefix}${mappedMat}${qtyTail}`;
        }
        return seg;
      });
      if (innerChanged) {
        changed = true;
        suffixPart = `${openCh}${expandedParts.join('')}${closeCh}`;
      }
    }

    return `${nextHead}${capSuffix}${suffixPart}`;
  });
  return changed ? resolved.join(' ') : rawParties;
}

const MATERIAL_FILLER_WORDS = new Set([
  'KG',
  'KGS',
  'KILO',
  'BAG',
  'BAGS',
  'BORI',
  'GM',
  'GMS',
  'G',
  'LTR',
  'LTRS',
  'LT',
  'L',
  'ML',
  'MT',
  'TON',
  'TONS',
  'PACK',
  'PKT',
  'PKTS',
  'POUCH',
  'DRUM',
  'BUCKET',
  'HDPE',
  'PP',
  'THE',
  'AND',
  'OF',
  'FOR',
  'WITH',
  'IN',
  'NO',
  'GRADE',
  'TYPE',
]);

function extractMaterialWordsAndWeight(desc: string): {
  words: string[];
  weightSuffix: string;
} {
  const up = String(desc || '').toUpperCase();
  let weightSuffix = '';
  const weightMatch = up.match(/\b(\d+(?:\.\d+)?)\s*(?:KG|KGS|KILO|GM|GMS|G|L|LT|LTR|LTRS|ML|MT|TON)\b/i);
  if (weightMatch) {
    weightSuffix = weightMatch[1].replace(/\./g, '');
  } else {
    const trailingNum = up.match(/\b(5|10|15|20|25|30|40|45|50|60|75|100)\b\s*$/);
    if (trailingNum) weightSuffix = trailingNum[1];
  }

  const withoutWeight = weightMatch
    ? `${up.slice(0, weightMatch.index)} ${up.slice((weightMatch.index || 0) + weightMatch[0].length)}`
    : up;

  const rawWords = withoutWeight
    .replace(/[^A-Z0-9]+/g, ' ')
    .trim()
    .split(/\s+/)
    .filter(Boolean);

  const words = rawWords.filter(
    (w) => !MATERIAL_FILLER_WORDS.has(w) && !(weightSuffix && w === weightSuffix) && /[A-Z]/.test(w)
  );
  return { words, weightSuffix };
}

export function generateAutoMaterialShortNames(
  materials: Array<{ materialCode: string; productDescription: string }>,
  existingAliases: ShortNameAliases,
  options?: { forceRegenerate?: boolean; dismissedCodes?: Set<string> }
): {
  materials: Record<string, string>;
  addedCount: number;
  regeneratedCount: number;
} {
  const force = Boolean(options?.forceRegenerate);
  const dismissed = options?.dismissedCodes;
  const nextMaterials: Record<string, string> = {};
  const usedUpper = new Set<string>();

  if (!force) {
    for (const [k, v] of Object.entries(existingAliases?.materials || {})) {
      const ck = normalizeAliasCode(k);
      const cv = String(v || '').trim().toUpperCase();
      if (!ck || !cv) continue;
      nextMaterials[ck] = cv;
      usedUpper.add(cv);
    }
  }

  let addedCount = 0;
  let regeneratedCount = 0;

  const sorted = [...materials]
    .map((m) => ({
      mc: normalizeAliasCode(m.materialCode),
      desc: String(m.productDescription || '').trim(),
    }))
    .filter((m) => m.mc)
    .sort((a, b) => a.mc.localeCompare(b.mc));

  for (const item of sorted) {
    if (!force) {
      if (nextMaterials[item.mc] || dismissed?.has(item.mc)) continue;
    }

    const { words, weightSuffix } = extractMaterialWordsAndWeight(item.desc);
    const mcAlnum = item.mc.replace(/[^A-Z0-9]/g, '');
    const mcTail = mcAlnum.slice(-2) || mcAlnum.slice(-1) || '1';

    let primaryBase = '';
    if (words.length >= 2 && weightSuffix) {
      primaryBase = `${words.slice(0, 4).map((w) => w[0]).join('')}${weightSuffix}`;
    } else if (words.length === 1 && weightSuffix) {
      primaryBase = `${words[0].slice(0, 4)}${weightSuffix}`;
    } else if (words.length >= 2) {
      primaryBase =
        words.length >= 3
          ? words.slice(0, 4).map((w) => w[0]).join('')
          : `${words[0].slice(0, 3)}${words[1].slice(0, 2)}`;
    } else if (words.length === 1) {
      primaryBase = words[0].slice(0, 6);
    } else {
      primaryBase = `M${mcAlnum.slice(-5) || item.mc.slice(0, 5)}`;
    }

    const candidates: string[] = [primaryBase];
    if (words.length >= 2) {
      candidates.push(
        `${words
          .slice(0, 3)
          .map((w, i) => w.slice(0, i === 0 ? 2 : 1))
          .join('')}${weightSuffix}`
      );
      candidates.push(`${words[0].slice(0, 2)}${words[1].slice(0, 2)}${weightSuffix}`);
      candidates.push(`${words[0].slice(0, 3)}${words[1][0]}${weightSuffix}`);
    } else if (words.length === 1 && weightSuffix) {
      candidates.push(`${words[0].slice(0, 5)}${weightSuffix}`);
      candidates.push(`${words[0].slice(0, 3)}${weightSuffix}${mcTail}`);
    }
    candidates.push(`${primaryBase}${mcTail}`);
    candidates.push(`${primaryBase}_${mcAlnum.slice(-3) || mcTail}`);

    let chosen = candidates.find((c) => c && !usedUpper.has(c)) || '';
    if (!chosen) {
      let seq = 2;
      while (usedUpper.has(`${primaryBase}${seq}`)) seq += 1;
      chosen = `${primaryBase}${seq}`;
    }

    usedUpper.add(chosen);
    const hadPrev = Boolean(existingAliases?.materials?.[item.mc]);
    nextMaterials[item.mc] = chosen;
    if (hadPrev) regeneratedCount += 1;
    else addedCount += 1;
  }

  return { materials: nextMaterials, addedCount, regeneratedCount };
}

const PARTY_NOISE_WORDS = new Set([
  'MS',
  'SHRI',
  'SHREE',
  'SHRE',
  'SRI',
  'MR',
  'MRS',
  'SMT',
  'DR',
  'MESSRS',
  'NEW',
  'TRADERS',
  'TRADER',
  'TRADING',
  'ENTERPRISES',
  'ENTERPRISE',
  'AGENCIES',
  'AGENCY',
  'BUILDERS',
  'BUILDER',
  'HARDWARE',
  'MATERIALS',
  'MATERIAL',
  'STORE',
  'STORES',
  'KENDRA',
  'DAIRY',
  'FARM',
  'FARMS',
  'FEEDS',
  'FEED',
  'AGRO',
  'CEMENT',
  'SUPPLIERS',
  'SUPPLIER',
  'DISTRIBUTORS',
  'DISTRIBUTOR',
  'PVT',
  'PRIVATE',
  'LTD',
  'LIMITED',
  'LLP',
  'CO',
  'COMPANY',
  'INDIA',
  'BROTHERS',
  'BROS',
  'SONS',
  'ASSOCIATES',
  'CORP',
  'CORPORATION',
  'PROVISION',
  'GENERAL',
  'MERCHANT',
  'MERCHANTS',
  'CENTRE',
  'CENTER',
  'AND',
  'OF',
  'THE',
  'AG',
  'POS',
]);

function extractPartyNickWords(partyName: string): { cleanWords: string[]; allAlphaWords: string[] } {
  const up = String(partyName || '')
    .toUpperCase()
    .replace(/^\s*M\s*\/\s*S\.?\s+/g, ' ')
    .replace(/\bM\s*\/\s*S\b/g, ' ')
    .replace(/^\s*M\s+S\s+/g, ' ')
    .replace(/\b(?:AG|DR|POS)\s*[-:#]?\s*\d+\b/g, ' ')
    .replace(/[^A-Z0-9]+/g, ' ')
    .trim();
  const tokens = up.split(/\s+/).filter(Boolean);
  const allAlphaWords = tokens.filter((w) => /[A-Z]/.test(w));
  const cleanWords = tokens.filter((w) => /[A-Z]/.test(w) && !PARTY_NOISE_WORDS.has(w));
  return {
    cleanWords: cleanWords.length > 0 ? cleanWords : allAlphaWords,
    allAlphaWords,
  };
}

function isUnsafeNumericNick(nickUpper: string, reservedCodes: Set<string>): boolean {
  if (!nickUpper || nickUpper.length < 3) return true;
  if (!/[A-Z]/.test(nickUpper)) return true;
  if (/^(?:DR|AG|POS|SO|CLR)?\d+$/.test(nickUpper)) return true;
  if (reservedCodes.has(nickUpper)) return true;
  return false;
}

export function generateAutoPartyShortNames(
  parties: Array<{ drCode?: string; agNo?: string; partyName?: string }>,
  existingAliases: ShortNameAliases,
  options?: { forceRegenerate?: boolean; dismissedKeys?: Set<string> }
): {
  parties: Record<string, string>;
  addedCount: number;
  regeneratedCount: number;
} {
  const force = Boolean(options?.forceRegenerate);
  const dismissed = options?.dismissedKeys;
  const nextParties: Record<string, string> = {};
  const usedUpper = new Set<string>();
  const reservedCodes = new Set<string>();

  for (const p of parties) {
    const dr = normalizeAliasCode(p.drCode).replace(/\s+/g, '');
    const ag = normalizeAliasCode(p.agNo).replace(/\s+/g, '');
    if (dr) reservedCodes.add(dr);
    if (ag) reservedCodes.add(ag);
  }

  if (!force) {
    for (const [k, v] of Object.entries(existingAliases?.parties || {})) {
      const ck = normalizeAliasCode(k);
      const cv = String(v || '').trim();
      const cu = cv.toUpperCase().replace(/\s+/g, '');
      if (!ck || !cv || !cu) continue;
      nextParties[ck] = cv;
      usedUpper.add(cu);
    }
  }

  let addedCount = 0;
  let regeneratedCount = 0;

  const deduped = new Map<string, { pk: string; partyName: string; codeTailDigits: string }>();
  for (const p of parties) {
    const dr = normalizeAliasCode(p.drCode);
    const ag = normalizeAliasCode(p.agNo);
    const pk = dr || ag;
    if (!pk) continue;
    if (!deduped.has(pk)) {
      const digitsSource = ag || dr;
      const digitsMatch = digitsSource.match(/(\d+)/);
      const codeTailDigits = digitsMatch ? digitsMatch[1].slice(-2) : '';
      deduped.set(pk, {
        pk,
        partyName: String(p.partyName || '').trim(),
        codeTailDigits,
      });
    } else if (!deduped.get(pk)!.partyName && p.partyName) {
      deduped.get(pk)!.partyName = String(p.partyName).trim();
    }
  }

  const sorted = Array.from(deduped.values()).sort((a, b) => a.pk.localeCompare(b.pk));

  for (const item of sorted) {
    if (!force) {
      if (nextParties[item.pk] || dismissed?.has(item.pk)) continue;
    }

    const { cleanWords, allAlphaWords } = extractPartyNickWords(item.partyName);
    let base = '';
    if (cleanWords.length === 0) {
      base = `PARTY${item.codeTailDigits || item.pk.replace(/[^A-Z0-9]/g, '').slice(-4)}`;
    } else if (cleanWords[0].length <= 2 && cleanWords.length >= 2) {
      const combined = cleanWords
        .slice(0, cleanWords[1].length <= 2 && cleanWords.length >= 3 ? 3 : 2)
        .join('');
      base = combined.slice(0, 10);
    } else {
      base = cleanWords[0].slice(0, 9);
    }

    const extraWord =
      allAlphaWords.find((w) => !cleanWords.slice(0, 2).includes(w) && w.length >= 2) ||
      cleanWords[2] ||
      '';
    if (base.length < 3 && extraWord) {
      base = `${base}${extraWord.slice(0, 3)}`.slice(0, 9);
    } else if (base.length < 3 && item.codeTailDigits) {
      base = `${base}${item.codeTailDigits}`;
    }
    if (isUnsafeNumericNick(base, new Set())) {
      base = `PTY${item.codeTailDigits || 'A'}`;
    }

    const candidates: string[] = [base];
    const secondWord = cleanWords[1] || extraWord;
    if (secondWord) {
      candidates.push(`${base.slice(0, 6)}${secondWord.slice(0, 2)}`);
      candidates.push(`${base.slice(0, 5)}${secondWord.slice(0, 3)}`);
    }
    if (item.codeTailDigits) {
      candidates.push(`${base.slice(0, 7)}${item.codeTailDigits}`);
    }

    let chosen =
      candidates.find((c) => !isUnsafeNumericNick(c, reservedCodes) && !usedUpper.has(c)) || '';
    if (!chosen) {
      let seq = 2;
      while (
        isUnsafeNumericNick(`${base.slice(0, 7)}${seq}`, reservedCodes) ||
        usedUpper.has(`${base.slice(0, 7)}${seq}`)
      ) {
        seq += 1;
      }
      chosen = `${base.slice(0, 7)}${seq}`;
    }

    usedUpper.add(chosen);
    const hadPrev = Boolean(existingAliases?.parties?.[item.pk]);
    nextParties[item.pk] = chosen;
    if (hadPrev) regeneratedCount += 1;
    else addedCount += 1;
  }

  return { parties: nextParties, addedCount, regeneratedCount };
}

export function ensureAutoShortNameAliases(params: {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  partyRouteMaster?: Array<{ drCode?: string; agNo?: string; partyName?: string }>;
  currentAliases: ShortNameAliases;
  dismissed?: DismissedShortNameKeys;
  forceRegenerateMaterials?: boolean;
  forceRegenerateParties?: boolean;
}): {
  nextAliases: ShortNameAliases;
  addedMaterials: number;
  addedParties: number;
  regeneratedMaterials: number;
  regeneratedParties: number;
} {
  const matMap = new Map<string, string>();
  const partyList: Array<{ drCode?: string; agNo?: string; partyName?: string }> = [];

  for (const p of params.partyRouteMaster || []) {
    partyList.push({ drCode: p.drCode, agNo: p.agNo, partyName: p.partyName });
  }
  for (const r of params.cleanedData) {
    const mc = normalizeAliasCode(r.productCode);
    if (mc && !matMap.has(mc)) matMap.set(mc, r.productDescription || '');
    partyList.push({ drCode: r.drCode, agNo: r.agency, partyName: r.partyName });
  }
  for (const r of params.archive) {
    const mc = normalizeAliasCode(r.materialCode);
    if (mc && !matMap.has(mc)) matMap.set(mc, r.productDescription || '');
    partyList.push({ drCode: r.drCode, agNo: r.agNo, partyName: r.partyName });
  }

  const materialsInput = Array.from(matMap.entries()).map(([materialCode, productDescription]) => ({
    materialCode,
    productDescription,
  }));

  const matRes = generateAutoMaterialShortNames(materialsInput, params.currentAliases, {
    forceRegenerate: params.forceRegenerateMaterials,
    dismissedCodes: new Set(params.dismissed?.materials || []),
  });
  const partyRes = generateAutoPartyShortNames(partyList, params.currentAliases, {
    forceRegenerate: params.forceRegenerateParties,
    dismissedKeys: new Set(params.dismissed?.parties || []),
  });

  return {
    nextAliases: {
      materials: matRes.materials,
      parties: partyRes.parties,
    },
    addedMaterials: matRes.addedCount,
    addedParties: partyRes.addedCount,
    regeneratedMaterials: matRes.regeneratedCount,
    regeneratedParties: partyRes.regeneratedCount,
  };
}

/* =========================================================
   A. QUICK INPUT AUTO-DRAFT RECOVERY
   ========================================================= */

export function loadQuickInputAutoDraft(): QuickInputDraftSnapshot | null {
  const draft = readJsonStorage<QuickInputDraftSnapshot | null>(AUTO_DRAFT_KEY, null);
  if (!draft) return null;
  const hasContent =
    Boolean(draft.vehicleNo?.trim()) ||
    Boolean(draft.rawParties?.trim()) ||
    Boolean(draft.posCode?.trim()) ||
    Boolean(draft.quickFreightRate?.trim()) ||
    Boolean(draft.quickDriverContact?.trim());
  return hasContent ? draft : null;
}

export function saveQuickInputAutoDraft(draft: QuickInputDraftSnapshot): void {
  const hasContent =
    Boolean(draft.vehicleNo?.trim()) ||
    Boolean(draft.rawParties?.trim()) ||
    Boolean(draft.posCode?.trim()) ||
    Boolean(draft.quickFreightRate?.trim()) ||
    Boolean(draft.quickDriverContact?.trim());
  if (!hasContent) {
    clearQuickInputAutoDraft();
    return;
  }
  writeJsonStorage(AUTO_DRAFT_KEY, draft);
}

export function clearQuickInputAutoDraft(): void {
  try {
    if (typeof localStorage === 'undefined') return;
    localStorage.removeItem(AUTO_DRAFT_KEY);
  } catch {
    // ignore
  }
}

/* =========================================================
   #5 1-CLICK UNDO MISTAKE SNAPSHOTS & EVENING DAY-CLOSE LOCK
   ========================================================= */

export function loadUndoSnapshots(): UndoActionSnapshot[] {
  const list = readJsonStorage<UndoActionSnapshot[]>(UNDO_SNAPSHOTS_KEY, []);
  return Array.isArray(list) ? list.slice(0, 5) : [];
}

export function pushUndoSnapshotToList(
  prev: UndoActionSnapshot[],
  entry: Omit<UndoActionSnapshot, 'id' | 'createdAtIso'>
): UndoActionSnapshot[] {
  const snap: UndoActionSnapshot = {
    id: `undo_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    label: entry.label,
    detail: entry.detail,
    createdAtIso: new Date().toISOString(),
    archive: JSON.parse(JSON.stringify(entry.archive || [])),
    demandMeta: JSON.parse(JSON.stringify(entry.demandMeta || {})),
    colorCounter: entry.colorCounter || 0,
  };
  const next = [snap, ...prev].slice(0, 5);
  writeJsonStorage(UNDO_SNAPSHOTS_KEY, next);
  return next;
}

export function removeUndoSnapshotFromList(
  prev: UndoActionSnapshot[],
  snapId: string
): UndoActionSnapshot[] {
  const next = prev.filter((s) => s.id !== snapId);
  writeJsonStorage(UNDO_SNAPSHOTS_KEY, next);
  return next;
}

export function loadDayCloseRecords(): Record<string, DayCloseRecord> {
  const raw = readJsonStorage<Record<string, DayCloseRecord>>(DAY_CLOSE_RECORDS_KEY, {});
  return raw && typeof raw === 'object' ? raw : {};
}

export function saveDayCloseRecords(
  records: Record<string, DayCloseRecord>
): Record<string, DayCloseRecord> {
  writeJsonStorage(DAY_CLOSE_RECORDS_KEY, records);
  return records;
}

export function isDateLockedByDayClose(
  dateTimeOrIso: string | undefined,
  dayCloseRecords: Record<string, DayCloseRecord>
): DayCloseRecord | null {
  const iso = normalizeDateIso(dateTimeOrIso);
  if (!iso) return null;
  const rec = dayCloseRecords[iso];
  return rec && rec.locked ? rec : null;
}

/* =========================================================
   D. VEHICLE / DRIVER WARNING & HOLD FLAGS
   ========================================================= */

export function normalizeVehicleWarningKey(vehNo?: string): string {
  return String(vehNo ?? '').trim().toUpperCase().replace(/\s+/g, '');
}

export function loadVehicleWarnings(): Record<string, VehicleWarningEntry> {
  const raw = readJsonStorage<Record<string, VehicleWarningEntry>>(VEHICLE_WARNINGS_KEY, {});
  return raw && typeof raw === 'object' ? raw : {};
}

export function saveVehicleWarnings(
  next: Record<string, VehicleWarningEntry>
): Record<string, VehicleWarningEntry> {
  writeJsonStorage(VEHICLE_WARNINGS_KEY, next);
  return next;
}

export function getVehicleWarning(
  vehNo: string | undefined,
  warnings: Record<string, VehicleWarningEntry>
): VehicleWarningEntry | null {
  const k = normalizeVehicleWarningKey(vehNo);
  if (!k) return null;
  return warnings[k] || null;
}

/* =========================================================
   B. DUPLICATE PENDING ORDER DETECTOR
   ========================================================= */

export function detectDuplicatePendingOrders(
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[],
  filterTokens?: string[]
): DuplicatePendingGroup[] {
  const planned = buildPlannedQtyMap(archive);
  const filterSet =
    filterTokens && filterTokens.length > 0
      ? new Set(filterTokens.map((t) => t.trim().toUpperCase().replace(/[\s-]+/g, '')).filter(Boolean))
      : null;
  const filterDigits =
    filterTokens && filterTokens.length > 0
      ? new Set(filterTokens.map((t) => extractDigits(t)).filter(Boolean))
      : null;

  const groups = new Map<
    string,
    {
      drCode: string;
      partyName: string;
      materialCode: string;
      productDescription: string;
      qtyEach: number;
      salesOrders: Set<string>;
      rowIds: string[];
    }
  >();

  for (const row of cleanedData) {
    const rawOpen = Number(row.openQuantity) || 0;
    if (rawOpen <= 0) continue;

    const dr = (row.drCode || '').trim().toUpperCase();
    const ag = (row.agency || '').trim().toUpperCase();
    const pos = (row.posCode || '').trim().toUpperCase();
    const so = (row.salesOrder || '').trim().toUpperCase();
    const mat = (row.productCode || '').trim().toUpperCase();
    const desc = (row.productDescription || '').trim() || mat;

    if (filterSet && filterSet.size > 0) {
      const drClean = dr.replace(/[\s-]+/g, '');
      const agClean = ag.replace(/[\s-]+/g, '');
      const posClean = pos.replace(/[\s-]+/g, '');
      const soClean = so.replace(/[\s-]+/g, '');
      const dDigits = extractDigits(dr);
      const aDigits = extractDigits(ag);
      const hit =
        (drClean && filterSet.has(drClean)) ||
        (agClean && filterSet.has(agClean)) ||
        (posClean && filterSet.has(posClean)) ||
        (soClean && filterSet.has(soClean)) ||
        (dDigits && filterDigits?.has(dDigits)) ||
        (aDigits && filterDigits?.has(aDigits));
      if (!hit) continue;
    }

    const planKey = buildOrderPlanKey(dr, so, mat, ag, pos, row.partyName);
    const already = planKey ? planned.get(planKey) || 0 : 0;
    if (already >= rawOpen) {
      if (planKey) planned.set(planKey, already - rawOpen);
      continue;
    }
    const avail = rawOpen - already;
    if (planKey) planned.set(planKey, 0);
    if (avail <= 0) continue;

    const partyIdentity = dr || ag || pos || (row.partyName || '').trim().toUpperCase();
    const matIdentity = mat || desc.toUpperCase();
    if (!partyIdentity || !matIdentity || !so) continue;

    const gKey = `${partyIdentity}||${matIdentity}||${avail}`;
    const existing = groups.get(gKey);
    if (!existing) {
      groups.set(gKey, {
        drCode: dr || ag || pos || partyIdentity,
        partyName: row.partyName || dr || partyIdentity,
        materialCode: mat || '-',
        productDescription: desc,
        qtyEach: avail,
        salesOrders: new Set([so]),
        rowIds: [row.id],
      });
    } else {
      existing.salesOrders.add(so);
      existing.rowIds.push(row.id);
    }
  }

  return Array.from(groups.entries())
    .filter(([, g]) => g.salesOrders.size >= 2)
    .map(([key, g]) => ({
      key,
      drCode: g.drCode,
      partyName: g.partyName,
      materialCode: g.materialCode,
      productDescription: g.productDescription,
      qtyEach: g.qtyEach,
      salesOrders: Array.from(g.salesOrders),
      rowIds: g.rowIds,
    }))
    .sort((a, b) => b.qtyEach - a.qtyEach);
}

/* =========================================================
   E. MULTI-DEMAND ALAG-ALAG OBD BULK PASTE PARSER
   ========================================================= */

export function parseBulkObdPairLines(
  rawText: string,
  archive: ArchiveRecord[]
): BulkObdPairMatch[] {
  const summaries = getDistinctDemandSummaries(archive);
  const byDemandId = new Map<string, (typeof summaries)[number]>();
  const byVehNo = new Map<string, Array<(typeof summaries)[number]>>();
  const byColorCode = new Map<string, Array<(typeof summaries)[number]>>();

  for (const s of summaries) {
    byDemandId.set(s.demandId.trim().toUpperCase(), s);
    const vk = s.vehicleNo.trim().toUpperCase().replace(/\s+/g, '');
    if (vk) {
      const list = byVehNo.get(vk) || [];
      list.push(s);
      byVehNo.set(vk, list);
    }
    const ck = s.colorCode.trim().toUpperCase();
    if (ck) {
      const list = byColorCode.get(ck) || [];
      list.push(s);
      byColorCode.set(ck, list);
    }
  }

  const lines = rawText
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  return lines.map((rawLine, i) => {
    const cleaned = rawLine.replace(/[|,;:\t]+/g, ' ').replace(/\s+/g, ' ').trim();
    const parts = cleaned.split(' ').filter(Boolean);
    if (parts.length < 2) {
      return {
        lineNo: i + 1,
        rawLine,
        targetKey: parts[0] || '',
        obdNo: '',
        status: 'MISSING_OBD' as const,
        note: 'Format: DemandID/GaadiNo  OBD_Number',
      };
    }

    const targetKey = parts[0].trim().toUpperCase();
    const obdNo = parts.slice(1).join(' ').trim();
    if (!obdNo) {
      return {
        lineNo: i + 1,
        rawLine,
        targetKey,
        obdNo: '',
        status: 'MISSING_OBD' as const,
        note: 'OBD Number missing',
      };
    }

    const directDemand = byDemandId.get(targetKey);
    if (directDemand) {
      return {
        lineNo: i + 1,
        rawLine,
        targetKey,
        obdNo,
        matchedDemandId: directDemand.demandId,
        matchedVehicleNo: directDemand.vehicleNo,
        matchedColorCode: directDemand.colorCode,
        status: 'MATCHED' as const,
      };
    }

    const vehKey = targetKey.replace(/\s+/g, '');
    const vehHits = byVehNo.get(vehKey) || [];
    if (vehHits.length === 1) {
      return {
        lineNo: i + 1,
        rawLine,
        targetKey,
        obdNo,
        matchedDemandId: vehHits[0].demandId,
        matchedVehicleNo: vehHits[0].vehicleNo,
        matchedColorCode: vehHits[0].colorCode,
        status: 'MATCHED' as const,
      };
    }
    if (vehHits.length > 1) {
      const unpunchedHits = vehHits.filter((h) => !h.sapObdNo?.trim());
      if (unpunchedHits.length === 1) {
        return {
          lineNo: i + 1,
          rawLine,
          targetKey,
          obdNo,
          matchedDemandId: unpunchedHits[0].demandId,
          matchedVehicleNo: unpunchedHits[0].vehicleNo,
          matchedColorCode: unpunchedHits[0].colorCode,
          status: 'MATCHED' as const,
          note: 'Matched latest unpunched demand for vehicle',
        };
      }
      return {
        lineNo: i + 1,
        rawLine,
        targetKey,
        obdNo,
        status: 'AMBIGUOUS' as const,
        note: `${vehHits.length} demands exist for ${vehKey} — use Demand ID`,
      };
    }

    const colorHits = byColorCode.get(targetKey) || [];
    if (colorHits.length === 1) {
      return {
        lineNo: i + 1,
        rawLine,
        targetKey,
        obdNo,
        matchedDemandId: colorHits[0].demandId,
        matchedVehicleNo: colorHits[0].vehicleNo,
        matchedColorCode: colorHits[0].colorCode,
        status: 'MATCHED' as const,
      };
    }

    return {
      lineNo: i + 1,
      rawLine,
      targetKey,
      obdNo,
      status: 'NOT_FOUND' as const,
      note: `No saved demand matches "${targetKey}"`,
    };
  });
}

/* =========================================================
   EASY 1 & 2: MULTI-TRUCK BATCH ENTRY + HOLD PLACEHOLDERS
   ========================================================= */

export function nextHoldPlaceholderVehicle(
  archive: ArchiveRecord[],
  extraUsed: string[] = []
): string {
  const existing = new Set<string>();
  for (const r of archive) {
    const v = (r.vehicleNo || '').trim().toUpperCase().replace(/\s+/g, '');
    if (v) existing.add(v);
  }
  for (const u of extraUsed) {
    const v = u.trim().toUpperCase().replace(/\s+/g, '');
    if (v) existing.add(v);
  }
  let seq = 1;
  while (existing.has(`PLAN-HOLD-${String(seq).padStart(2, '0')}`)) {
    seq += 1;
  }
  return `PLAN-HOLD-${String(seq).padStart(2, '0')}`;
}

export function isHoldPlaceholderVehicle(vehNo?: string): boolean {
  const clean = String(vehNo ?? '').trim().toUpperCase();
  return (
    clean.startsWith('PLAN-HOLD') ||
    clean.startsWith('HOLD-') ||
    clean === 'HOLD' ||
    clean === 'NO-TRUCK'
  );
}

function parseFreightSnippet(raw: string): {
  mode: '' | 'FIXED' | 'PER_MT' | 'PER_BAG';
  rate: number;
} {
  const txt = (raw || '').trim().toUpperCase();
  if (!txt) return { mode: '', rate: 0 };
  const numMatch = txt.match(/(\d+(?:\.\d+)?)/);
  if (!numMatch) return { mode: '', rate: 0 };
  const rate = Math.max(0, Number(numMatch[1]) || 0);
  if (!(rate > 0)) return { mode: '', rate: 0 };
  if (/(BAG|BORI|\/B\b|\bB\b)/.test(txt)) return { mode: 'PER_BAG', rate };
  if (/(MT|TON|TONNE|\/M\b|\bM\b)/.test(txt)) return { mode: 'PER_MT', rate };
  if (/(FIX|FIXED|LUMP|\/F\b|\bF\b)/.test(txt)) return { mode: 'FIXED', rate };
  return { mode: '', rate };
}

function splitRawBatchRows(rawText: string): string[] {
  if (!rawText) return [];
  const rows: string[] = [];
  let cur = '';
  let inQuotes = false;
  let atFieldStart = true;

  for (let i = 0; i < rawText.length; i += 1) {
    const ch = rawText[i];
    const next = rawText[i + 1];

    if (inQuotes) {
      if (ch === '"' && next === '"') {
        cur += '"';
        i += 1;
        continue;
      }
      if (ch === '"') {
        inQuotes = false;
        atFieldStart = false;
        continue;
      }
      if (ch === '\r') continue;
      if (ch === '\n' || ch === '\t') {
        cur += ' ';
        continue;
      }
      cur += ch;
      continue;
    }

    if (atFieldStart && ch === '"') {
      inQuotes = true;
      atFieldStart = false;
      continue;
    }
    if (ch === '\r') continue;
    if (ch === '\n') {
      if (cur.trim()) rows.push(cur.trim());
      cur = '';
      atFieldStart = true;
      continue;
    }
    if (ch === '\t') {
      cur += '\t';
      atFieldStart = true;
      continue;
    }
    cur += ch;
    atFieldStart = false;
  }

  if (cur.trim()) rows.push(cur.trim());
  return rows;
}

function isExcelHeaderRow(colA: string, colB: string): boolean {
  const c0 = colA.toUpperCase().replace(/[^A-Z0-9]/g, '');
  const c1 = colB.toUpperCase().replace(/[^A-Z0-9]/g, '');
  const vehHeader = /^(GAADI|GAADINO|TRUCK|TRUCKNO|VEHICLE|VEHICLENO|VEHNO|VEH)$/.test(c0);
  const partyHeader =
    /^(DR|DRCODE|DRCODES|PARTY|PARTIES|PARTYCODE|PARTYCODES|AG|AGNO|AGCODE|CODE|CODES|SO|TOKEN|TOKENS)$/.test(
      c1
    ) ||
    c1.includes('DRCODE') ||
    c1.includes('PARTY') ||
    c1.includes('PARTIES') ||
    c1.includes('AGENCY');
  return vehHeader && partyHeader;
}

function resolveBatchVehicleNumber(
  rawVeh: string,
  archive: ArchiveRecord[],
  vehicleDirectory: VehicleDirectoryEntry[]
): string {
  const cleaned = rawVeh.replace(/\s+/g, '').toUpperCase();
  if (!/^\d{4}$/.test(cleaned)) return cleaned;

  const dirHits = Array.from(
    new Set(
      vehicleDirectory
        .map((v) => String(v.vehicleNo || '').replace(/\s+/g, '').toUpperCase())
        .filter((v) => v.length > 4 && v.endsWith(cleaned))
    )
  );
  if (dirHits.length === 1) return dirHits[0];

  const archiveHits = Array.from(
    new Set(
      archive
        .map((a) => String(a.vehicleNo || '').replace(/\s+/g, '').toUpperCase())
        .filter((v) => v.length > 4 && !/^(HOLD|PLAN-HOLD)/.test(v) && v.endsWith(cleaned))
    )
  );
  if (dirHits.length === 0 && archiveHits.length === 1) return archiveHits[0];

  const allHits = Array.from(new Set([...dirHits, ...archiveHits]));
  if (allHits.length === 1) return allHits[0];
  return cleaned;
}

export function parseMultiTruckBatchText(
  rawText: string,
  archive: ArchiveRecord[],
  defaultFreightMode: '' | 'FIXED' | 'PER_MT' | 'PER_BAG' = '',
  vehicleDirectory: VehicleDirectoryEntry[] = []
): MultiTruckBatchLine[] {
  const rawLines = splitRawBatchRows(rawText);
  const usedPlaceholders: string[] = [];
  const results: MultiTruckBatchLine[] = [];

  for (const rawLine of rawLines) {
    let rawVeh = '';
    let rawParties = '';
    let freightPart = '';

    if (rawLine.includes('\t')) {
      const cells = rawLine
        .split('\t')
        .map((c) => c.replace(/\r?\n/g, ' ').trim())
        .filter((c, i) => i === 0 || Boolean(c));

      if (cells.length >= 2 && isExcelHeaderRow(cells[0], cells[1])) {
        continue;
      }

      if (cells.length >= 2) {
        const vehCell = cells[0];
        let tailFreight = '';
        let partyCells = cells.slice(1);
        const lastCell = cells[cells.length - 1];
        const maybeFreight = parseFreightSnippet(lastCell);
        if (cells.length >= 3 && maybeFreight.rate > 0 && maybeFreight.mode) {
          tailFreight = lastCell;
          partyCells = cells.slice(1, -1);
        }
        rawVeh = vehCell.toUpperCase();
        rawParties = partyCells.join(' ').trim();
        freightPart = tailFreight;
      } else if (cells.length === 1) {
        rawVeh = cells[0].toUpperCase();
      }
    } else {
      let mainPart = rawLine;
      const pipeIdx = rawLine.indexOf('|');
      const atIdx = rawLine.indexOf('@');
      const splitAt = pipeIdx >= 0 ? pipeIdx : atIdx;
      if (splitAt >= 0) {
        mainPart = rawLine.slice(0, splitAt).trim();
        freightPart = rawLine.slice(splitAt + 1).trim();
      }

      // Vehicle delimiter: ":" or "=" or "->" or "," or first whitespace block
      const colonMatch = mainPart.match(/^([^\s:=,]+)\s*(?::|=|->|,)\s*(.+)$/);
      if (colonMatch) {
        rawVeh = colonMatch[1].trim().toUpperCase();
        rawParties = colonMatch[2].trim();
      } else {
        const wsMatch = mainPart.match(/^(\S+)\s+(.+)$/);
        if (wsMatch) {
          rawVeh = wsMatch[1].trim().toUpperCase();
          rawParties = wsMatch[2].trim();
        } else {
          rawVeh = mainPart.trim().toUpperCase();
        }
      }

      if (rawVeh && rawParties && isExcelHeaderRow(rawVeh, rawParties)) {
        continue;
      }
    }

    let isHoldPlaceholder = false;
    let vehicleNo = rawVeh.replace(/\s+/g, '');
    if (
      vehicleNo === 'HOLD' ||
      vehicleNo === 'NO-TRUCK' ||
      vehicleNo === 'NOTRUCK' ||
      vehicleNo === 'PENDING'
    ) {
      vehicleNo = nextHoldPlaceholderVehicle(archive, usedPlaceholders);
      usedPlaceholders.push(vehicleNo);
      isHoldPlaceholder = true;
    } else if (/^(HOLD|PLAN-HOLD)-?\d*$/i.test(vehicleNo)) {
      isHoldPlaceholder = true;
      usedPlaceholders.push(vehicleNo);
    } else {
      vehicleNo = resolveBatchVehicleNumber(vehicleNo, archive, vehicleDirectory);
    }

    const parsedFreight = parseFreightSnippet(freightPart);
    const freightMode = parsedFreight.mode || (parsedFreight.rate > 0 ? defaultFreightMode : '');

    let error: string | undefined;
    if (!vehicleNo || vehicleNo.length < 4) {
      error = 'Valid Gaadi No ya HOLD likhein';
    } else if (!rawParties.trim()) {
      error = 'Kam se kam 1 DR / AG / SO code likhein';
    } else if (parsedFreight.rate > 0 && !freightMode) {
      error = `Rate ${parsedFreight.rate} ke sath Bag / MT / Fix likhein`;
    }

    results.push({
      lineNo: results.length + 1,
      rawLine,
      vehicleNo,
      isHoldPlaceholder,
      partiesText: rawParties,
      routeFilter: '',
      freightMode,
      freightRate: parsedFreight.rate,
      error,
    });
  }

  return results;
}

export interface MultiTruckBatchSimRow {
  lineNo: number;
  vehicleNo: string;
  valid: boolean;
  matchedParties: number;
  matchedSkus: number;
  bags: number;
  mt: number;
  route: string;
  skuSummary: string;
  unmatchedTokens: string[];
  errorReason?: string;
}

export interface MultiTruckBatchSimSummary {
  rows: MultiTruckBatchSimRow[];
  readyCount: number;
  totalBags: number;
  totalMt: number;
}

export function simulateMultiTruckBatch(params: {
  lines: MultiTruckBatchLine[];
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  shortNameAliases?: ShortNameAliases;
  routeFilter?: string;
  planMode?: QuickPlanMode;
  posCodeInput?: string;
  demandDateIso?: string;
  defaultBagWeightKg?: number;
}): MultiTruckBatchSimSummary {
  const bagKg = params.defaultBagWeightKg || 50;
  let runningArchive = [...params.archive];
  let runningColor = 0;
  const rows: MultiTruckBatchSimRow[] = [];
  let readyCount = 0;
  let totalBags = 0;
  let totalMt = 0;

  for (const ln of params.lines) {
    if (ln.error) {
      rows.push({
        lineNo: ln.lineNo,
        vehicleNo: ln.vehicleNo,
        valid: false,
        matchedParties: 0,
        matchedSkus: 0,
        bags: 0,
        mt: 0,
        route: '',
        skuSummary: '',
        unmatchedTokens: [],
        errorReason: ln.error,
      });
      continue;
    }

    const expandedParties = params.shortNameAliases
      ? expandAliasTokensInInput(ln.partiesText, params.shortNameAliases)
      : ln.partiesText;

    const sim = generateDemandInTypedSequence({
      vehicleNo: ln.vehicleNo,
      rawParties: expandedParties,
      routeFilter: ln.routeFilter || params.routeFilter || '',
      cleanedData: params.cleanedData,
      archive: runningArchive,
      colorCounter: runningColor,
      planMode: params.planMode || 'ALL',
      posCodeInput: params.posCodeInput || '',
      demandDateIso: params.demandDateIso || undefined,
      preDemandOverrides: ln.preDemandOverrides,
    });

    if (!sim || sim.archiveRecords.length === 0) {
      rows.push({
        lineNo: ln.lineNo,
        vehicleNo: ln.vehicleNo,
        valid: false,
        matchedParties: 0,
        matchedSkus: 0,
        bags: 0,
        mt: 0,
        route: '',
        skuSummary: '',
        unmatchedTokens: [],
        errorReason: 'Pending Order nahi mila ya qty already planned hai',
      });
      continue;
    }

    runningArchive = [...runningArchive, ...sim.archiveRecords];
    runningColor = sim.nextColorCounter;

    const bags = sim.archiveRecords.reduce((s, r) => s + (Number(r.qty) || 0), 0);
    const kg = sim.archiveRecords.reduce(
      (s, r) =>
        s + (Number(r.qty) || 0) * parseUnitWeightKg(r.productDescription, bagKg).kg,
      0
    );
    const mt = Math.round((kg / 1000) * 100) / 100;
    const skuSet = new Set(sim.archiveRecords.map((r) => r.materialCode).filter(Boolean));
    const skuTotals = new Map<string, number>();
    for (const r of sim.archiveRecords) {
      const shortLbl =
        getMaterialShortLabel(r.materialCode, params.shortNameAliases) ||
        (r.productDescription || r.materialCode || 'SKU')
          .replace(/\b\d+\s*KG\b/i, '')
          .trim()
          .slice(0, 12);
      skuTotals.set(shortLbl, (skuTotals.get(shortLbl) || 0) + (Number(r.qty) || 0));
    }
    const skuSummary = Array.from(skuTotals.entries())
      .slice(0, 5)
      .map(([lbl, q]) => `${lbl}:${q}`)
      .join(' · ');

    readyCount += 1;
    totalBags += bags;
    totalMt += mt;

    rows.push({
      lineNo: ln.lineNo,
      vehicleNo: sim.matrix.vehicleNo,
      valid: true,
      matchedParties: sim.matrix.rows.length,
      matchedSkus: skuSet.size,
      bags,
      mt,
      route: sim.matrix.route || '',
      skuSummary,
      unmatchedTokens: sim.unmatchedTokens,
    });
  }

  return {
    rows,
    readyCount,
    totalBags,
    totalMt: Math.round(totalMt * 100) / 100,
  };
}

export interface AutoPackCandidateParty {
  token: string;
  drCode: string;
  posCode?: string;
  partyName: string;
  route: string;
  availQty: number;
  availMt: number;
  isBlocked?: boolean;
}

export interface AutoPackedTruckRow {
  vehicleNo: string;
  isHoldPlaceholder: boolean;
  partiesText: string;
  route: string;
  bags: number;
  mt: number;
}

export function autoPackPendingIntoBatchRows(params: {
  candidates: AutoPackCandidateParty[];
  targetMt?: number;
  routeFilter?: string;
  archive?: ArchiveRecord[];
  partyRouteMaster?: PartyRouteMasterEntry[];
}): AutoPackedTruckRow[] {
  const cap = params.targetMt && params.targetMt > 0 ? params.targetMt : 16;
  const archive = params.archive || [];
  const master = params.partyRouteMaster || [];
  const routeFilter = (params.routeFilter || '').trim();

  const filtered = params.candidates.filter((c) => {
    if (c.isBlocked || !c.token.trim() || c.availQty <= 0) return false;
    if (routeFilter && !routeMatches(c.route, routeFilter)) return false;
    return true;
  });

  if (filtered.length === 0) return [];

  const routeOrder: string[] = [];
  const byRoute = new Map<string, AutoPackCandidateParty[]>();
  for (const c of filtered) {
    const rtKey = (c.route || 'GENERAL').trim().toUpperCase() || 'GENERAL';
    if (!byRoute.has(rtKey)) {
      byRoute.set(rtKey, []);
      routeOrder.push(rtKey);
    }
    byRoute.get(rtKey)!.push(c);
  }

  const usedHoldPlaceholders: string[] = [];
  const usedDefaultVehicles = new Set<string>(
    archive
      .map((a) => String(a.vehicleNo || '').replace(/\s+/g, '').toUpperCase())
      .filter((v) => v && !/^(HOLD|PLAN-HOLD)/.test(v))
  );

  const lookupDefaultVehicleForParties = (
    parties: AutoPackCandidateParty[],
    routeKey: string
  ): string => {
    for (const p of parties) {
      const drUp = (p.drCode || '').trim().toUpperCase();
      const posUp = (p.posCode || '').trim().toUpperCase();
      const tokUp = p.token.trim().toUpperCase();
      const m = master.find((entry) => {
        const veh = String(entry.defaultVehicleNo || '').replace(/\s+/g, '').toUpperCase();
        if (!veh || usedDefaultVehicles.has(veh)) return false;
        const eDr = (entry.drCode || '').trim().toUpperCase();
        const ePos = (entry.posCode || '').trim().toUpperCase();
        const eAg = (entry.agNo || '').trim().toUpperCase();
        return (
          (drUp && eDr === drUp) ||
          (posUp && ePos === posUp) ||
          (tokUp && (eDr === tokUp || ePos === tokUp || eAg === tokUp))
        );
      });
      if (m?.defaultVehicleNo) {
        const cleanVeh = m.defaultVehicleNo.replace(/\s+/g, '').toUpperCase();
        usedDefaultVehicles.add(cleanVeh);
        return cleanVeh;
      }
    }
    if (routeKey && routeKey !== 'GENERAL') {
      const rm = master.find((entry) => {
        const veh = String(entry.defaultVehicleNo || '').replace(/\s+/g, '').toUpperCase();
        return veh && !usedDefaultVehicles.has(veh) && routeMatches(entry.route, routeKey);
      });
      if (rm?.defaultVehicleNo) {
        const cleanVeh = rm.defaultVehicleNo.replace(/\s+/g, '').toUpperCase();
        usedDefaultVehicles.add(cleanVeh);
        return cleanVeh;
      }
    }
    return '';
  };

  const packedRows: AutoPackedTruckRow[] = [];

  for (const rtKey of routeOrder) {
    const remaining = [...(byRoute.get(rtKey) || [])];
    while (remaining.length > 0) {
      const bucket: AutoPackCandidateParty[] = [];
      let bucketMt = 0;
      let bucketBags = 0;

      // Always take the first remaining party, then bin-pack smaller compatible parties on same route
      const first = remaining.shift()!;
      bucket.push(first);
      bucketMt += Math.max(0, first.availMt);
      bucketBags += Math.max(0, first.availQty);

      for (let i = 0; i < remaining.length; ) {
        const cand = remaining[i];
        const candMt = Math.max(0, cand.availMt);
        if (bucketMt + candMt <= cap + 0.25) {
          bucket.push(cand);
          bucketMt += candMt;
          bucketBags += Math.max(0, cand.availQty);
          remaining.splice(i, 1);
          if (bucketMt >= cap - 0.15) break;
        } else {
          i += 1;
        }
      }

      const assignedVeh = lookupDefaultVehicleForParties(bucket, rtKey);
      let vehicleNo = assignedVeh;
      let isHoldPlaceholder = false;
      if (!vehicleNo) {
        vehicleNo = nextHoldPlaceholderVehicle(archive, usedHoldPlaceholders);
        usedHoldPlaceholders.push(vehicleNo);
        isHoldPlaceholder = true;
      }

      packedRows.push({
        vehicleNo,
        isHoldPlaceholder,
        partiesText: bucket.map((b) => b.token.trim()).join(' '),
        route: rtKey === 'GENERAL' ? '' : rtKey,
        bags: bucketBags,
        mt: Math.round(bucketMt * 100) / 100,
      });
    }
  }

  return packedRows;
}

