import {
  ArchiveRecord,
  CleanedOrderRow,
  MultiTruckBatchLine,
  PartyRouteMasterEntry,
  PreDemandLineOverride,
  ShortNameAliases,
  VehicleDirectoryEntry,
} from '../types/demand';
import {
  buildOrderPlanKey,
  buildPlannedQtyMap,
  extractAgency,
  matchesPartyTokenForPlanMode,
  normalizeSkuKey,
  parseUnitWeightKg,
  routeMatches,
} from './demandEngine';
import { expandAliasTokensInInput } from './dispatchExtras';

export interface ScannedSlipItem {
  partyToken: string;
  partyName: string;
  skuHint: string;
  qty: number;
  crossedOut: boolean;
  note: string;
}

export interface ScannedHardCopySlipResult {
  vehicleNo: string;
  route: string;
  slipDate: string;
  remarks: string;
  items: ScannedSlipItem[];
  warnings: string[];
}

export interface HardCopyMatchedLine {
  id: string;
  slipIndex: number;
  slipPartyToken: string;
  slipPartyName: string;
  slipSkuHint: string;
  slipQty: number;
  crossedOut: boolean;
  slipNote: string;
  matched: boolean;
  matchReason: string;
  cleanRowId?: string;
  partyTokenToType?: string;
  drCode?: string;
  agNo?: string;
  partyName?: string;
  salesOrder?: string;
  route?: string;
  materialCode?: string;
  productDescription?: string;
  sapOpenPendingQty: number;
  applyQty: number;
  included: boolean;
  unitWeightKg: number;
}

export interface HardCopySlipBuildDraftResult {
  resolvedVehicleNo: string;
  resolvedRouteFilter: string;
  tokensText: string;
  inlineBatchPartiesText: string;
  overridesByLineId: Record<string, PreDemandLineOverride>;
  matchedLines: HardCopyMatchedLine[];
  excludedUnlistedCount: number;
  totalActiveBags: number;
  totalActiveMt: number;
}

export interface MultiTruckScanDraftRow {
  truckIndex: number;
  scan: ScannedHardCopySlipResult;
  draft: HardCopySlipBuildDraftResult;
  isHoldPlaceholder: boolean;
  ready: boolean;
  unmatchedCount: number;
}

export interface MultiTruckScanMatchResult {
  rows: MultiTruckScanDraftRow[];
  readyCount: number;
  totalBags: number;
  totalMt: number;
  bulkPadText: string;
  batchLines: MultiTruckBatchLine[];
}

interface UnplannedCandidate {
  cleanRow: CleanedOrderRow;
  availQty: number;
  agNo: string;
  tokenToType: string;
  normSku: string;
  unitWeightKg: number;
  partyNorm: string;
  descTokens: string[];
}

function normAlphaNum(raw: string): string {
  return String(raw || '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '');
}

function tokenizeWords(raw: string): string[] {
  return String(raw || '')
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, ' ')
    .split(/\s+/)
    .filter((w) => w.length >= 2);
}

function extractDigitsOnly(raw: string): string {
  const m = String(raw || '').match(/\d+/g);
  return m ? m.join('') : '';
}

export function resolveVehicleFromSlip(
  rawVehicle: string,
  vehicleDirectory: VehicleDirectoryEntry[]
): string {
  const clean = normAlphaNum(rawVehicle);
  if (!clean) return '';

  const exact = vehicleDirectory.find((v) => normAlphaNum(v.vehicleNo) === clean);
  if (exact) return exact.vehicleNo.trim().toUpperCase();

  if (clean.length >= 4) {
    const suffix = clean.slice(-4);
    const matches = vehicleDirectory.filter((v) => normAlphaNum(v.vehicleNo).endsWith(suffix));
    if (matches.length === 1) {
      return matches[0].vehicleNo.trim().toUpperCase();
    }
  }
  return clean;
}

function buildUnplannedCandidates(
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[],
  defaultBagWeightKg: number,
  consumedQtyByRowId?: Map<string, number>
): UnplannedCandidate[] {
  const alreadyPlanned = buildPlannedQtyMap(archive);
  const out: UnplannedCandidate[] = [];

  for (const cleanRow of cleanedData) {
    const rawOpen = Number(cleanRow.openQuantity) || 0;
    if (rawOpen <= 0) continue;

    const drVal = (cleanRow.drCode || '').trim().toUpperCase();
    const agencyVal = (cleanRow.agency || '').trim().toUpperCase();
    const soVal = (cleanRow.salesOrder || '').trim().toUpperCase();
    const posVal = (cleanRow.posCode || '').trim().toUpperCase();
    const partyVal = (cleanRow.partyName || '').trim();
    const prodCodeVal = (cleanRow.productCode || '').trim();
    const prodDescVal = (cleanRow.productDescription || '').trim() || prodCodeVal;

    const planKey = buildOrderPlanKey(drVal, soVal, prodCodeVal, agencyVal, posVal, partyVal);
    const alreadyQty = planKey ? alreadyPlanned.get(planKey) || 0 : 0;
    let avail = 0;
    if (alreadyQty >= rawOpen) {
      if (planKey) alreadyPlanned.set(planKey, alreadyQty - rawOpen);
      avail = 0;
    } else {
      avail = rawOpen - alreadyQty;
      if (planKey) alreadyPlanned.set(planKey, 0);
    }

    if (consumedQtyByRowId) {
      const prevUsed = consumedQtyByRowId.get(cleanRow.id) || 0;
      if (prevUsed > 0) {
        avail = Math.max(0, avail - prevUsed);
      }
    }

    if (avail <= 0) continue;

    const agNo = extractAgency(agencyVal, partyVal);
    const tokenToType = posVal || drVal || agNo || soVal;
    const { kg } = parseUnitWeightKg(prodDescVal, defaultBagWeightKg || 50);

    out.push({
      cleanRow,
      availQty: avail,
      agNo,
      tokenToType,
      normSku: normalizeSkuKey(prodCodeVal),
      unitWeightKg: kg,
      partyNorm: normAlphaNum(partyVal),
      descTokens: tokenizeWords(`${prodCodeVal} ${prodDescVal}`),
    });
  }

  return out;
}

function scorePartyMatch(
  item: ScannedSlipItem,
  cand: UnplannedCandidate,
  routeFilter: string,
  shortNameAliases?: ShortNameAliases,
  partyRouteMaster?: PartyRouteMasterEntry[]
): number {
  if (routeFilter && !routeMatches(cand.cleanRow.route, routeFilter)) {
    return 0;
  }

  const expandedTok =
    item.partyToken && shortNameAliases
      ? expandAliasTokensInInput(item.partyToken, shortNameAliases).trim()
      : '';
  const tokRaw = (expandedTok || item.partyToken || '').trim().toUpperCase();
  const tokClean = tokRaw.replace(/[\s-]+/g, '');
  const tokDigits = extractDigitsOnly(tokRaw);

  let score = 0;

  if (tokRaw) {
    const drClean = (cand.cleanRow.drCode || '').trim().toUpperCase().replace(/[\s-]+/g, '');
    const altClean = (cand.cleanRow.altDrCode || '').trim().toUpperCase().replace(/[\s-]+/g, '');
    const posClean = (cand.cleanRow.posCode || '').trim().toUpperCase().replace(/[\s-]+/g, '');
    const soClean = (cand.cleanRow.salesOrder || '').trim().toUpperCase().replace(/[\s-]+/g, '');
    const agClean = cand.agNo.replace(/[\s-]+/g, '');

    if (soClean && tokClean === soClean) score = Math.max(score, 120);
    if (posClean && tokClean === posClean) score = Math.max(score, 115);
    if (drClean && (tokClean === drClean || (tokDigits && drClean === `DR${tokDigits}`))) {
      score = Math.max(score, 110);
    }
    if (altClean && tokClean === altClean) score = Math.max(score, 108);
    if (agClean && (tokClean === agClean || (tokDigits && extractDigitsOnly(agClean) === tokDigits))) {
      score = Math.max(score, 102);
    }
    if (
      score === 0 &&
      matchesPartyTokenForPlanMode(cand.cleanRow, tokRaw, tokClean, tokDigits, 'ALL')
    ) {
      score = 95;
    }
  }

  // Fallback party name overlap (or Party Route Master lookup)
  if (score === 0 && item.partyName) {
    const itemWords = tokenizeWords(item.partyName).filter(
      (w) => !['AGRO', 'FEEDS', 'FEED', 'TRADERS', 'ENTERPRISES', 'STORE', 'STORES', 'AND'].includes(w)
    );
    const candWords = new Set(tokenizeWords(cand.cleanRow.partyName));
    if (itemWords.length > 0 && candWords.size > 0) {
      const hits = itemWords.filter((w) => candWords.has(w)).length;
      if (hits >= 2 || (hits === 1 && itemWords[0].length >= 4 && candWords.has(itemWords[0]))) {
        score = 60 + Math.min(30, hits * 12);
      }
    }
    if (score === 0 && partyRouteMaster && partyRouteMaster.length > 0) {
      const itemNorm = normAlphaNum(item.partyName);
      const pmHit = partyRouteMaster.find((p) => {
        const pn = normAlphaNum(p.partyName);
        return pn && (pn === itemNorm || (itemNorm.length >= 5 && pn.includes(itemNorm)));
      });
      if (pmHit) {
        const pmDr = normAlphaNum(pmHit.drCode);
        if (pmDr && normAlphaNum(cand.cleanRow.drCode) === pmDr) {
          score = 80;
        }
      }
    }
  }

  return score;
}

function scoreSkuMatch(
  skuHint: string,
  cand: UnplannedCandidate,
  shortNameAliases?: ShortNameAliases
): number {
  const raw = (skuHint || '').trim().toUpperCase();
  if (!raw) return 50; // Neutral if no SKU hint on slip line

  const expanded = shortNameAliases
    ? expandAliasTokensInInput(raw, shortNameAliases).trim().toUpperCase()
    : '';
  const effectiveHint = expanded || raw;
  const hintClean = normAlphaNum(effectiveHint);
  const skuClean = cand.normSku;

  if (skuClean && (hintClean === skuClean || (hintClean.length >= 5 && skuClean.endsWith(hintClean)))) {
    return 120;
  }

  // Exact material code substring match (e.g. 500014 in FG500014)
  const hintCodeDigits = effectiveHint.match(/\d{5,}/)?.[0];
  if (hintCodeDigits && skuClean.includes(hintCodeDigits)) {
    return 110;
  }

  // Check material short-name aliases in both storage directions (matCode->nick and alias->matCode)
  if (shortNameAliases?.materials) {
    for (const [k, v] of Object.entries(shortNameAliases.materials)) {
      if (
        (normAlphaNum(v) === hintClean && normalizeSkuKey(k) === skuClean) ||
        (normAlphaNum(k) === hintClean && normalizeSkuKey(v) === skuClean)
      ) {
        return 115;
      }
    }
  }

  // Token overlap against product description (e.g. "DP 50", "BGF", "CALF", "MK 25")
  const hintWords = tokenizeWords(effectiveHint);
  if (hintWords.length > 0) {
    let matchedWords = 0;
    for (const hw of hintWords) {
      if (cand.descTokens.includes(hw)) {
        matchedWords += 2;
      } else if (
        hw.length >= 2 &&
        cand.descTokens.some((dt) => dt.startsWith(hw) || dt.includes(hw))
      ) {
        matchedWords += 1;
      }
    }
    // Check initials acronym (e.g. "DP" matching "DAIRY POWER", "BGF" -> "BUFFALO GOLD FEED")
    const alphaLetters = effectiveHint.replace(/[^A-Z]/g, '');
    const candInitials = tokenizeWords(cand.cleanRow.productDescription)
      .filter((w) => !/^\d+$/.test(w))
      .map((w) => w[0])
      .join('');
    if (alphaLetters.length >= 2 && candInitials.startsWith(alphaLetters)) {
      matchedWords += 3;
    }

    if (matchedWords > 0) {
      return 30 + matchedWords * 15;
    }
  }

  return 0;
}

export function matchScannedSlipAgainstPending(params: {
  scan: ScannedHardCopySlipResult;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  vehicleDirectory: VehicleDirectoryEntry[];
  shortNameAliases?: ShortNameAliases;
  partyRouteMaster?: PartyRouteMasterEntry[];
  defaultBagWeightKg?: number;
  excludeUnlistedSkusOfMatchedParties?: boolean;
  consumedQtyByRowId?: Map<string, number>;
}): HardCopySlipBuildDraftResult {
  const bagKg = params.defaultBagWeightKg || 50;
  const excludeUnlisted = params.excludeUnlistedSkusOfMatchedParties ?? true;
  const resolvedVehicleNo = resolveVehicleFromSlip(
    params.scan.vehicleNo,
    params.vehicleDirectory
  );
  const resolvedRouteFilter = (params.scan.route || '').trim().toUpperCase();

  const candidates = buildUnplannedCandidates(
    params.cleanedData,
    params.archive,
    bagKg,
    params.consumedQtyByRowId
  );
  const usedCandidateIds = new Set<string>();
  const matchedPartyCandidateIds = new Set<string>();
  const partiesWithSkuHints = new Set<string>();
  const orderedPartyTokens: string[] = [];
  const seenPartyTokenSet = new Set<string>();

  const matchedLines: HardCopyMatchedLine[] = [];

  params.scan.items.forEach((item, idx) => {
    const cleanQty = Math.max(0, Math.round(Number(item.qty) || 0));
    const hasSkuHint = Boolean(item.skuHint && item.skuHint.trim());
    const isCut = Boolean(item.crossedOut) || (hasSkuHint && cleanQty === 0);

    // 1. Gather all candidates matching this party
    let scoredByParty = candidates
      .map((c) => ({
        c,
        pScore: scorePartyMatch(
          item,
          c,
          resolvedRouteFilter,
          params.shortNameAliases,
          params.partyRouteMaster
        ),
      }))
      .filter((x) => x.pScore > 0);

    // Retry without routeFilter if route written on slip didn't exactly match SAP route text
    if (scoredByParty.length === 0 && resolvedRouteFilter) {
      scoredByParty = candidates
        .map((c) => ({
          c,
          pScore: scorePartyMatch(
            item,
            c,
            '',
            params.shortNameAliases,
            params.partyRouteMaster
          ),
        }))
        .filter((x) => x.pScore > 0);
    }

    if (scoredByParty.length === 0) {
      matchedLines.push({
        id: `slip_${idx}`,
        slipIndex: idx,
        slipPartyToken: item.partyToken,
        slipPartyName: item.partyName,
        slipSkuHint: item.skuHint,
        slipQty: cleanQty,
        crossedOut: isCut,
        slipNote: item.note,
        matched: false,
        matchReason: 'Pending Orders mein is Party/DR/AG ka unplanned order nahi mila',
        sapOpenPendingQty: 0,
        applyQty: cleanQty,
        included: false,
        unitWeightKg: bagKg,
      });
      return;
    }

    // Best party score group
    const bestPartyScore = Math.max(...scoredByParty.map((x) => x.pScore));
    const topPartyCandidates = scoredByParty
      .filter((x) => x.pScore >= bestPartyScore - 15)
      .map((x) => x.c);

    // 2. If slip item has no SKU hint and qty is 0 (party-level entry on register sheet), expand all unused pending SKUs
    const scoredSkus = topPartyCandidates
      .filter((c) => !usedCandidateIds.has(c.cleanRow.id))
      .map((c) => ({
        c,
        sScore: scoreSkuMatch(item.skuHint, c, params.shortNameAliases),
      }))
      .sort((a, b) => b.sScore - a.sScore);

    if (scoredSkus.length === 0 || (hasSkuHint && scoredSkus[0].sScore === 0)) {
      matchedLines.push({
        id: `slip_${idx}`,
        slipIndex: idx,
        slipPartyToken: item.partyToken,
        slipPartyName: item.partyName,
        slipSkuHint: item.skuHint,
        slipQty: cleanQty,
        crossedOut: isCut,
        slipNote: item.note,
        matched: false,
        matchReason: hasSkuHint
          ? `Party mili (${topPartyCandidates[0].cleanRow.partyName}), par SKU "${item.skuHint}" match nahi hua`
          : `Is party ki sabhi matching pending lines pehle hi assign ho chuki hain`,
        partyTokenToType: topPartyCandidates[0].tokenToType,
        drCode: topPartyCandidates[0].cleanRow.drCode,
        partyName: topPartyCandidates[0].cleanRow.partyName,
        sapOpenPendingQty: 0,
        applyQty: cleanQty,
        included: false,
        unitWeightKg: bagKg,
      });
      return;
    }

    const targetsToEmit =
      !hasSkuHint && cleanQty === 0 ? scoredSkus.map((x) => x.c) : [scoredSkus[0].c];

    targetsToEmit.forEach((chosen, subIdx) => {
      usedCandidateIds.add(chosen.cleanRow.id);

      const partyGroupKey =
        (chosen.cleanRow.drCode || '').trim().toUpperCase() ||
        chosen.agNo ||
        chosen.cleanRow.salesOrder;
      topPartyCandidates.forEach((c) => matchedPartyCandidateIds.add(c.cleanRow.id));
      if (hasSkuHint && partyGroupKey) {
        partiesWithSkuHints.add(partyGroupKey);
      }

      if (chosen.tokenToType && !seenPartyTokenSet.has(chosen.tokenToType)) {
        seenPartyTokenSet.add(chosen.tokenToType);
        orderedPartyTokens.push(chosen.tokenToType);
      }

      const effectiveApplyQty = isCut
        ? 0
        : cleanQty > 0
        ? cleanQty
        : chosen.availQty;

      matchedLines.push({
        id: subIdx === 0 ? `slip_${idx}` : `slip_${idx}_${subIdx}`,
        slipIndex: idx,
        slipPartyToken: item.partyToken,
        slipPartyName: item.partyName,
        slipSkuHint: item.skuHint,
        slipQty: cleanQty,
        crossedOut: isCut,
        slipNote: item.note,
        matched: true,
        matchReason: isCut
          ? 'Cut / Zero marked on slip (Unchecked)'
          : effectiveApplyQty !== chosen.availQty
          ? `Qty modified: SAP ${chosen.availQty} → Slip ${effectiveApplyQty}`
          : `Exact Pending Match (${chosen.availQty})`,
        cleanRowId: chosen.cleanRow.id,
        partyTokenToType: chosen.tokenToType,
        drCode: chosen.cleanRow.drCode,
        agNo: chosen.agNo,
        partyName: chosen.cleanRow.partyName,
        salesOrder: chosen.cleanRow.salesOrder,
        route: chosen.cleanRow.route,
        materialCode: chosen.cleanRow.productCode,
        productDescription: chosen.cleanRow.productDescription,
        sapOpenPendingQty: chosen.availQty,
        applyQty: effectiveApplyQty,
        included: !isCut && effectiveApplyQty > 0,
        unitWeightKg: chosen.unitWeightKg,
      });
    });
  });

  // Build exact PreDemandLineOverride map
  const overridesByLineId: Record<string, PreDemandLineOverride> = {};
  for (const ml of matchedLines) {
    if (!ml.matched || !ml.cleanRowId) continue;
    if (!ml.included || ml.applyQty <= 0) {
      overridesByLineId[ml.cleanRowId] = { included: false, qty: 0 };
    } else if (ml.applyQty !== ml.sapOpenPendingQty) {
      overridesByLineId[ml.cleanRowId] = { included: true, qty: ml.applyQty };
    }
  }

  // Exclude remaining unlisted SKUs for parties whose SKUs were explicitly broken down on the slip
  let excludedUnlistedCount = 0;
  if (excludeUnlisted && partiesWithSkuHints.size > 0) {
    for (const c of candidates) {
      if (!matchedPartyCandidateIds.has(c.cleanRow.id)) continue;
      if (usedCandidateIds.has(c.cleanRow.id)) continue;
      const pKey =
        (c.cleanRow.drCode || '').trim().toUpperCase() ||
        c.agNo ||
        c.cleanRow.salesOrder;
      if (pKey && partiesWithSkuHints.has(pKey)) {
        overridesByLineId[c.cleanRow.id] = { included: false, qty: 0 };
        excludedUnlistedCount += 1;
      }
    }
  }

  const totalActiveBags = matchedLines.reduce(
    (sum, ml) => sum + (ml.matched && ml.included ? ml.applyQty : 0),
    0
  );
  const totalActiveMt =
    matchedLines.reduce(
      (sum, ml) => sum + (ml.matched && ml.included ? ml.applyQty * ml.unitWeightKg : 0),
      0
    ) / 1000;

  // Use matched rows' route if slip route was empty or unmatched
  const firstMatchedRoute = matchedLines.find((m) => m.matched && m.route)?.route || '';
  const finalRouteFilter =
    resolvedRouteFilter &&
    candidates.some((c) => routeMatches(c.cleanRow.route, resolvedRouteFilter))
      ? resolvedRouteFilter
      : firstMatchedRoute &&
        matchedLines.filter((m) => m.matched).every((m) => m.route === firstMatchedRoute)
      ? firstMatchedRoute
      : '';

  // Build inline shorthand string per ordered party token (e.g. "DR105(FG500014=30,FG500025=20) DR108")
  const inlineParts: string[] = [];
  for (const pTok of orderedPartyTokens) {
    const pLines = matchedLines.filter(
      (ml) => ml.matched && ml.partyTokenToType === pTok && ml.included && ml.applyQty > 0
    );
    if (pLines.length === 0) continue;
    const allPendingForParty = candidates.filter((c) => c.tokenToType === pTok);
    const allExactFull =
      pLines.length === allPendingForParty.length &&
      pLines.every((ml) => ml.applyQty === ml.sapOpenPendingQty);
    if (allExactFull) {
      inlineParts.push(pTok);
    } else {
      const skuSpecs = pLines
        .map((ml) => {
          const mat = (ml.materialCode || '').trim().toUpperCase();
          if (!mat) return '';
          return ml.applyQty === ml.sapOpenPendingQty ? mat : `${mat}=${ml.applyQty}`;
        })
        .filter(Boolean);
      inlineParts.push(skuSpecs.length > 0 ? `${pTok}(${skuSpecs.join(',')})` : pTok);
    }
  }

  return {
    resolvedVehicleNo,
    resolvedRouteFilter: finalRouteFilter,
    tokensText: orderedPartyTokens.join(' '),
    inlineBatchPartiesText: inlineParts.join(' ') || orderedPartyTokens.join(' '),
    overridesByLineId,
    matchedLines,
    excludedUnlistedCount,
    totalActiveBags,
    totalActiveMt: Math.round(totalActiveMt * 100) / 100,
  };
}

export function matchMultiTruckScanAgainstPending(params: {
  scans: ScannedHardCopySlipResult[];
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  vehicleDirectory: VehicleDirectoryEntry[];
  shortNameAliases?: ShortNameAliases;
  partyRouteMaster?: PartyRouteMasterEntry[];
  defaultBagWeightKg?: number;
  excludeUnlistedSkusOfMatchedParties?: boolean;
}): MultiTruckScanMatchResult {
  const consumedQtyByRowId = new Map<string, number>();
  const rows: MultiTruckScanDraftRow[] = [];
  const bulkTextLines: string[] = [];
  const batchLines: MultiTruckBatchLine[] = [];

  params.scans.forEach((scan, idx) => {
    const draft = matchScannedSlipAgainstPending({
      scan,
      cleanedData: params.cleanedData,
      archive: params.archive,
      vehicleDirectory: params.vehicleDirectory,
      shortNameAliases: params.shortNameAliases,
      partyRouteMaster: params.partyRouteMaster,
      defaultBagWeightKg: params.defaultBagWeightKg,
      excludeUnlistedSkusOfMatchedParties: params.excludeUnlistedSkusOfMatchedParties,
      consumedQtyByRowId,
    });

    for (const ml of draft.matchedLines) {
      if (ml.matched && ml.included && ml.cleanRowId && ml.applyQty > 0) {
        consumedQtyByRowId.set(
          ml.cleanRowId,
          (consumedQtyByRowId.get(ml.cleanRowId) || 0) + ml.applyQty
        );
      }
    }

    const rawVeh = (draft.resolvedVehicleNo || scan.vehicleNo || '').trim().toUpperCase();
    const isHoldPlaceholder = !rawVeh || rawVeh === 'HOLD' || rawVeh.startsWith('HOLD');
    const displayVeh = isHoldPlaceholder ? 'HOLD' : rawVeh;
    const unmatchedCount = draft.matchedLines.filter((ml) => !ml.matched).length;
    const ready = Boolean(draft.tokensText && draft.totalActiveBags > 0);

    rows.push({
      truckIndex: idx,
      scan,
      draft,
      isHoldPlaceholder,
      ready,
      unmatchedCount,
    });

    if (ready) {
      const partiesStr = draft.inlineBatchPartiesText || draft.tokensText;
      const routeSuffix = draft.resolvedRouteFilter ? ` | ${draft.resolvedRouteFilter}` : '';
      bulkTextLines.push(`${displayVeh} : ${partiesStr}${routeSuffix}`);
      batchLines.push({
        lineNo: idx + 1,
        rawLine: `${displayVeh} : ${partiesStr}`,
        vehicleNo: displayVeh,
        isHoldPlaceholder,
        partiesText: draft.tokensText,
        routeFilter: draft.resolvedRouteFilter || '',
        freightMode: '',
        freightRate: 0,
        preDemandOverrides: draft.overridesByLineId,
      });
    }
  });

  const readyRows = rows.filter((r) => r.ready);
  const totalBags = readyRows.reduce((s, r) => s + r.draft.totalActiveBags, 0);
  const totalMt = Math.round(readyRows.reduce((s, r) => s + r.draft.totalActiveMt, 0) * 100) / 100;

  return {
    rows,
    readyCount: readyRows.length,
    totalBags,
    totalMt,
    bulkPadText: bulkTextLines.join('\n'),
    batchLines,
  };
}
