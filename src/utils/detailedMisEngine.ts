import {
  ArchiveRecord,
  CleanedOrderRow,
  DateWiseMisRow,
  DemandLogisticsMeta,
  DetailedMisBundle,
  DetailedMisFilter,
  DispatchChannel,
  DistChannelPlantMisRow,
  Full360RecoCategory,
  Full360RecoLineItem,
  Full360RecoSummary,
  PartyDateMisRow,
  PartyRouteMasterEntry,
  PersistedSapBillingRecoSnapshot,
  ProductMisRow,
  SalesManagerMisRow,
  SalesmanMisRow,
  VehicleDirectoryEntry,
} from '../types/demand';
import {
  buildOrderPlanKey,
  buildPlannedQtyMap,
  extractAgency,
  getDemandMetaEntry,
  isArchiveDeducted,
  localDateIso,
  normalizeDateIso,
  normalizePlantCode,
  normalizeSkuKey,
  parseUnitWeightKg,
} from './demandEngine';
import { isHoldPlaceholderVehicle } from './dispatchExtras';

export function formatDistChannelMeta(
  rawDist?: string,
  channel?: DispatchChannel,
  posCode?: string
): { code: string; label: string } {
  const raw = String(rawDist ?? '').trim();
  const up = raw.toUpperCase();
  const digitsOnly = up.replace(/\D/g, '').replace(/^0+/, '');

  if (digitsOnly === '3' || up === '03' || up === '3' || up === 'OPEN MARKET' || up === 'OPEN_MARKET' || up === 'OPENMARKET') {
    return { code: '03', label: '03 · Trade / Open Market' };
  }
  if (digitsOnly === '10' || up === '10') {
    return { code: '10', label: '10 · Depot / POS' };
  }
  if (digitsOnly === '16' || up === '16') {
    return { code: '16', label: '16 · Self / Institutional' };
  }
  if (up.includes('POS')) {
    return { code: 'POS', label: posCode ? `POS (${posCode})` : 'POS Counter' };
  }
  if (up.includes('SELF')) {
    return { code: '16', label: '16 · Self Pickup' };
  }
  if (raw) {
    return { code: up, label: raw };
  }
  if (channel === 'POS') {
    return { code: 'POS', label: posCode ? `POS (${posCode})` : 'POS Counter' };
  }
  if (channel === 'OPEN_MARKET') {
    return { code: '03', label: '03 · Trade / Open Market' };
  }
  if (channel === 'SELF_PICKUP') {
    return { code: '16', label: '16 · Self Pickup' };
  }
  if (channel === 'STANDARD') {
    return { code: 'STD', label: 'Dealer / Standard' };
  }
  return { code: 'UNSPECIFIED', label: 'Unspecified' };
}

function normalizePartyNameLookup(raw?: string): string {
  return String(raw ?? '')
    .trim()
    .toUpperCase()
    .replace(/\s+/g, ' ');
}

function computeLineEstimatedValue(
  qty: number,
  unitWeightKg: number,
  unitRate?: number,
  rateUnit?: 'BAG' | 'MT'
): number {
  const rate = Number(unitRate) || 0;
  if (qty <= 0 || rate <= 0) return 0;
  if (rateUnit === 'MT') {
    const mt = (qty * unitWeightKg) / 1000;
    return Math.round(mt * rate);
  }
  return Math.round(qty * rate);
}

interface PartyContactEnrichment {
  salesman: string;
  salesManager: string;
  route: string;
  plantCode: string;
  distCode: string;
  distLabel: string;
}

export interface BuildDetailedMisParams {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  partyRouteMaster: PartyRouteMasterEntry[];
  sapRecoSnapshot: PersistedSapBillingRecoSnapshot | null;
  sapKeepDemandKeys?: string[];
  vehicleDirectory?: VehicleDirectoryEntry[];
  filters: DetailedMisFilter;
  defaultBagWeightKg?: number;
}

export function buildDefaultDetailedMisFilter(): DetailedMisFilter {
  return {
    dateMode: 'ALL',
    singleDateIso: localDateIso(),
    fromDateIso: '',
    toDateIso: '',
    monthKey: localDateIso().slice(0, 7),
    plantFilter: 'ALL',
    distChannelFilter: 'ALL',
    routeFilter: 'ALL',
    salesManagerFilter: 'ALL',
    salesmanFilter: 'ALL',
    searchQuery: '',
  };
}

export function buildDetailedMisAndFullReco(params: BuildDetailedMisParams): DetailedMisBundle {
  const {
    cleanedData,
    archive,
    demandMeta,
    partyRouteMaster,
    sapRecoSnapshot,
    sapKeepDemandKeys = [],
    filters,
    defaultBagWeightKg = 50,
  } = params;

  const keepDemandSet = new Set(sapKeepDemandKeys.map((k) => k.trim().toUpperCase()));

  // 1. Build multi-source lookup indexes for Salesman, Sales Manager, Plant, Dist Channel, Route
  const masterByDr = new Map<string, PartyRouteMasterEntry>();
  const masterByPos = new Map<string, PartyRouteMasterEntry>();
  const masterByAg = new Map<string, PartyRouteMasterEntry>();
  const masterByName = new Map<string, PartyRouteMasterEntry>();

  for (const m of partyRouteMaster) {
    const dr = (m.drCode || '').trim().toUpperCase();
    const pos = (m.posCode || '').trim().toUpperCase();
    const ag = (m.agNo || '').replace(/\D/g, '').replace(/^0+/, '');
    const pn = normalizePartyNameLookup(m.partyName);
    if (dr && !masterByDr.has(dr)) masterByDr.set(dr, m);
    if (pos && !masterByPos.has(pos)) masterByPos.set(pos, m);
    if (ag && !masterByAg.has(ag)) masterByAg.set(ag, m);
    if (pn && !masterByName.has(pn)) masterByName.set(pn, m);
  }

  const cleanBySo = new Map<string, CleanedOrderRow>();
  const cleanByDr = new Map<string, CleanedOrderRow>();
  const cleanByPlanKey = new Map<string, CleanedOrderRow>();
  const cleanRateBySku = new Map<string, { rate: number; unit: 'BAG' | 'MT' }>();

  for (const row of cleanedData) {
    const so = (row.salesOrder || '').trim().toUpperCase();
    const dr = (row.drCode || '').trim().toUpperCase();
    const sku = normalizeSkuKey(row.productCode || '');
    const k = buildOrderPlanKey(
      row.drCode,
      row.salesOrder,
      row.productCode,
      row.agency,
      row.posCode || '',
      row.partyName
    );
    if (k && !cleanByPlanKey.has(k)) cleanByPlanKey.set(k, row);
    if (so && !cleanBySo.has(so)) cleanBySo.set(so, row);
    if (dr && !cleanByDr.has(dr)) cleanByDr.set(dr, row);
    if (sku && (Number(row.unitRate) || 0) > 0 && !cleanRateBySku.has(sku)) {
      cleanRateBySku.set(sku, {
        rate: Number(row.unitRate),
        unit: row.rateUnit || 'BAG',
      });
    }
  }

  const archBySo = new Map<string, ArchiveRecord>();
  const archByDr = new Map<string, ArchiveRecord>();
  const archByDemandId = new Map<string, ArchiveRecord[]>();
  for (const rec of archive) {
    const so = (rec.salesOrder || '').trim().toUpperCase();
    const dr = (rec.drCode || '').trim().toUpperCase();
    const did = (rec.demandId || '').trim().toUpperCase();
    if (so && !archBySo.has(so)) archBySo.set(so, rec);
    if (dr && !archByDr.has(dr)) archByDr.set(dr, rec);
    if (did) {
      const list = archByDemandId.get(did) || [];
      list.push(rec);
      archByDemandId.set(did, list);
    }
  }

  const findMasterEntry = (dr?: string, ag?: string, pos?: string, party?: string) => {
    const drU = (dr || '').trim().toUpperCase();
    const posU = (pos || '').trim().toUpperCase();
    const agDigits = (ag || '').replace(/\D/g, '').replace(/^0+/, '');
    const pn = normalizePartyNameLookup(party);
    return (
      (drU ? masterByDr.get(drU) : undefined) ||
      (posU ? masterByPos.get(posU) : undefined) ||
      (agDigits ? masterByAg.get(agDigits) : undefined) ||
      (pn ? masterByName.get(pn) : undefined)
    );
  };

  const resolveEnrichment = (src: {
    drCode?: string;
    agNo?: string;
    posCode?: string;
    partyName?: string;
    salesOrder?: string;
    route?: string;
    plantCode?: string;
    distributionChannel?: string;
    channel?: DispatchChannel;
    salesman?: string;
    salesManager?: string;
    planKey?: string;
  }): PartyContactEnrichment => {
    const drU = (src.drCode || '').trim().toUpperCase();
    const soU = (src.salesOrder || '').trim().toUpperCase();
    const cExact = src.planKey ? cleanByPlanKey.get(src.planKey) : undefined;
    const cSo = soU ? cleanBySo.get(soU) : undefined;
    const cDr = drU ? cleanByDr.get(drU) : undefined;
    const aSo = soU ? archBySo.get(soU) : undefined;
    const aDr = drU ? archByDr.get(drU) : undefined;
    const mEntry = findMasterEntry(src.drCode, src.agNo, src.posCode, src.partyName);

    const salesman =
      (src.salesman || '').trim() ||
      (cExact?.salesman || '').trim() ||
      (cSo?.salesman || '').trim() ||
      (cDr?.salesman || '').trim() ||
      (mEntry?.salesman || '').trim() ||
      (aSo?.salesman || '').trim() ||
      (aDr?.salesman || '').trim() ||
      'Unassigned';

    const salesManager =
      (src.salesManager || '').trim() ||
      (cExact?.salesManager || '').trim() ||
      (cSo?.salesManager || '').trim() ||
      (cDr?.salesManager || '').trim() ||
      (mEntry?.salesManager || '').trim() ||
      (aSo?.salesManager || '').trim() ||
      (aDr?.salesManager || '').trim() ||
      'Unassigned';

    const route =
      (src.route || '').trim().toUpperCase() ||
      (cExact?.route || '').trim().toUpperCase() ||
      (cSo?.route || '').trim().toUpperCase() ||
      (mEntry?.route || '').trim().toUpperCase() ||
      (cDr?.route || '').trim().toUpperCase() ||
      'UNASSIGNED';

    const plantCode =
      normalizePlantCode(src.plantCode) ||
      normalizePlantCode(cExact?.plantCode) ||
      normalizePlantCode(cSo?.plantCode) ||
      normalizePlantCode(cDr?.plantCode) ||
      normalizePlantCode(aSo?.plantCode) ||
      'UNSPECIFIED';

    const distRaw =
      (src.distributionChannel || '').trim() ||
      (cExact?.distributionChannel || '').trim() ||
      (cSo?.distributionChannel || '').trim() ||
      (cDr?.distributionChannel || '').trim() ||
      (aSo?.distributionChannel || '').trim();

    const distMeta = formatDistChannelMeta(
      distRaw,
      src.channel || mEntry?.defaultChannel,
      src.posCode || mEntry?.posCode
    );

    return {
      salesman,
      salesManager,
      route,
      plantCode,
      distCode: distMeta.code,
      distLabel: distMeta.label,
    };
  };

  // 2. Build VL06O Audit allocation & authoritative Plant lookup per line/order
  const vl06oAuditByCompositeKey = new Map<
    string,
    {
      plannedTotalInAudit: number;
      sapBilledTotal: number;
      obdNo: string;
      obdDateIso: string;
      sapVehicleNo: string;
      vehicleMismatch: boolean;
      plannedPlantCode: string;
      sapPlantCode: string;
      plantMismatch: boolean;
      auditStatus: string;
      diagnosis: string;
      matchedRowDetails: string;
    }
  >();
  const demandIdsInVl06oSnapshot = new Set<string>();
  const sapMatchedSos = new Set<string>();
  const sapMatchedDemandIds = new Set<string>();
  const sapPlantByCompositeKey = new Map<string, string>();
  const sapPlantBySoSku = new Map<string, string>();
  const sapPlantBySo = new Map<string, string>();
  const sapPlantByDrSku = new Map<string, string>();

  const sapPlantOverride = normalizePlantCode(
    sapRecoSnapshot?.vl06oPlantOverride || sapRecoSnapshot?.result?.vl06oPlantOverride
  );
  const auditRows = sapRecoSnapshot?.result.lineAuditRows || [];

  const registerSapPlantHit = (
    did: string,
    so: string,
    dr: string,
    sku: string,
    rawPlant: string | undefined,
    hasSapHit: boolean
  ) => {
    const cleanPlant = normalizePlantCode(rawPlant);
    if (hasSapHit) {
      if (so) sapMatchedSos.add(so);
      if (did) sapMatchedDemandIds.add(did);
    }
    if (!cleanPlant) return;
    const compKey = `${did}||${so}||${dr}||${sku}`;
    if (!sapPlantByCompositeKey.has(compKey)) sapPlantByCompositeKey.set(compKey, cleanPlant);
    if (so && sku && !sapPlantBySoSku.has(`${so}||${sku}`)) {
      sapPlantBySoSku.set(`${so}||${sku}`, cleanPlant);
    }
    if (so && !sapPlantBySo.has(so)) {
      sapPlantBySo.set(so, cleanPlant);
    }
    if (dr && sku && !sapPlantByDrSku.has(`${dr}||${sku}`)) {
      sapPlantByDrSku.set(`${dr}||${sku}`, cleanPlant);
    }
  };

  for (const ar of auditRows) {
    const did = (ar.demandId || '').trim().toUpperCase();
    const so = (ar.salesOrder || '').trim().toUpperCase();
    const dr = (ar.drCode || '').trim().toUpperCase();
    const sku = normalizeSkuKey(ar.materialCode || ar.sapMaterialCode || '');
    const hasSapHit =
      ar.source === 'UNPLANNED_SAP' ||
      (ar.auditStatus !== 'NO_SAP_MATCH' &&
        (Number(ar.sapBilledQty) > 0 || Boolean(ar.sapPlantCode) || Boolean(ar.obdNo)));

    registerSapPlantHit(did, so, dr, sku, ar.sapPlantCode || (hasSapHit ? ar.plantCode : ''), hasSapHit);

    if (ar.source !== 'DEMAND_LINE') continue;
    if (did) demandIdsInVl06oSnapshot.add(did);
    const key = `${did}||${so}||${dr}||${sku}`;
    const prev = vl06oAuditByCompositeKey.get(key);
    if (!prev) {
      vl06oAuditByCompositeKey.set(key, {
        plannedTotalInAudit: Number(ar.plannedQty) || 0,
        sapBilledTotal: Number(ar.sapBilledQty) || 0,
        obdNo: ar.obdNo || '',
        obdDateIso: ar.obdDateIso || '',
        sapVehicleNo: ar.sapVehicleNo || '',
        vehicleMismatch: Boolean(ar.vehicleMismatch),
        plannedPlantCode: normalizePlantCode(ar.plannedPlantCode),
        sapPlantCode: normalizePlantCode(ar.sapPlantCode),
        plantMismatch: Boolean(ar.plantMismatch),
        auditStatus: ar.auditStatus,
        diagnosis: ar.diagnosisReason || '',
        matchedRowDetails: ar.matchedRowDetails || '',
      });
    } else {
      prev.plannedTotalInAudit += Number(ar.plannedQty) || 0;
      prev.sapBilledTotal += Number(ar.sapBilledQty) || 0;
      if (!prev.sapPlantCode && ar.sapPlantCode) {
        prev.sapPlantCode = normalizePlantCode(ar.sapPlantCode);
      }
      if (!prev.plannedPlantCode && ar.plannedPlantCode) {
        prev.plannedPlantCode = normalizePlantCode(ar.plannedPlantCode);
      }
      prev.plantMismatch = prev.plantMismatch || Boolean(ar.plantMismatch);
    }
  }

  for (const dm of sapRecoSnapshot?.result.demandMatches || []) {
    const did = (dm.demandId || '').trim().toUpperCase();
    if (did && (dm.matchedLineObds?.length ?? 0) > 0) sapMatchedDemandIds.add(did);
    for (const ml of dm.matchedLineObds || []) {
      const so = (ml.salesOrder || '').trim().toUpperCase();
      const dr = (ml.drCode || '').trim().toUpperCase();
      const sku = normalizeSkuKey(ml.materialCode || '');
      registerSapPlantHit(did, so, dr, sku, ml.plantCode || sapPlantOverride, true);
    }
  }

  for (const u of sapRecoSnapshot?.result.unmatchedSapRows || []) {
    const so = (u.salesOrder || '').trim().toUpperCase();
    const dr = (u.drCode || '').trim().toUpperCase();
    const sku = normalizeSkuKey(u.materialCode || '');
    registerSapPlantHit('', so, dr, sku, u.plantCode || sapPlantOverride, true);
  }

  const resolveSapPlant = (did: string, so: string, dr: string, sku: string): string => {
    const compKey = `${did}||${so}||${dr}||${sku}`;
    const direct =
      sapPlantByCompositeKey.get(compKey) ||
      (so && sku ? sapPlantBySoSku.get(`${so}||${sku}`) : '') ||
      (so ? sapPlantBySo.get(so) : '') ||
      (dr && sku ? sapPlantByDrSku.get(`${dr}||${sku}`) : '') ||
      '';
    if (direct) return direct;
    if (sapPlantOverride && ((so && sapMatchedSos.has(so)) || (did && sapMatchedDemandIds.has(did)))) {
      return sapPlantOverride;
    }
    return '';
  };

  // Track cumulative archive qty per composite key so proportional VL06O billed attribution sums strictly once
  const archivePlannedSumByAuditKey = new Map<string, number>();
  for (const rec of archive) {
    const qty = Math.max(0, Number(rec.qty) || 0);
    if (qty <= 0) continue;
    const did = (rec.demandId || '').trim().toUpperCase();
    const so = (rec.salesOrder || '').trim().toUpperCase();
    const dr = (rec.drCode || '').trim().toUpperCase();
    const sku = normalizeSkuKey(rec.materialCode || '');
    const key = `${did}||${so}||${dr}||${sku}`;
    archivePlannedSumByAuditKey.set(key, (archivePlannedSumByAuditKey.get(key) || 0) + qty);
  }

  // 3. Collect all available filter options before applying filters
  const dateSet = new Set<string>();
  const monthSet = new Set<string>();
  const plantSet = new Set<string>();
  const distMap = new Map<string, string>();
  const routeSet = new Set<string>();
  const managerSet = new Set<string>();
  const salesmanSet = new Set<string>();

  const registerOption = (dateIso: string, enr: PartyContactEnrichment) => {
    if (dateIso) {
      dateSet.add(dateIso);
      monthSet.add(dateIso.slice(0, 7));
    }
    if (enr.plantCode) plantSet.add(enr.plantCode);
    if (enr.distCode && !distMap.has(enr.distCode)) distMap.set(enr.distCode, enr.distLabel);
    if (enr.route) routeSet.add(enr.route);
    if (enr.salesManager) managerSet.add(enr.salesManager);
    if (enr.salesman) salesmanSet.add(enr.salesman);
  };

  // Enrich all archive records once
  interface EnrichedArchiveRec {
    rec: ArchiveRecord;
    dateIso: string;
    agNo: string;
    meta: PartyContactEnrichment;
    plannedPlantCode: string;
    sapPlantCode: string;
    unitWeightKg: number;
    plannedBags: number;
    plannedMt: number;
    billedBags: number;
    billedMt: number;
    isPunched: boolean;
    isHold: boolean;
    estValueInr: number;
    obdNoDisplay: string;
    vl06oAudit?: {
      auditStatus: string;
      sapVehicleNo: string;
      vehicleMismatch: boolean;
      diagnosis: string;
      matchedRowDetails: string;
    };
  }

  const enrichedArchive: EnrichedArchiveRec[] = [];
  for (const rec of archive) {
    const qty = Math.max(0, Number(rec.qty) || 0);
    if (qty <= 0) continue;

    const dateIso = normalizeDateIso(rec.dateTime) || localDateIso();
    const agNo = extractAgency(rec.agNo, rec.partyName);
    const did = (rec.demandId || '').trim().toUpperCase();
    const so = (rec.salesOrder || '').trim().toUpperCase();
    const dr = (rec.drCode || '').trim().toUpperCase();
    const sku = normalizeSkuKey(rec.materialCode || '');
    const auditKey = `${did}||${so}||${dr}||${sku}`;
    const auditInfo = vl06oAuditByCompositeKey.get(auditKey);
    const sapPlantCode = normalizePlantCode(auditInfo?.sapPlantCode) || resolveSapPlant(did, so, dr, sku);

    const planKey = buildOrderPlanKey(
      rec.drCode,
      rec.salesOrder,
      rec.materialCode,
      agNo,
      rec.posCode || '',
      rec.partyName
    );
    const rawMeta = resolveEnrichment({
      drCode: rec.drCode,
      agNo,
      posCode: rec.posCode,
      partyName: rec.partyName,
      salesOrder: rec.salesOrder,
      route: rec.route,
      plantCode: rec.plantCode,
      distributionChannel: rec.distributionChannel,
      channel: rec.channel,
      salesman: rec.salesman,
      salesManager: rec.salesManager,
      planKey,
    });
    const plannedPlantCode = normalizePlantCode(rec.plantCode) || (rawMeta.plantCode !== 'UNSPECIFIED' ? rawMeta.plantCode : '');
    const meta =
      sapPlantCode && sapPlantCode !== rawMeta.plantCode
        ? { ...rawMeta, plantCode: sapPlantCode }
        : rawMeta;
    registerOption(dateIso, meta);

    const { kg } = parseUnitWeightKg(rec.productDescription || rec.materialCode, defaultBagWeightKg);
    const plannedMt = (qty * kg) / 1000;

    const dMeta = getDemandMetaEntry(demandMeta, rec.demandId);
    const isHold =
      isHoldPlaceholderVehicle(rec.vehicleNo) ||
      dMeta?.carryForwardStatus === 'POSTPONED_HOLD' ||
      dMeta?.carryForwardStatus === 'CARRY_FORWARD';

    const hasObdOrDeduct =
      Boolean((rec.sapObdNo || '').trim()) ||
      (rec.status || '').toUpperCase().includes('PUNCHED') ||
      isArchiveDeducted(rec);

    let billedBags = 0;
    if (auditInfo && demandIdsInVl06oSnapshot.has(did)) {
      if (auditInfo.auditStatus === 'NO_SAP_MATCH') {
        billedBags = hasObdOrDeduct ? qty : 0;
      } else {
        const denom = archivePlannedSumByAuditKey.get(auditKey) || qty;
        billedBags =
          denom > 0
            ? Math.round((auditInfo.sapBilledTotal * qty) / denom)
            : auditInfo.sapBilledTotal;
      }
    } else {
      billedBags = hasObdOrDeduct ? qty : 0;
    }

    const billedMt = (billedBags * kg) / 1000;
    const skuRateFallback = cleanRateBySku.get(sku);
    const rateVal = Number(rec.unitRate) || skuRateFallback?.rate || 0;
    const rateUnit = rec.rateUnit || skuRateFallback?.unit || 'BAG';
    const estValueInr = computeLineEstimatedValue(
      billedBags > 0 ? billedBags : qty,
      kg,
      rateVal,
      rateUnit
    );

    enrichedArchive.push({
      rec,
      dateIso,
      agNo,
      meta,
      plannedPlantCode,
      sapPlantCode,
      unitWeightKg: kg,
      plannedBags: qty,
      plannedMt,
      billedBags,
      billedMt,
      isPunched: hasObdOrDeduct || billedBags > 0,
      isHold,
      estValueInr,
      obdNoDisplay: (rec.sapObdNo || auditInfo?.obdNo || '').trim().toUpperCase(),
      vl06oAudit: auditInfo
        ? {
            auditStatus: auditInfo.auditStatus,
            sapVehicleNo: auditInfo.sapVehicleNo,
            vehicleMismatch: auditInfo.vehicleMismatch,
            diagnosis: auditInfo.diagnosis,
            matchedRowDetails: auditInfo.matchedRowDetails,
          }
        : undefined,
    });
  }

  // Enrich cleanedData rows
  interface EnrichedPendingRow {
    row: CleanedOrderRow;
    agNo: string;
    orderDateIso: string;
    meta: PartyContactEnrichment;
    plannedPlantCode: string;
    sapPlantCode: string;
    unitWeightKg: number;
    sapOpenQty: number;
    alreadyPlannedQty: number;
    remainingOpenQty: number;
    overPlannedQty: number;
    estOpenValueInr: number;
    hasCreditOrDelivBlock: boolean;
  }

  const plannedByKey = buildPlannedQtyMap(archive);
  const enrichedPending: EnrichedPendingRow[] = [];

  for (const row of cleanedData) {
    const sapOpenQty = Math.max(0, Number(row.openQuantity) || 0);
    const agNo = extractAgency(row.agency, row.partyName);
    const so = (row.salesOrder || '').trim().toUpperCase();
    const dr = (row.drCode || '').trim().toUpperCase();
    const sku = normalizeSkuKey(row.productCode || '');
    const sapPlantCode = resolveSapPlant('', so, dr, sku);

    const planKey = buildOrderPlanKey(
      row.drCode,
      row.salesOrder,
      row.productCode,
      agNo,
      row.posCode || '',
      row.partyName
    );
    const orderDateIso = normalizeDateIso(row.orderDate);
    const rawMeta = resolveEnrichment({
      drCode: row.drCode,
      agNo,
      posCode: row.posCode,
      partyName: row.partyName,
      salesOrder: row.salesOrder,
      route: row.route,
      plantCode: row.plantCode,
      distributionChannel: row.distributionChannel,
      channel: row.channel,
      salesman: row.salesman,
      salesManager: row.salesManager,
      planKey,
    });
    const plannedPlantCode = normalizePlantCode(row.plantCode) || (rawMeta.plantCode !== 'UNSPECIFIED' ? rawMeta.plantCode : '');
    const meta =
      sapPlantCode && sapPlantCode !== rawMeta.plantCode
        ? { ...rawMeta, plantCode: sapPlantCode }
        : rawMeta;
    registerOption('', meta);

    const plannedForKey = planKey ? plannedByKey.get(planKey) || 0 : 0;
    const remainingOpenQty = Math.max(0, sapOpenQty - plannedForKey);
    const overPlannedQty = Math.max(0, plannedForKey - sapOpenQty);
    const { kg } = parseUnitWeightKg(row.productDescription || row.productCode, defaultBagWeightKg);
    const estOpenValueInr = computeLineEstimatedValue(
      sapOpenQty,
      kg,
      row.unitRate,
      row.rateUnit
    );
    const hasCreditOrDelivBlock =
      Boolean((row.creditBlock || '').trim()) ||
      Boolean((row.deliveryBlock || '').trim()) ||
      (Number(row.overdueDays) || 0) > 0;

    enrichedPending.push({
      row,
      agNo,
      orderDateIso,
      meta,
      plannedPlantCode,
      sapPlantCode,
      unitWeightKg: kg,
      sapOpenQty,
      alreadyPlannedQty: plannedForKey,
      remainingOpenQty,
      overPlannedQty,
      estOpenValueInr,
      hasCreditOrDelivBlock,
    });
  }

  // Also register any extra VL06O unplanned lines in options
  for (const u of sapRecoSnapshot?.result.unmatchedSapRows || []) {
    const dt = normalizeDateIso(u.docDateIso);
    const meta = resolveEnrichment({
      drCode: u.drCode,
      agNo: u.agNo,
      posCode: u.posCode,
      partyName: u.partyName,
      salesOrder: u.salesOrder,
      route: u.route,
      plantCode: normalizePlantCode(u.plantCode) || sapPlantOverride || '',
      distributionChannel: u.distributionChannel,
      salesman: u.salesman,
      salesManager: u.salesManager,
    });
    registerOption(dt, meta);
  }

  // 4. Filter Helpers
  const matchesDateFilter = (dateIso: string): boolean => {
    if (!dateIso || filters.dateMode === 'ALL') return true;
    if (filters.dateMode === 'SINGLE') {
      return !filters.singleDateIso || dateIso === filters.singleDateIso;
    }
    if (filters.dateMode === 'MONTH') {
      return !filters.monthKey || dateIso.startsWith(filters.monthKey);
    }
    if (filters.dateMode === 'RANGE') {
      if (filters.fromDateIso && dateIso < filters.fromDateIso) return false;
      if (filters.toDateIso && dateIso > filters.toDateIso) return false;
      return true;
    }
    return true;
  };

  const searchLower = filters.searchQuery.trim().toLowerCase();
  const matchesDimensionFilter = (
    meta: PartyContactEnrichment,
    extraSearchFields: Array<string | undefined>
  ): boolean => {
    if (filters.plantFilter !== 'ALL' && meta.plantCode !== filters.plantFilter) return false;
    if (filters.distChannelFilter !== 'ALL' && meta.distCode !== filters.distChannelFilter) return false;
    if (filters.routeFilter !== 'ALL' && meta.route !== filters.routeFilter) return false;
    if (filters.salesManagerFilter !== 'ALL' && meta.salesManager !== filters.salesManagerFilter) return false;
    if (filters.salesmanFilter !== 'ALL' && meta.salesman !== filters.salesmanFilter) return false;
    if (!searchLower) return true;
    const hay = [
      meta.salesman,
      meta.salesManager,
      meta.route,
      meta.plantCode,
      meta.distLabel,
      ...extraSearchFields,
    ]
      .filter(Boolean)
      .join(' ')
      .toLowerCase();
    return hay.includes(searchLower);
  };

  const filteredArchive = enrichedArchive.filter(
    (e) =>
      matchesDateFilter(e.dateIso) &&
      matchesDimensionFilter(e.meta, [
        e.rec.demandId,
        e.rec.vehicleNo,
        e.rec.colorCode,
        e.rec.drCode,
        e.agNo,
        e.rec.partyName,
        e.rec.salesOrder,
        e.rec.materialCode,
        e.rec.productDescription,
        e.obdNoDisplay,
      ])
  );

  // Dimension-filtered Pending pool (for Open Pool / Remaining balance across salesmen, channels, plants, products)
  const filteredPendingDimOnly = enrichedPending.filter((p) =>
    matchesDimensionFilter(p.meta, [
      p.row.drCode,
      p.agNo,
      p.row.partyName,
      p.row.salesOrder,
      p.row.productCode,
      p.row.productDescription,
    ])
  );

  // 5. Compute Macro Totals
  const totalDemandSet = new Set<string>();
  const totalVehicleSet = new Set<string>();
  const totalPartySet = new Set<string>();
  let totalPlannedBags = 0;
  let totalPlannedMt = 0;
  let totalBilledBags = 0;
  let totalBilledMt = 0;
  let totalEstValueInr = 0;
  let unassignedSalesmanLines = 0;
  let unassignedManagerLines = 0;

  for (const e of filteredArchive) {
    if (e.rec.demandId) totalDemandSet.add(e.rec.demandId.trim().toUpperCase());
    if (e.rec.vehicleNo && !isHoldPlaceholderVehicle(e.rec.vehicleNo)) {
      totalVehicleSet.add(e.rec.vehicleNo.trim().toUpperCase());
    }
    const pKey = e.rec.drCode || e.agNo || e.rec.partyName;
    if (pKey) totalPartySet.add(pKey.trim().toUpperCase());
    totalPlannedBags += e.plannedBags;
    totalPlannedMt += e.plannedMt;
    totalBilledBags += e.billedBags;
    totalBilledMt += e.billedMt;
    totalEstValueInr += e.estValueInr;
    if (e.meta.salesman === 'Unassigned') unassignedSalesmanLines += 1;
    if (e.meta.salesManager === 'Unassigned') unassignedManagerLines += 1;
  }

  let openPendingPoolBags = 0;
  let remainingOpenBags = 0;
  for (const p of filteredPendingDimOnly) {
    openPendingPoolBags += p.sapOpenQty;
    remainingOpenBags += p.remainingOpenQty;
  }

  // 6. Build 6 MIS Report Views

  // A. Date-Wise MIS
  const dateBuckets = new Map<
    string,
    {
      demands: Set<string>;
      punchedDemands: Set<string>;
      pendingDemands: Set<string>;
      holdDemands: Set<string>;
      vehicles: Set<string>;
      parties: Set<string>;
      plannedBags: number;
      plannedMt: number;
      billedBags: number;
      billedMt: number;
      carryForwardBags: number;
      estValueInr: number;
    }
  >();
  for (const e of filteredArchive) {
    let b = dateBuckets.get(e.dateIso);
    if (!b) {
      b = {
        demands: new Set(),
        punchedDemands: new Set(),
        pendingDemands: new Set(),
        holdDemands: new Set(),
        vehicles: new Set(),
        parties: new Set(),
        plannedBags: 0,
        plannedMt: 0,
        billedBags: 0,
        billedMt: 0,
        carryForwardBags: 0,
        estValueInr: 0,
      };
      dateBuckets.set(e.dateIso, b);
    }
    const did = e.rec.demandId.trim().toUpperCase();
    b.demands.add(did);
    if (e.isHold) {
      b.holdDemands.add(did);
      b.carryForwardBags += e.plannedBags;
    } else if (e.isPunched) {
      b.punchedDemands.add(did);
    } else {
      b.pendingDemands.add(did);
    }
    if (e.rec.vehicleNo && !isHoldPlaceholderVehicle(e.rec.vehicleNo)) {
      b.vehicles.add(e.rec.vehicleNo.trim().toUpperCase());
    }
    const pKey = (e.rec.drCode || e.agNo || e.rec.partyName).trim().toUpperCase();
    if (pKey) b.parties.add(pKey);
    b.plannedBags += e.plannedBags;
    b.plannedMt += e.plannedMt;
    b.billedBags += e.billedBags;
    b.billedMt += e.billedMt;
    b.estValueInr += e.estValueInr;
  }

  const dateWise: DateWiseMisRow[] = Array.from(dateBuckets.entries())
    .sort(([dA], [dB]) => dB.localeCompare(dA))
    .map(([dateIso, b]) => {
      const cutOrGap = Math.max(0, b.plannedBags - b.billedBags);
      return {
        dateIso,
        demandsCount: b.demands.size,
        vehiclesCount: b.vehicles.size,
        partiesCount: b.parties.size,
        punchedDemandsCount: b.punchedDemands.size,
        pendingPunchDemandsCount: b.pendingDemands.size,
        holdDemandsCount: b.holdDemands.size,
        plannedBags: b.plannedBags,
        plannedMt: Math.round(b.plannedMt * 100) / 100,
        billedBags: b.billedBags,
        billedMt: Math.round(b.billedMt * 100) / 100,
        cutOrGapBags: cutOrGap,
        carryForwardBags: b.carryForwardBags,
        efficiencyPct:
          b.plannedBags > 0 ? Math.round((b.billedBags / b.plannedBags) * 1000) / 10 : 0,
        estimatedValueInr: b.estValueInr,
      };
    });

  // B. Party-Wise x Date-Wise MIS
  const partyDateMap = new Map<
    string,
    {
      dateIso: string;
      drCode: string;
      agNo: string;
      partyName: string;
      route: string;
      salesman: string;
      salesManager: string;
      plantCode: string;
      distCode: string;
      distLabel: string;
      demandIds: Set<string>;
      vehicleNos: Set<string>;
      obdNos: Set<string>;
      plannedBags: number;
      plannedMt: number;
      billedBags: number;
      billedMt: number;
      estValueInr: number;
      hasHold: boolean;
      hasUnpunched: boolean;
    }
  >();

  // Pending balance map by Party (DR/AG) so Party x Date shows current open unplanned balance too
  const pendingRemByParty = new Map<string, number>();
  for (const p of filteredPendingDimOnly) {
    const pKey = ((p.row.drCode || '').trim().toUpperCase() || p.agNo || normalizePartyNameLookup(p.row.partyName));
    if (pKey && p.remainingOpenQty > 0) {
      pendingRemByParty.set(pKey, (pendingRemByParty.get(pKey) || 0) + p.remainingOpenQty);
    }
  }

  for (const e of filteredArchive) {
    const drU = (e.rec.drCode || '').trim().toUpperCase();
    const partyIdentity = drU || e.agNo || normalizePartyNameLookup(e.rec.partyName);
    const k = `${e.dateIso}||${partyIdentity}||${e.meta.plantCode}||${e.meta.distCode}`;
    let row = partyDateMap.get(k);
    if (!row) {
      row = {
        dateIso: e.dateIso,
        drCode: drU,
        agNo: e.agNo,
        partyName: e.rec.partyName || drU || e.agNo,
        route: e.meta.route,
        salesman: e.meta.salesman,
        salesManager: e.meta.salesManager,
        plantCode: e.meta.plantCode,
        distCode: e.meta.distCode,
        distLabel: e.meta.distLabel,
        demandIds: new Set(),
        vehicleNos: new Set(),
        obdNos: new Set(),
        plannedBags: 0,
        plannedMt: 0,
        billedBags: 0,
        billedMt: 0,
        estValueInr: 0,
        hasHold: false,
        hasUnpunched: false,
      };
      partyDateMap.set(k, row);
    }
    row.demandIds.add(e.rec.demandId);
    if (e.rec.vehicleNo) row.vehicleNos.add(e.rec.vehicleNo.trim().toUpperCase());
    if (e.obdNoDisplay) {
      e.obdNoDisplay
        .split(/[,\s]+/)
        .filter(Boolean)
        .forEach((o) => row!.obdNos.add(o));
    }
    row.plannedBags += e.plannedBags;
    row.plannedMt += e.plannedMt;
    row.billedBags += e.billedBags;
    row.billedMt += e.billedMt;
    row.estValueInr += e.estValueInr;
    if (e.isHold) row.hasHold = true;
    else if (!e.isPunched) row.hasUnpunched = true;
  }

  const partyDate: PartyDateMisRow[] = Array.from(partyDateMap.entries())
    .map(([key, row]) => {
      const pId = row.drCode || row.agNo || normalizePartyNameLookup(row.partyName);
      const cutOrGap = Math.max(0, row.plannedBags - row.billedBags);
      const fillRatePct =
        row.plannedBags > 0 ? Math.round((row.billedBags / row.plannedBags) * 1000) / 10 : 0;
      let statusLabel = 'BILLED';
      if (row.hasHold && row.billedBags === 0) statusLabel = 'HOLD / CF';
      else if (row.billedBags === 0 && row.hasUnpunched) statusLabel = 'PENDING OBD';
      else if (cutOrGap > 0) statusLabel = 'PARTIAL / CUT';
      else if (row.billedBags > row.plannedBags) statusLabel = 'OVER BILLED';

      return {
        key,
        dateIso: row.dateIso,
        drCode: row.drCode,
        agNo: row.agNo,
        partyName: row.partyName,
        route: row.route,
        salesman: row.salesman,
        salesManager: row.salesManager,
        plantCode: row.plantCode,
        distributionChannel: row.distCode,
        distributionChannelLabel: row.distLabel,
        demandsCount: row.demandIds.size,
        demandIds: Array.from(row.demandIds),
        vehicleNos: Array.from(row.vehicleNos),
        obdNos: Array.from(row.obdNos),
        plannedBags: row.plannedBags,
        plannedMt: Math.round(row.plannedMt * 100) / 100,
        billedBags: row.billedBags,
        billedMt: Math.round(row.billedMt * 100) / 100,
        pendingUnplannedBags: pendingRemByParty.get(pId) || 0,
        cutOrGapBags: cutOrGap,
        fillRatePct,
        estimatedValueInr: row.estValueInr,
        statusLabel,
      };
    })
    .sort((a, b) => {
      const dCmp = b.dateIso.localeCompare(a.dateIso);
      if (dCmp !== 0) return dCmp;
      return b.plannedBags - a.plannedBags;
    });

  // C. Salesman-Wise MIS
  const salesmanMap = new Map<
    string,
    {
      managers: Set<string>;
      parties: Set<string>;
      routes: Set<string>;
      demands: Set<string>;
      vehicles: Set<string>;
      openPoolBags: number;
      remainingOpenBags: number;
      plannedBags: number;
      plannedMt: number;
      billedBags: number;
      billedMt: number;
      estValueInr: number;
    }
  >();
  const ensureSalesmanBucket = (name: string) => {
    let b = salesmanMap.get(name);
    if (!b) {
      b = {
        managers: new Set(),
        parties: new Set(),
        routes: new Set(),
        demands: new Set(),
        vehicles: new Set(),
        openPoolBags: 0,
        remainingOpenBags: 0,
        plannedBags: 0,
        plannedMt: 0,
        billedBags: 0,
        billedMt: 0,
        estValueInr: 0,
      };
      salesmanMap.set(name, b);
    }
    return b;
  };
  for (const p of filteredPendingDimOnly) {
    const b = ensureSalesmanBucket(p.meta.salesman);
    if (p.meta.salesManager && p.meta.salesManager !== 'Unassigned') b.managers.add(p.meta.salesManager);
    const pKey = (p.row.drCode || p.agNo || p.row.partyName).trim().toUpperCase();
    if (pKey) b.parties.add(pKey);
    if (p.meta.route) b.routes.add(p.meta.route);
    b.openPoolBags += p.sapOpenQty;
    b.remainingOpenBags += p.remainingOpenQty;
  }
  for (const e of filteredArchive) {
    const b = ensureSalesmanBucket(e.meta.salesman);
    if (e.meta.salesManager && e.meta.salesManager !== 'Unassigned') b.managers.add(e.meta.salesManager);
    const pKey = (e.rec.drCode || e.agNo || e.rec.partyName).trim().toUpperCase();
    if (pKey) b.parties.add(pKey);
    if (e.meta.route) b.routes.add(e.meta.route);
    if (e.rec.demandId) b.demands.add(e.rec.demandId.trim().toUpperCase());
    if (e.rec.vehicleNo && !isHoldPlaceholderVehicle(e.rec.vehicleNo)) {
      b.vehicles.add(e.rec.vehicleNo.trim().toUpperCase());
    }
    b.plannedBags += e.plannedBags;
    b.plannedMt += e.plannedMt;
    b.billedBags += e.billedBags;
    b.billedMt += e.billedMt;
    b.estValueInr += e.estValueInr;
  }

  const salesmanWise: SalesmanMisRow[] = Array.from(salesmanMap.entries())
    .map(([salesman, b]) => {
      const cutOrGapBags = Math.max(0, b.plannedBags - b.billedBags);
      return {
        salesman,
        salesManagers: Array.from(b.managers),
        partiesCount: b.parties.size,
        routesCount: b.routes.size,
        demandsCount: b.demands.size,
        vehiclesCount: b.vehicles.size,
        openPendingPoolBags: b.openPoolBags,
        plannedBags: b.plannedBags,
        plannedMt: Math.round(b.plannedMt * 100) / 100,
        billedBags: b.billedBags,
        billedMt: Math.round(b.billedMt * 100) / 100,
        remainingOpenBags: b.remainingOpenBags,
        cutOrGapBags,
        fillRatePct:
          b.plannedBags > 0 ? Math.round((b.billedBags / b.plannedBags) * 1000) / 10 : 0,
        sharePct:
          totalPlannedBags > 0 ? Math.round((b.plannedBags / totalPlannedBags) * 1000) / 10 : 0,
        estimatedValueInr: b.estValueInr,
      };
    })
    .sort((a, b) => b.plannedBags - a.plannedBags || b.openPendingPoolBags - a.openPendingPoolBags);

  // D. Sales Manager-Wise MIS
  const managerMap = new Map<
    string,
    {
      salesmen: Set<string>;
      parties: Set<string>;
      demands: Set<string>;
      vehicles: Set<string>;
      openPoolBags: number;
      remainingOpenBags: number;
      plannedBags: number;
      plannedMt: number;
      billedBags: number;
      billedMt: number;
      estValueInr: number;
    }
  >();
  const ensureMgrBucket = (name: string) => {
    let b = managerMap.get(name);
    if (!b) {
      b = {
        salesmen: new Set(),
        parties: new Set(),
        demands: new Set(),
        vehicles: new Set(),
        openPoolBags: 0,
        remainingOpenBags: 0,
        plannedBags: 0,
        plannedMt: 0,
        billedBags: 0,
        billedMt: 0,
        estValueInr: 0,
      };
      managerMap.set(name, b);
    }
    return b;
  };
  for (const p of filteredPendingDimOnly) {
    const b = ensureMgrBucket(p.meta.salesManager);
    if (p.meta.salesman && p.meta.salesman !== 'Unassigned') b.salesmen.add(p.meta.salesman);
    const pKey = (p.row.drCode || p.agNo || p.row.partyName).trim().toUpperCase();
    if (pKey) b.parties.add(pKey);
    b.openPoolBags += p.sapOpenQty;
    b.remainingOpenBags += p.remainingOpenQty;
  }
  for (const e of filteredArchive) {
    const b = ensureMgrBucket(e.meta.salesManager);
    if (e.meta.salesman && e.meta.salesman !== 'Unassigned') b.salesmen.add(e.meta.salesman);
    const pKey = (e.rec.drCode || e.agNo || e.rec.partyName).trim().toUpperCase();
    if (pKey) b.parties.add(pKey);
    if (e.rec.demandId) b.demands.add(e.rec.demandId.trim().toUpperCase());
    if (e.rec.vehicleNo && !isHoldPlaceholderVehicle(e.rec.vehicleNo)) {
      b.vehicles.add(e.rec.vehicleNo.trim().toUpperCase());
    }
    b.plannedBags += e.plannedBags;
    b.plannedMt += e.plannedMt;
    b.billedBags += e.billedBags;
    b.billedMt += e.billedMt;
    b.estValueInr += e.estValueInr;
  }

  const salesManagerWise: SalesManagerMisRow[] = Array.from(managerMap.entries())
    .map(([salesManager, b]) => {
      const cutOrGapBags = Math.max(0, b.plannedBags - b.billedBags);
      return {
        salesManager,
        salesmenCount: b.salesmen.size,
        salesmenList: Array.from(b.salesmen).sort(),
        partiesCount: b.parties.size,
        demandsCount: b.demands.size,
        vehiclesCount: b.vehicles.size,
        openPendingPoolBags: b.openPoolBags,
        plannedBags: b.plannedBags,
        plannedMt: Math.round(b.plannedMt * 100) / 100,
        billedBags: b.billedBags,
        billedMt: Math.round(b.billedMt * 100) / 100,
        remainingOpenBags: b.remainingOpenBags,
        cutOrGapBags,
        fillRatePct:
          b.plannedBags > 0 ? Math.round((b.billedBags / b.plannedBags) * 1000) / 10 : 0,
        sharePct:
          totalPlannedBags > 0 ? Math.round((b.plannedBags / totalPlannedBags) * 1000) / 10 : 0,
        estimatedValueInr: b.estValueInr,
      };
    })
    .sort((a, b) => b.plannedBags - a.plannedBags || b.openPendingPoolBags - a.openPendingPoolBags);

  // E. Distribution Channel x Plant-Wise MIS
  const cpMap = new Map<
    string,
    {
      plantCode: string;
      distCode: string;
      distLabel: string;
      demands: Set<string>;
      vehicles: Set<string>;
      parties: Set<string>;
      openPoolBags: number;
      remainingOpenBags: number;
      plannedBags: number;
      plannedMt: number;
      billedBags: number;
      billedMt: number;
      estValueInr: number;
    }
  >();
  const ensureCpBucket = (plant: string, code: string, label: string) => {
    const key = `${plant}||${code}`;
    let b = cpMap.get(key);
    if (!b) {
      b = {
        plantCode: plant,
        distCode: code,
        distLabel: label,
        demands: new Set(),
        vehicles: new Set(),
        parties: new Set(),
        openPoolBags: 0,
        remainingOpenBags: 0,
        plannedBags: 0,
        plannedMt: 0,
        billedBags: 0,
        billedMt: 0,
        estValueInr: 0,
      };
      cpMap.set(key, b);
    }
    return b;
  };
  for (const p of filteredPendingDimOnly) {
    const b = ensureCpBucket(p.meta.plantCode, p.meta.distCode, p.meta.distLabel);
    const pKey = (p.row.drCode || p.agNo || p.row.partyName).trim().toUpperCase();
    if (pKey) b.parties.add(pKey);
    b.openPoolBags += p.sapOpenQty;
    b.remainingOpenBags += p.remainingOpenQty;
  }
  for (const e of filteredArchive) {
    const b = ensureCpBucket(e.meta.plantCode, e.meta.distCode, e.meta.distLabel);
    if (e.rec.demandId) b.demands.add(e.rec.demandId.trim().toUpperCase());
    if (e.rec.vehicleNo && !isHoldPlaceholderVehicle(e.rec.vehicleNo)) {
      b.vehicles.add(e.rec.vehicleNo.trim().toUpperCase());
    }
    const pKey = (e.rec.drCode || e.agNo || e.rec.partyName).trim().toUpperCase();
    if (pKey) b.parties.add(pKey);
    b.plannedBags += e.plannedBags;
    b.plannedMt += e.plannedMt;
    b.billedBags += e.billedBags;
    b.billedMt += e.billedMt;
    b.estValueInr += e.estValueInr;
  }

  const channelPlantWise: DistChannelPlantMisRow[] = Array.from(cpMap.entries())
    .map(([key, b]) => {
      const cutOrGapBags = Math.max(0, b.plannedBags - b.billedBags);
      return {
        key,
        plantCode: b.plantCode,
        distributionChannel: b.distCode,
        distributionChannelLabel: b.distLabel,
        demandsCount: b.demands.size,
        vehiclesCount: b.vehicles.size,
        partiesCount: b.parties.size,
        openPendingPoolBags: b.openPoolBags,
        plannedBags: b.plannedBags,
        plannedMt: Math.round(b.plannedMt * 100) / 100,
        billedBags: b.billedBags,
        billedMt: Math.round(b.billedMt * 100) / 100,
        remainingOpenBags: b.remainingOpenBags,
        cutOrGapBags,
        fillRatePct:
          b.plannedBags > 0 ? Math.round((b.billedBags / b.plannedBags) * 1000) / 10 : 0,
        sharePct:
          totalPlannedBags > 0 ? Math.round((b.plannedBags / totalPlannedBags) * 1000) / 10 : 0,
        estimatedValueInr: b.estValueInr,
      };
    })
    .sort((a, b) => b.plannedBags - a.plannedBags || b.openPendingPoolBags - a.openPendingPoolBags);

  // F. Product-Wise MIS (SKU x Plant x Channel)
  const prodMisMap = new Map<
    string,
    {
      materialCode: string;
      productDescription: string;
      plantCode: string;
      distCode: string;
      distLabel: string;
      parties: Set<string>;
      vehicles: Set<string>;
      openPoolBags: number;
      remainingOpenBags: number;
      plannedBags: number;
      plannedMt: number;
      billedBags: number;
      billedMt: number;
      estValueInr: number;
    }
  >();
  const ensureProdBucket = (
    matCode: string,
    desc: string,
    plant: string,
    distCode: string,
    distLabel: string
  ) => {
    const normSku = normalizeSkuKey(matCode || desc) || 'UNKNOWN';
    const key = `${normSku}||${plant}||${distCode}`;
    let b = prodMisMap.get(key);
    if (!b) {
      b = {
        materialCode: matCode || normSku,
        productDescription: desc || matCode || normSku,
        plantCode: plant,
        distCode,
        distLabel,
        parties: new Set(),
        vehicles: new Set(),
        openPoolBags: 0,
        remainingOpenBags: 0,
        plannedBags: 0,
        plannedMt: 0,
        billedBags: 0,
        billedMt: 0,
        estValueInr: 0,
      };
      prodMisMap.set(key, b);
    }
    return b;
  };
  for (const p of filteredPendingDimOnly) {
    const b = ensureProdBucket(
      p.row.productCode,
      p.row.productDescription,
      p.meta.plantCode,
      p.meta.distCode,
      p.meta.distLabel
    );
    const pKey = (p.row.drCode || p.agNo || p.row.partyName).trim().toUpperCase();
    if (pKey) b.parties.add(pKey);
    b.openPoolBags += p.sapOpenQty;
    b.remainingOpenBags += p.remainingOpenQty;
  }
  for (const e of filteredArchive) {
    const b = ensureProdBucket(
      e.rec.materialCode,
      e.rec.productDescription,
      e.meta.plantCode,
      e.meta.distCode,
      e.meta.distLabel
    );
    const pKey = (e.rec.drCode || e.agNo || e.rec.partyName).trim().toUpperCase();
    if (pKey) b.parties.add(pKey);
    if (e.rec.vehicleNo && !isHoldPlaceholderVehicle(e.rec.vehicleNo)) {
      b.vehicles.add(e.rec.vehicleNo.trim().toUpperCase());
    }
    b.plannedBags += e.plannedBags;
    b.plannedMt += e.plannedMt;
    b.billedBags += e.billedBags;
    b.billedMt += e.billedMt;
    b.estValueInr += e.estValueInr;
  }

  const productWise: ProductMisRow[] = Array.from(prodMisMap.entries())
    .map(([key, b]) => {
      const cutOrGapBags = Math.max(0, b.plannedBags - b.billedBags);
      return {
        key,
        materialCode: b.materialCode,
        productDescription: b.productDescription,
        plantCode: b.plantCode,
        distributionChannel: b.distCode,
        distributionChannelLabel: b.distLabel,
        partiesCount: b.parties.size,
        vehiclesCount: b.vehicles.size,
        openPendingPoolBags: b.openPoolBags,
        plannedBags: b.plannedBags,
        plannedMt: Math.round(b.plannedMt * 100) / 100,
        billedBags: b.billedBags,
        billedMt: Math.round(b.billedMt * 100) / 100,
        remainingOpenBags: b.remainingOpenBags,
        cutOrGapBags,
        sharePct:
          totalPlannedBags > 0 ? Math.round((b.plannedBags / totalPlannedBags) * 1000) / 10 : 0,
        estimatedValueInr: b.estValueInr,
      };
    })
    .sort((a, b) => b.plannedBags - a.plannedBags || b.openPendingPoolBags - a.openPendingPoolBags);

  // 7. Full 360° End-to-End Reconciliation ("Kuch Bhi Missing Nahi")
  const recoItems: Full360RecoLineItem[] = [];
  let totalPendingBags = 0;
  let totalPlannedFromPendingBags = 0;
  let totalRemainingOpenBags = 0;
  let totalOverPlannedBags = 0;
  let totalCreditBlockedBags = 0;

  // 7A. Pending Orders Exposure (Filtered by dimensions + search)
  for (const p of filteredPendingDimOnly) {
    totalPendingBags += p.sapOpenQty;
    totalPlannedFromPendingBags += Math.min(p.sapOpenQty, p.alreadyPlannedQty);
    totalRemainingOpenBags += p.remainingOpenQty;
    totalOverPlannedBags += p.overPlannedQty;
    if (p.hasCreditOrDelivBlock && p.remainingOpenQty > 0) {
      totalCreditBlockedBags += p.remainingOpenQty;
    }

    const pendPlantMismatch = Boolean(
      p.sapPlantCode &&
        p.plannedPlantCode &&
        p.plannedPlantCode !== 'UNSPECIFIED' &&
        p.sapPlantCode !== p.plannedPlantCode
    );

    if (p.overPlannedQty > 0) {
      recoItems.push({
        id: `pend_over_${p.row.id}`,
        category: 'OVER_PLANNED',
        isDiscrepancy: true,
        dateIso: p.orderDateIso || localDateIso(),
        demandId: '',
        colorCode: '',
        vehicleNo: '',
        sapVehicleNo: '',
        obdNo: '',
        salesOrder: p.row.salesOrder,
        lineItemNo: p.row.lineItemNo || '',
        drCode: p.row.drCode,
        agNo: p.agNo,
        partyName: p.row.partyName,
        route: p.meta.route,
        plantCode: pendPlantMismatch ? p.plannedPlantCode : p.meta.plantCode,
        sapPlantCode: p.sapPlantCode || undefined,
        plantMismatch: pendPlantMismatch || undefined,
        distributionChannel: p.meta.distCode,
        distributionChannelLabel: p.meta.distLabel,
        salesman: p.meta.salesman,
        salesManager: p.meta.salesManager,
        materialCode: p.row.productCode,
        productDescription: p.row.productDescription,
        sapOpenQty: p.sapOpenQty,
        plannedQty: p.alreadyPlannedQty,
        actualBilledQty: 0,
        remainingBalanceQty: 0,
        varianceQty: p.overPlannedQty,
        diagnosis: `Pending Pool mein Open Qty (${p.sapOpenQty}) se zyada Demand (${p.alreadyPlannedQty}) plan hai (+${p.overPlannedQty}b over).${
          pendPlantMismatch ? ` Plant ${p.plannedPlantCode} → SAP ${p.sapPlantCode}.` : ''
        }`,
        suggestedAction: 'Remaining Balance ya Demand Edit mein extra qty reduce/deduct karein',
      });
    } else if (p.hasCreditOrDelivBlock && p.remainingOpenQty > 0) {
      const reason = [p.row.creditBlock, p.row.deliveryBlock, p.row.overdueDays ? `OD ${p.row.overdueDays}d` : '']
        .filter(Boolean)
        .join(' · ');
      recoItems.push({
        id: `pend_blk_${p.row.id}`,
        category: 'CREDIT_BLOCKED',
        isDiscrepancy: true,
        dateIso: p.orderDateIso || localDateIso(),
        demandId: '',
        colorCode: '',
        vehicleNo: '',
        sapVehicleNo: '',
        obdNo: '',
        salesOrder: p.row.salesOrder,
        lineItemNo: p.row.lineItemNo || '',
        drCode: p.row.drCode,
        agNo: p.agNo,
        partyName: p.row.partyName,
        route: p.meta.route,
        plantCode: pendPlantMismatch ? p.plannedPlantCode : p.meta.plantCode,
        sapPlantCode: p.sapPlantCode || undefined,
        plantMismatch: pendPlantMismatch || undefined,
        distributionChannel: p.meta.distCode,
        distributionChannelLabel: p.meta.distLabel,
        salesman: p.meta.salesman,
        salesManager: p.meta.salesManager,
        materialCode: p.row.productCode,
        productDescription: p.row.productDescription,
        sapOpenQty: p.sapOpenQty,
        plannedQty: p.alreadyPlannedQty,
        actualBilledQty: 0,
        remainingBalanceQty: p.remainingOpenQty,
        varianceQty: -p.remainingOpenQty,
        diagnosis: `SAP Block (${reason}): ${p.remainingOpenQty}b pending dispatch hold par hai.`,
        suggestedAction: 'Accounts/Salesman se credit release karwayein',
      });
    } else if (p.remainingOpenQty > 0) {
      recoItems.push({
        id: `pend_open_${p.row.id}`,
        category: 'OPEN_PENDING',
        isDiscrepancy: pendPlantMismatch,
        dateIso: p.orderDateIso || localDateIso(),
        demandId: '',
        colorCode: '',
        vehicleNo: '',
        sapVehicleNo: '',
        obdNo: '',
        salesOrder: p.row.salesOrder,
        lineItemNo: p.row.lineItemNo || '',
        drCode: p.row.drCode,
        agNo: p.agNo,
        partyName: p.row.partyName,
        route: p.meta.route,
        plantCode: pendPlantMismatch ? p.plannedPlantCode : p.meta.plantCode,
        sapPlantCode: p.sapPlantCode || undefined,
        plantMismatch: pendPlantMismatch || undefined,
        distributionChannel: p.meta.distCode,
        distributionChannelLabel: p.meta.distLabel,
        salesman: p.meta.salesman,
        salesManager: p.meta.salesManager,
        materialCode: p.row.productCode,
        productDescription: p.row.productDescription,
        sapOpenQty: p.sapOpenQty,
        plannedQty: p.alreadyPlannedQty,
        actualBilledQty: 0,
        remainingBalanceQty: p.remainingOpenQty,
        varianceQty: 0,
        diagnosis: `Unplanned Pending Balance: ${p.remainingOpenQty}b abhi kisi truck par load nahi hua.${
          pendPlantMismatch ? ` Plant Shift: Pending ${p.plannedPlantCode} → SAP VL06O ${p.sapPlantCode}.` : ''
        }`,
        suggestedAction: pendPlantMismatch
          ? `Sync Plant (${p.plannedPlantCode} → ${p.sapPlantCode}) & truck allocate karein`
          : 'Route Planner ya Quick Input se truck allocate karein',
      });
    }
  }

  // 7B. VL06O Snapshot Audit + Archive Demand Lines
  let punchedArchiveBags = 0;
  let unpunchedActiveBags = 0;
  let holdCarryForwardBags = 0;
  const holdDemandIds = new Set<string>();

  let vl06oExactMatchedBags = 0;
  let vl06oAtpSplitBags = 0;
  let vl06oShortBags = 0;
  let vl06oOverBags = 0;
  let vl06oUnbilledInTruckBags = 0;
  let vl06oNoSapMatchTruckBags = 0;
  let vl06oExtraUnplannedSapBags = 0;
  let vl06oVehicleMismatchCount = 0;
  let vl06oKeepDemandNoteCount = 0;

  // Map Archive lines already represented in VL06O audit so we emit each line cleanly without duplication
  const coveredDemandIdsFromVl06o = new Set<string>();

  for (const ar of auditRows) {
    const dt = normalizeDateIso(ar.obdDateIso || ar.demandDateIso) || localDateIso();
    if (!matchesDateFilter(dt)) continue;

    const did = (ar.demandId || '').trim().toUpperCase();
    const so = (ar.salesOrder || '').trim().toUpperCase();
    const dr = (ar.drCode || '').trim().toUpperCase();
    const sku = normalizeSkuKey(ar.materialCode || ar.sapMaterialCode || '');
    const archRowsForDid = did ? archByDemandId.get(did) || [] : [];
    const exactArch = archRowsForDid.find(
      (r) =>
        (so ? (r.salesOrder || '').trim().toUpperCase() === so : true) &&
        (dr ? (r.drCode || '').trim().toUpperCase() === dr : true) &&
        (sku ? normalizeSkuKey(r.materialCode) === sku : true)
    );
    const firstArch = exactArch || archRowsForDid[0];
    const planKey = buildOrderPlanKey(
      ar.drCode,
      ar.salesOrder,
      ar.materialCode,
      ar.agNo,
      '',
      ar.partyName
    );
    const liveCleanRow =
      (planKey ? cleanByPlanKey.get(planKey) : undefined) ||
      (so ? cleanBySo.get(so) : undefined) ||
      (dr ? cleanByDr.get(dr) : undefined);

    const sapPlant = normalizePlantCode(ar.sapPlantCode) || resolveSapPlant(did, so, dr, sku);
    const livePlannedPlant =
      normalizePlantCode(firstArch?.plantCode) ||
      normalizePlantCode(liveCleanRow?.plantCode) ||
      normalizePlantCode(ar.plannedPlantCode);
    const hasPlantMismatch = Boolean(
      ar.source === 'DEMAND_LINE' && sapPlant && livePlannedPlant && sapPlant !== livePlannedPlant
    );

    const rawMeta = resolveEnrichment({
      drCode: ar.drCode,
      agNo: ar.agNo,
      partyName: ar.partyName,
      salesOrder: ar.salesOrder,
      route: ar.route || firstArch?.route,
      plantCode: sapPlant || livePlannedPlant || ar.plantCode,
      distributionChannel: ar.distributionChannel || firstArch?.distributionChannel,
      salesman: ar.salesman || firstArch?.salesman,
      salesManager: ar.salesManager || firstArch?.salesManager,
      planKey,
    });
    const meta =
      sapPlant && rawMeta.plantCode !== sapPlant
        ? { ...rawMeta, plantCode: sapPlant }
        : rawMeta;

    if (
      !matchesDimensionFilter(meta, [
        ar.demandId,
        ar.vehicleNo,
        ar.sapVehicleNo,
        ar.colorCode,
        ar.drCode,
        ar.agNo,
        ar.partyName,
        ar.salesOrder,
        ar.materialCode,
        ar.productDescription,
        ar.obdNo,
        livePlannedPlant,
        sapPlant,
      ])
    ) {
      continue;
    }

    if (did && ar.source === 'DEMAND_LINE') {
      coveredDemandIdsFromVl06o.add(did);
    }

    const plannedQ = Math.max(0, Number(ar.plannedQty) || 0);
    const sapQ = Math.max(0, Number(ar.sapBilledQty) || 0);
    const diffQ = sapQ - plannedQ;
    const dMeta = did ? getDemandMetaEntry(demandMeta, did) : undefined;
    const isHold =
      isHoldPlaceholderVehicle(ar.vehicleNo) ||
      dMeta?.carryForwardStatus === 'POSTPONED_HOLD' ||
      dMeta?.carryForwardStatus === 'CARRY_FORWARD';
    const keepKey = did ? `${did}||${ar.vehicleNo.trim().toUpperCase()}` : '';
    const auditKeepKey = `${ar.auditId}||${ar.auditStatus}||${ar.plannedQty}||${ar.sapBilledQty}||${(
      ar.vehicleNo || ''
    ).toUpperCase()}->${(ar.sapVehicleNo || '').toUpperCase()}`.toUpperCase();
    const isKeepNote = Boolean(
      (keepKey && keepDemandSet.has(keepKey)) || keepDemandSet.has(auditKeepKey)
    );

    let cat: Full360RecoCategory = 'OK_EXACT';
    let isDiscrepancy = Boolean(ar.isIssue);
    let suggestedAction = 'All clear';
    let diagnosisText = ar.diagnosisReason || '';

    if (ar.auditStatus === 'EXTRA_UNPLANNED_SAP') {
      cat = 'EXTRA_UNPLANNED_SAP';
      isDiscrepancy = true;
      vl06oExtraUnplannedSapBags += sapQ;
      suggestedAction = 'VL06O Unmatched Tab se 1-click Demand banayein ya merge karein';
    } else if (ar.auditStatus === 'UNBILLED_LINE') {
      cat = 'UNBILLED_IN_TRUCK';
      isDiscrepancy = true;
      vl06oUnbilledInTruckBags += plannedQ;
      suggestedAction = 'Qty 0 sync karein (Return Pending) ya SAP mein OBD banayein';
    } else if (ar.auditStatus === 'SHORT_BILLED') {
      cat = 'SHORT_BILLED';
      isDiscrepancy = true;
      vl06oShortBags += Math.max(0, plannedQ - sapQ);
      suggestedAction = `Sync -> ${sapQ} karein (bache ${plannedQ - sapQ}b Pending mein wapas khulenge)`;
    } else if (ar.auditStatus === 'OVER_BILLED') {
      cat = 'OVER_BILLED';
      isDiscrepancy = true;
      vl06oOverBags += Math.max(0, sapQ - plannedQ);
      suggestedAction = `Sync -> ${sapQ} karein ya Extra SO Pending check karein`;
    } else if (ar.auditStatus === 'NO_SAP_MATCH') {
      if (isHold) {
        cat = 'CARRY_FORWARD_HOLD';
        isDiscrepancy = true;
        suggestedAction = 'Next-day gaadi assign karein';
      } else {
        cat = 'PLANNED_PENDING_OBD';
        isDiscrepancy = true;
        vl06oNoSapMatchTruckBags += plannedQ;
        suggestedAction = 'SAP VL06O mein OBD missing ya gaadi pending hai';
      }
    } else if (ar.vehicleMismatch) {
      if (isKeepNote) {
        cat = 'KEEP_DEMAND_SAP_NOTE';
        isDiscrepancy = true;
        vl06oKeepDemandNoteCount += 1;
        suggestedAction = 'SAP VT02N/VL02N mein truck no update karna baki (Copy SAP Note)';
      } else {
        cat = 'VEHICLE_SWAP';
        isDiscrepancy = true;
        vl06oVehicleMismatchCount += 1;
        suggestedAction = `Fix Gaadi (${ar.sapVehicleNo}) ya Keep Demand mark karein`;
      }
    } else if (hasPlantMismatch) {
      if (isKeepNote) {
        cat = 'KEEP_DEMAND_SAP_NOTE';
        isDiscrepancy = true;
        vl06oKeepDemandNoteCount += 1;
        suggestedAction = `Demand Plant (${livePlannedPlant}) kept — SAP Plant ${sapPlant} note check karein`;
      } else {
        cat = 'PLANT_SHIFT';
        isDiscrepancy = true;
        suggestedAction = `Sync Plant (${livePlannedPlant} → ${sapPlant})`;
        if (!diagnosisText.includes('Plant')) {
          diagnosisText = `Plant Shift: Demand/Pending mein ${livePlannedPlant} tha, SAP VL06O mein ${sapPlant} se bill hua. ${diagnosisText}`.trim();
        }
      }
    } else if (ar.auditStatus === 'MATCHED_ATP_SPLIT') {
      cat = 'OK_ATP_SPLIT';
      isDiscrepancy = false;
      vl06oAtpSplitBags += sapQ;
    } else {
      cat = 'OK_EXACT';
      isDiscrepancy = false;
      vl06oExactMatchedBags += sapQ;
    }

    if (hasPlantMismatch && cat !== 'PLANT_SHIFT' && !isKeepNote) {
      if (!diagnosisText.includes('Plant')) {
        diagnosisText = `${diagnosisText} · Plant Shift: ${livePlannedPlant} → SAP ${sapPlant}`.trim();
      }
      if (suggestedAction === 'All clear') {
        suggestedAction = `Sync Plant (${livePlannedPlant} → ${sapPlant})`;
      } else if (!suggestedAction.includes('Sync Plant')) {
        suggestedAction = `${suggestedAction} + Sync Plant (${livePlannedPlant} → ${sapPlant})`;
      }
    }

    recoItems.push({
      id: `vl_${ar.auditId}`,
      category: cat,
      isDiscrepancy,
      dateIso: dt,
      demandId: ar.demandId,
      colorCode: ar.colorCode,
      vehicleNo: ar.vehicleNo,
      sapVehicleNo: ar.sapVehicleNo,
      obdNo: ar.obdNo,
      salesOrder: ar.salesOrder,
      lineItemNo: firstArch?.lineItemNo || '',
      drCode: ar.drCode,
      agNo: ar.agNo,
      partyName: ar.partyName,
      route: meta.route,
      plantCode: hasPlantMismatch ? livePlannedPlant : meta.plantCode,
      sapPlantCode: sapPlant || undefined,
      plantMismatch: hasPlantMismatch || undefined,
      distributionChannel: meta.distCode,
      distributionChannelLabel: meta.distLabel,
      salesman: meta.salesman,
      salesManager: meta.salesManager,
      materialCode: ar.materialCode || ar.sapMaterialCode,
      productDescription: ar.productDescription,
      sapOpenQty: cleanByPlanKey.get(planKey)?.openQuantity || 0,
      plannedQty: plannedQ,
      actualBilledQty: sapQ,
      remainingBalanceQty: cleanByPlanKey.get(planKey)
        ? Math.max(0, (cleanByPlanKey.get(planKey)!.openQuantity || 0) - (plannedByKey.get(planKey) || 0))
        : 0,
      varianceQty: diffQ,
      diagnosis: diagnosisText,
      suggestedAction,
    });
  }

  // Tally archive lines & emit any archive lines NOT covered by VL06O snapshot
  for (const e of filteredArchive) {
    const did = e.rec.demandId.trim().toUpperCase();
    if (e.isHold) {
      holdCarryForwardBags += e.plannedBags;
      holdDemandIds.add(did);
    } else if (e.isPunched) {
      punchedArchiveBags += e.plannedBags;
    } else {
      unpunchedActiveBags += e.plannedBags;
    }

    if (coveredDemandIdsFromVl06o.has(did)) continue;

    const archPlantMismatch = Boolean(
      e.sapPlantCode && e.plannedPlantCode && e.sapPlantCode !== e.plannedPlantCode
    );
    const cat: Full360RecoCategory = e.isHold
      ? 'CARRY_FORWARD_HOLD'
      : archPlantMismatch
      ? 'PLANT_SHIFT'
      : e.isPunched
      ? 'OK_EXACT'
      : 'PLANNED_PENDING_OBD';
    const isDiscrepancy = e.isHold || !e.isPunched || archPlantMismatch;
    const diffQ = e.billedBags - e.plannedBags;
    const planKey = buildOrderPlanKey(
      e.rec.drCode,
      e.rec.salesOrder,
      e.rec.materialCode,
      e.agNo,
      e.rec.posCode || '',
      e.rec.partyName
    );
    const pOpen = planKey ? cleanByPlanKey.get(planKey)?.openQuantity || 0 : 0;
    const pPlanned = planKey ? plannedByKey.get(planKey) || 0 : 0;

    recoItems.push({
      id: `arch_${e.rec.id}`,
      category: cat,
      isDiscrepancy,
      dateIso: e.dateIso,
      demandId: e.rec.demandId,
      colorCode: e.rec.colorCode,
      vehicleNo: e.rec.vehicleNo,
      sapVehicleNo: e.isPunched ? e.rec.vehicleNo : '',
      obdNo: e.obdNoDisplay,
      salesOrder: e.rec.salesOrder,
      lineItemNo: e.rec.lineItemNo || '',
      drCode: e.rec.drCode,
      agNo: e.agNo,
      partyName: e.rec.partyName,
      route: e.meta.route,
      plantCode: archPlantMismatch ? e.plannedPlantCode : e.meta.plantCode,
      sapPlantCode: e.sapPlantCode || undefined,
      plantMismatch: archPlantMismatch || undefined,
      distributionChannel: e.meta.distCode,
      distributionChannelLabel: e.meta.distLabel,
      salesman: e.meta.salesman,
      salesManager: e.meta.salesManager,
      materialCode: e.rec.materialCode,
      productDescription: e.rec.productDescription,
      sapOpenQty: pOpen,
      plannedQty: e.plannedBags,
      actualBilledQty: e.billedBags,
      remainingBalanceQty: Math.max(0, pOpen - pPlanned),
      varianceQty: diffQ,
      diagnosis: e.isHold
        ? 'Hold / Carry-Forward demand — next-day dispatch ke liye pending hai.'
        : archPlantMismatch
        ? `Plant Shift: Demand/Order mein ${e.plannedPlantCode} tha, par SAP VL06O mein ${e.sapPlantCode} se bill hua.`
        : e.isPunched
        ? `Archive mein OBD (${e.obdNoDisplay || 'Punched'}) billed hai.`
        : 'Demand planned hai par abhi SAP OBD punch / VL06O match nahi hua.',
      suggestedAction: e.isHold
        ? 'Daily Summary mein truck assign karein'
        : archPlantMismatch
        ? `Sync Plant (${e.plannedPlantCode} → ${e.sapPlantCode})`
        : e.isPunched
        ? 'All clear'
        : 'SAP Punch / VL06O Reconciler run karein',
    });
  }

  // Sort recoItems: discrepancies first, then date desc, then plannedQty desc
  recoItems.sort((a, b) => {
    if (a.isDiscrepancy !== b.isDiscrepancy) return a.isDiscrepancy ? -1 : 1;
    const dc = b.dateIso.localeCompare(a.dateIso);
    if (dc !== 0) return dc;
    return Math.max(b.plannedQty, b.actualBilledQty) - Math.max(a.plannedQty, a.actualBilledQty);
  });

  const discrepancyCount = recoItems.filter((i) => i.isDiscrepancy).length;
  const unsyncedPlantShiftCount = recoItems.filter((i) => Boolean(i.plantMismatch)).length;
  const vl06oTotalSapBags =
    vl06oExactMatchedBags +
    vl06oAtpSplitBags +
    (sapRecoSnapshot?.result.mismatches.reduce((s, m) => s + (Number(m.sapBilledQty) || 0), 0) || 0) +
    vl06oExtraUnplannedSapBags;

  const full360Reco: Full360RecoSummary = {
    hasVl06oSnapshot: Boolean(sapRecoSnapshot),
    vl06oFileName: sapRecoSnapshot?.fileName || '',
    vl06oDateIso: sapRecoSnapshot?.recoDateIso || '',
    vl06oPlantOverride: sapPlantOverride || undefined,
    totalPendingLines: filteredPendingDimOnly.length,
    totalPendingBags,
    totalPlannedFromPendingBags,
    totalRemainingOpenBags,
    totalOverPlannedBags,
    totalCreditBlockedBags,
    totalArchiveLines: filteredArchive.length,
    totalArchivePlannedBags: totalPlannedBags,
    totalArchivePlannedMt: Math.round(totalPlannedMt * 100) / 100,
    punchedArchiveBags,
    unpunchedActiveBags,
    holdCarryForwardBags,
    holdDemandsCount: holdDemandIds.size,
    vl06oTotalSapBags: vl06oTotalSapBags > 0 ? vl06oTotalSapBags : totalBilledBags,
    vl06oExactMatchedBags,
    vl06oAtpSplitBags,
    vl06oShortBags,
    vl06oOverBags,
    vl06oUnbilledInTruckBags,
    vl06oNoSapMatchTruckBags,
    vl06oExtraUnplannedSapBags,
    vl06oVehicleMismatchCount,
    vl06oKeepDemandNoteCount,
    unsyncedPlantShiftCount,
    discrepancyCount,
    isZeroError: discrepancyCount === 0,
    items: recoItems,
  };

  const cutOrGapBags = Math.max(0, totalPlannedBags - totalBilledBags);

  return {
    filterOptions: {
      availableDates: Array.from(dateSet).sort((a, b) => b.localeCompare(a)),
      availableMonths: Array.from(monthSet).sort((a, b) => b.localeCompare(a)),
      plants: Array.from(plantSet).sort(),
      distChannels: Array.from(distMap.entries())
        .map(([code, label]) => ({ code, label }))
        .sort((a, b) => a.code.localeCompare(b.code)),
      routes: Array.from(routeSet).sort(),
      salesManagers: Array.from(managerSet).sort((a, b) =>
        a === 'Unassigned' ? 1 : b === 'Unassigned' ? -1 : a.localeCompare(b)
      ),
      salesmen: Array.from(salesmanSet).sort((a, b) =>
        a === 'Unassigned' ? 1 : b === 'Unassigned' ? -1 : a.localeCompare(b)
      ),
    },
    totals: {
      demandsCount: totalDemandSet.size,
      vehiclesCount: totalVehicleSet.size,
      partiesCount: totalPartySet.size,
      openPendingPoolBags,
      plannedBags: totalPlannedBags,
      plannedMt: Math.round(totalPlannedMt * 100) / 100,
      billedBags: totalBilledBags,
      billedMt: Math.round(totalBilledMt * 100) / 100,
      remainingOpenBags,
      cutOrGapBags,
      efficiencyPct:
        totalPlannedBags > 0 ? Math.round((totalBilledBags / totalPlannedBags) * 1000) / 10 : 0,
      estimatedValueInr: totalEstValueInr,
      unassignedSalesmanLines,
      unassignedManagerLines,
    },
    dateWise,
    partyDate,
    salesmanWise,
    salesManagerWise,
    channelPlantWise,
    productWise,
    full360Reco,
  };
}
