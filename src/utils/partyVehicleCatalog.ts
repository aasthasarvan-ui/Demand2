import {
  AgencyRule,
  ArchiveRecord,
  CleanedOrderRow,
  DemandLogisticsMeta,
  DispatchChannel,
  PartyRouteMasterEntry,
  VehicleDirectoryEntry,
} from '../types/demand';
import { extractAgency, getDemandMetaEntry } from './demandEngine';

export interface KnownVehicleSuggestion {
  vehicleNo: string;
  transporterName: string;
  driverName: string;
  driverMobile: string;
  defaultCapacityMt: number;
  maxBags: number;
  tripCount: number;
  lastRoute: string;
  fromMaster: boolean;
}

export function buildKnownVehicleSuggestions(
  vehicleDirectory: VehicleDirectoryEntry[],
  archive: ArchiveRecord[]
): KnownVehicleSuggestion[] {
  const map = new Map<string, KnownVehicleSuggestion>();

  for (const entry of vehicleDirectory) {
    const veh = (entry.vehicleNo || '').trim().toUpperCase();
    if (!veh) continue;
    map.set(veh, {
      vehicleNo: veh,
      transporterName: (entry.transporterName || '').trim(),
      driverName: (entry.driverName || '').trim(),
      driverMobile: (entry.driverMobile || '').trim(),
      defaultCapacityMt: Number(entry.defaultCapacityMt) || 0,
      maxBags: Number(entry.maxBags) || 0,
      tripCount: 0,
      lastRoute: '',
      fromMaster: true,
    });
  }

  const tripSets = new Map<string, Set<string>>();
  for (const rec of archive) {
    const veh = (rec.vehicleNo || '').trim().toUpperCase();
    if (!veh) continue;
    let set = tripSets.get(veh);
    if (!set) {
      set = new Set<string>();
      tripSets.set(veh, set);
    }
    if (rec.demandId) set.add(rec.demandId.trim().toUpperCase());

    const prev = map.get(veh);
    if (!prev) {
      map.set(veh, {
        vehicleNo: veh,
        transporterName: '',
        driverName: '',
        driverMobile: '',
        defaultCapacityMt: 0,
        maxBags: 0,
        tripCount: set.size,
        lastRoute: (rec.route || '').trim(),
        fromMaster: false,
      });
    } else {
      prev.tripCount = set.size;
      if (rec.route?.trim()) prev.lastRoute = rec.route.trim();
    }
  }

  return Array.from(map.values()).sort((a, b) => {
    if (a.fromMaster !== b.fromMaster) return a.fromMaster ? -1 : 1;
    if (b.tripCount !== a.tripCount) return b.tripCount - a.tripCount;
    return a.vehicleNo.localeCompare(b.vehicleNo);
  });
}

export interface KnownPartySuggestion {
  key: string;
  insertToken: string;
  agNo: string;
  drCode: string;
  posCode: string;
  partyName: string;
  route: string;
  channel: DispatchChannel;
  defaultVehicleNo: string;
  latestSalesOrder: string;
  pendingQty: number;
  inPending: boolean;
  creditBlocked: boolean;
  overdueDays: number;
  fromMaster?: boolean;
}

export function buildKnownPartySuggestions(
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[],
  partyRouteMaster: PartyRouteMasterEntry[] = []
): KnownPartySuggestion[] {
  const map = new Map<string, KnownPartySuggestion>();

  // 1. Master Sheet entries first (user-curated DR Code / Agency / Route / Default Truck)
  for (const m of partyRouteMaster) {
    const dr = (m.drCode || '').trim().toUpperCase();
    const ag = (m.agNo || '').trim().toUpperCase();
    const pos = (m.posCode || '').trim().toUpperCase();
    const party = (m.partyName || '').trim();
    const rt = (m.route || '').trim().toUpperCase();
    const insertToken = ag || pos || dr;
    if (!insertToken && !party) continue;

    const k = `${dr || '-'}||${ag || '-'}||${pos || '-'}||${party.toUpperCase()}`;
    map.set(k, {
      key: k,
      insertToken: insertToken || dr || party,
      agNo: ag,
      drCode: dr,
      posCode: pos,
      partyName: party || (ag ? `Agency ${ag}` : dr),
      route: rt,
      channel: m.defaultChannel || (pos ? 'POS' : 'STANDARD'),
      defaultVehicleNo: (m.defaultVehicleNo || '').trim().toUpperCase(),
      latestSalesOrder: '',
      pendingQty: 0,
      inPending: false,
      creditBlocked: m.status === 'HOLD',
      overdueDays: 0,
      fromMaster: true,
    });
  }

  for (const row of cleanedData) {
    const dr = (row.drCode || '').trim().toUpperCase();
    const ag = extractAgency(row.agency, row.partyName);
    const pos = (row.posCode || '').trim().toUpperCase();
    const party = (row.partyName || '').trim();
    const so = (row.salesOrder || '').trim().toUpperCase();
    const rt = (row.route || '').trim();
    const open = Math.max(0, Number(row.openQuantity) || 0);
    const insertToken = ag || pos || dr || so;
    if (!insertToken && !party) continue;

    const k = `${dr || '-'}||${ag || '-'}||${pos || '-'}||${party.toUpperCase()}`;
    const hasCredit = Boolean(row.creditBlock?.trim()) || (Number(row.overdueDays) || 0) > 0;
    const prev = map.get(k);
    if (!prev) {
      map.set(k, {
        key: k,
        insertToken: insertToken || dr || party,
        agNo: ag,
        drCode: dr,
        posCode: pos,
        partyName: party || (ag ? `Agency ${ag}` : dr),
        route: rt,
        channel: row.channel || (pos ? 'POS' : 'STANDARD'),
        defaultVehicleNo: '',
        latestSalesOrder: so,
        pendingQty: open,
        inPending: open > 0,
        creditBlocked: hasCredit,
        overdueDays: Number(row.overdueDays) || 0,
      });
    } else {
      prev.pendingQty += open;
      if (open > 0) prev.inPending = true;
      if (!prev.route && rt) prev.route = rt;
      if (!prev.latestSalesOrder && so) prev.latestSalesOrder = so;
      if (hasCredit) {
        prev.creditBlocked = true;
        prev.overdueDays = Math.max(prev.overdueDays, Number(row.overdueDays) || 0);
      }
    }
  }

  for (let i = archive.length - 1; i >= 0; i--) {
    const rec = archive[i];
    const dr = (rec.drCode || '').trim().toUpperCase();
    const ag = extractAgency(rec.agNo, rec.partyName);
    const pos = (rec.posCode || '').trim().toUpperCase();
    const party = (rec.partyName || '').trim();
    const so = (rec.salesOrder || '').trim().toUpperCase();
    const rt = (rec.route || '').trim();
    const veh = (rec.vehicleNo || '').trim().toUpperCase();
    const insertToken = ag || pos || dr || so;
    if (!insertToken && !party) continue;

    const k = `${dr || '-'}||${ag || '-'}||${pos || '-'}||${party.toUpperCase()}`;
    const prev = map.get(k);
    if (!prev) {
      map.set(k, {
        key: k,
        insertToken: insertToken || dr || party,
        agNo: ag,
        drCode: dr,
        posCode: pos,
        partyName: party || (ag ? `Agency ${ag}` : dr),
        route: rt,
        channel: rec.channel || (pos ? 'POS' : 'STANDARD'),
        defaultVehicleNo: veh,
        latestSalesOrder: so,
        pendingQty: 0,
        inPending: false,
        creditBlocked: false,
        overdueDays: 0,
      });
    } else {
      if (!prev.defaultVehicleNo && veh) prev.defaultVehicleNo = veh;
      if (!prev.latestSalesOrder && so) prev.latestSalesOrder = so;
      if (!prev.route && rt) prev.route = rt;
    }
  }

  return Array.from(map.values()).sort((a, b) => {
    if (a.inPending !== b.inPending) return a.inPending ? -1 : 1;
    if (Boolean(a.fromMaster) !== Boolean(b.fromMaster)) return a.fromMaster ? -1 : 1;
    if (b.pendingQty !== a.pendingQty) return b.pendingQty - a.pendingQty;
    const aNum = Number(a.agNo) || Number.MAX_SAFE_INTEGER;
    const bNum = Number(b.agNo) || Number.MAX_SAFE_INTEGER;
    if (aNum !== bNum) return aNum - bNum;
    return a.partyName.localeCompare(b.partyName);
  });
}

export function buildSyncedPartyMasterEntries(
  existing: PartyRouteMasterEntry[],
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[],
  agencyRules: Record<string, AgencyRule> = {}
): { entries: PartyRouteMasterEntry[]; addedCount: number; updatedCount: number } {
  const nowIso = new Date().toISOString();
  const byKey = new Map<string, PartyRouteMasterEntry>();
  const makeKey = (drCode: string, agNo: string, partyName: string) => {
    const dr = drCode.trim().toUpperCase();
    if (dr) return `DR:${dr}`;
    const ag = agNo.trim().toUpperCase();
    if (ag) return `AG:${ag}`;
    return `PN:${partyName.trim().toUpperCase()}`;
  };

  existing.forEach((item) => {
    const k = makeKey(item.drCode, item.agNo, item.partyName);
    byKey.set(k, { ...item });
  });

  let addedCount = 0;
  let updatedCount = 0;

  const upsert = (cand: {
    drCode: string;
    agNo: string;
    partyName: string;
    route: string;
    channel: DispatchChannel;
    posCode: string;
    vehicleNo?: string;
    creditNote?: string;
    salesman?: string;
    salesManager?: string;
  }) => {
    const dr = cand.drCode.trim().toUpperCase();
    const ag = cand.agNo.trim().toUpperCase();
    const party = cand.partyName.trim();
    if (!dr && !ag && !party) return;

    const ruleKey = dr || ag;
    const rule = ruleKey ? agencyRules[ruleKey] : undefined;
    const k = makeKey(dr, ag, party);
    const prev = byKey.get(k);
    const candSalesman = (cand.salesman || '').trim();
    const candManager = (cand.salesManager || '').trim();
    if (!prev) {
      addedCount += 1;
      byKey.set(k, {
        id: `prm_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
        drCode: dr,
        agNo: ag,
        partyName: party || (ag ? `Agency ${ag}` : dr),
        route: cand.route.trim().toUpperCase(),
        defaultChannel: cand.channel || (cand.posCode ? 'POS' : 'STANDARD'),
        posCode: cand.posCode.trim().toUpperCase(),
        defaultVehicleNo: (cand.vehicleNo || '').trim().toUpperCase(),
        status: rule?.status || 'NORMAL',
        creditNote: (rule?.note || cand.creditNote || '').trim(),
        salesman: candSalesman || undefined,
        salesManager: candManager || undefined,
        updatedAt: nowIso,
      });
    } else {
      let changed = false;
      if (!prev.agNo && ag) {
        prev.agNo = ag;
        changed = true;
      }
      if (!prev.drCode && dr) {
        prev.drCode = dr;
        changed = true;
      }
      if (!prev.partyName && party) {
        prev.partyName = party;
        changed = true;
      }
      if (!prev.route && cand.route.trim()) {
        prev.route = cand.route.trim().toUpperCase();
        changed = true;
      }
      if (!prev.posCode && cand.posCode.trim()) {
        prev.posCode = cand.posCode.trim().toUpperCase();
        changed = true;
      }
      if (!prev.defaultVehicleNo && cand.vehicleNo?.trim()) {
        prev.defaultVehicleNo = cand.vehicleNo.trim().toUpperCase();
        changed = true;
      }
      if (!prev.creditNote && (rule?.note || cand.creditNote)) {
        prev.creditNote = (rule?.note || cand.creditNote || '').trim();
        changed = true;
      }
      if (!prev.salesman && candSalesman) {
        prev.salesman = candSalesman;
        changed = true;
      }
      if (!prev.salesManager && candManager) {
        prev.salesManager = candManager;
        changed = true;
      }
      if (changed) {
        prev.updatedAt = nowIso;
        updatedCount += 1;
      }
    }
  };

  cleanedData.forEach((row) => {
    const ag = extractAgency(row.agency, row.partyName);
    const noteParts: string[] = [];
    if (row.creditBlock?.trim()) noteParts.push(row.creditBlock.trim());
    if ((Number(row.overdueDays) || 0) > 0) noteParts.push(`OD ${row.overdueDays}d`);
    upsert({
      drCode: row.drCode || '',
      agNo: ag,
      partyName: row.partyName || '',
      route: row.route || '',
      channel: row.channel || (row.posCode ? 'POS' : 'STANDARD'),
      posCode: row.posCode || '',
      creditNote: noteParts.join(' · '),
      salesman: row.salesman,
      salesManager: row.salesManager,
    });
  });

  archive.forEach((rec) => {
    const ag = extractAgency(rec.agNo, rec.partyName);
    upsert({
      drCode: rec.drCode || '',
      agNo: ag,
      partyName: rec.partyName || '',
      route: rec.route || '',
      channel: rec.channel || (rec.posCode ? 'POS' : 'STANDARD'),
      posCode: rec.posCode || '',
      vehicleNo: rec.vehicleNo || '',
      salesman: rec.salesman,
      salesManager: rec.salesManager,
    });
  });

  const entries = Array.from(byKey.values()).sort((a, b) => {
    const rCmp = (a.route || 'ZZZ').localeCompare(b.route || 'ZZZ');
    if (rCmp !== 0) return rCmp;
    const aNum = Number(a.agNo) || Number.MAX_SAFE_INTEGER;
    const bNum = Number(b.agNo) || Number.MAX_SAFE_INTEGER;
    if (aNum !== bNum) return aNum - bNum;
    return a.partyName.localeCompare(b.partyName);
  });

  return { entries, addedCount, updatedCount };
}

export function buildSyncedVehicleDirectoryEntries(
  existing: VehicleDirectoryEntry[],
  archive: ArchiveRecord[],
  demandMeta: Record<string, DemandLogisticsMeta> = {}
): { entries: VehicleDirectoryEntry[]; addedCount: number; updatedCount: number } {
  const byVeh = new Map<string, VehicleDirectoryEntry>();
  existing.forEach((v) => {
    const vn = (v.vehicleNo || '').trim().toUpperCase();
    if (vn) byVeh.set(vn, { ...v, vehicleNo: vn });
  });

  let addedCount = 0;
  let updatedCount = 0;

  for (const rec of archive) {
    const vn = (rec.vehicleNo || '').trim().toUpperCase();
    if (!vn) continue;
    const meta = getDemandMetaEntry(demandMeta, rec.demandId);
    const prev = byVeh.get(vn);
    if (!prev) {
      addedCount += 1;
      byVeh.set(vn, {
        id: `vd_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
        vehicleNo: vn,
        transporterName: (meta?.transporterName || '').trim(),
        driverName: (meta?.driverName || '').trim(),
        driverMobile: (meta?.driverMobile || '').trim(),
        defaultCapacityMt: Number(meta?.truckCapacityMt) || 0,
        maxBags: Number(meta?.maxBags) || 0,
        freightRate: Number(meta?.freightAmount) || 0,
        freightMode: 'FIXED',
      });
    } else if (meta) {
      let changed = false;
      if (!prev.transporterName && meta.transporterName?.trim()) {
        prev.transporterName = meta.transporterName.trim();
        changed = true;
      }
      if (!prev.driverName && meta.driverName?.trim()) {
        prev.driverName = meta.driverName.trim();
        changed = true;
      }
      if (!prev.driverMobile && meta.driverMobile?.trim()) {
        prev.driverMobile = meta.driverMobile.trim();
        changed = true;
      }
      if (!prev.defaultCapacityMt && (meta.truckCapacityMt || 0) > 0) {
        prev.defaultCapacityMt = meta.truckCapacityMt || 0;
        changed = true;
      }
      if (!prev.maxBags && (meta.maxBags || 0) > 0) {
        prev.maxBags = meta.maxBags || 0;
        changed = true;
      }
      if (changed) updatedCount += 1;
    }
  }

  return {
    entries: Array.from(byVeh.values()).sort((a, b) => a.vehicleNo.localeCompare(b.vehicleNo)),
    addedCount,
    updatedCount,
  };
}

export function filterVehicleSuggestions(
  all: KnownVehicleSuggestion[],
  query: string,
  limit = 8
): KnownVehicleSuggestion[] {
  const q = query.trim().toUpperCase().replace(/\s+/g, '');
  if (!q) return all.slice(0, limit);
  const scored = all
    .map((v) => {
      const vn = v.vehicleNo.toUpperCase();
      const drv = v.driverName.toUpperCase();
      const tpt = v.transporterName.toUpperCase();
      if (vn === q) return { v, score: 100 };
      if (vn.startsWith(q)) return { v, score: 80 };
      if (vn.endsWith(q)) return { v, score: 70 };
      if (vn.includes(q)) return { v, score: 60 };
      if (drv.includes(q) || tpt.includes(q)) return { v, score: 40 };
      return { v, score: 0 };
    })
    .filter((x) => x.score > 0 && x.v.vehicleNo !== q);
  scored.sort((a, b) => b.score - a.score || b.v.tripCount - a.v.tripCount);
  return scored.slice(0, limit).map((x) => x.v);
}

export function filterPartySuggestions(
  all: KnownPartySuggestion[],
  query: string,
  limit = 8,
  shortNameAliases?: { parties?: Record<string, string> }
): KnownPartySuggestion[] {
  const q = query.trim().toUpperCase();
  if (!q) return all.slice(0, limit);
  const qNoDash = q.replace(/[\s-]+/g, '');
  const partyAliasMap = shortNameAliases?.parties || {};
  const scored = all
    .map((p) => {
      const ag = String(p.agNo || '').toUpperCase();
      const dr = String(p.drCode || '').toUpperCase();
      const pos = String(p.posCode || '').toUpperCase();
      const name = String(p.partyName || '').toUpperCase();
      const so = String(p.latestSalesOrder || '').toUpperCase();
      const nick = ((dr && partyAliasMap[dr]) || (ag && partyAliasMap[ag]) || '')
        .trim()
        .toUpperCase()
        .replace(/\s+/g, '');
      let score = 0;
      if (ag === q || dr === q || pos === q || so === q) score = 100;
      else if (nick && nick === qNoDash) score = 95;
      else if (nick && nick.startsWith(qNoDash)) score = 85;
      else if (ag.startsWith(q) || dr.startsWith(q) || pos.startsWith(qNoDash)) score = 80;
      else if (dr.includes(q) || ag.includes(q) || pos.includes(qNoDash) || so.includes(q)) score = 65;
      else if (nick && nick.includes(qNoDash)) score = 60;
      else if (name.includes(q)) score = 50;
      if (score > 0 && p.inPending) score += 15;
      return { p, score };
    })
    .filter((x) => x.score > 0);
  scored.sort((a, b) => b.score - a.score || b.p.pendingQty - a.p.pendingQty);
  return scored.slice(0, limit).map((x) => x.p);
}
