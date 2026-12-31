import React, { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Check,
  Database,
  Download,
  Pencil,
  Plus,
  RefreshCw,
  Search,
  ShieldAlert,
  Tag,
  Trash2,
  Truck,
  Upload,
  Users,
  X,
} from 'lucide-react';
import {
  AgencyRule,
  AgencyRuleStatus,
  ArchiveRecord,
  CleanedOrderRow,
  DemandLogisticsMeta,
  DispatchChannel,
  PartyRouteMasterEntry,
  RouteFreightRateCard,
  ShortNameAliases,
  VehicleDirectoryEntry,
  VehicleWarningEntry,
} from '../types/demand';
import {
  buildSyncedPartyMasterEntries,
  buildSyncedVehicleDirectoryEntries,
} from '../utils/partyVehicleCatalog';
import {
  getVehicleWarning,
  normalizeVehicleWarningKey,
} from '../utils/dispatchExtras';
import { exportMasterSheetExcel, parseMasterSheetImportFile } from '../utils/excelIO';
import { CopyableValue } from './CopyableValue';
import { getSpreadsheetFileAccept } from '../utils/watchFolderSync';

interface MasterSheetViewProps {
  vehicleDirectory: VehicleDirectoryEntry[];
  partyRouteMaster: PartyRouteMasterEntry[];
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  agencyRules: Record<string, AgencyRule>;
  demandMeta: Record<string, DemandLogisticsMeta>;
  shortNameAliases?: ShortNameAliases;
  vehicleWarnings?: Record<string, VehicleWarningEntry>;
  routeRateCards?: RouteFreightRateCard[];
  onSaveShortNameAliases?: (next: ShortNameAliases) => void;
  onAutoGenerateAliases?: (scope: 'missing' | 'all' | 'materials_all' | 'parties_all') => void;
  onDeleteShortNameAlias?: (kind: 'materials' | 'parties', key: string) => void;
  onSaveVehicleWarnings?: (next: Record<string, VehicleWarningEntry>) => void;
  onSaveRouteRateCards?: (cards: RouteFreightRateCard[]) => void;
  onSaveVehicleDirectory: (entries: VehicleDirectoryEntry[]) => void;
  onSavePartyRouteMaster: (entries: PartyRouteMasterEntry[]) => void;
  onQueuePartyInQuickInput?: (tokens: string, vehicleNo?: string) => void;
  onToast?: (
    tone: 'success' | 'info' | 'warning' | 'error',
    title: string,
    message: string
  ) => void;
}

export const MasterSheetView: React.FC<MasterSheetViewProps> = React.memo(({
  vehicleDirectory,
  partyRouteMaster,
  cleanedData,
  archive,
  agencyRules,
  demandMeta,
  shortNameAliases = { materials: {}, parties: {} },
  vehicleWarnings = {},
  routeRateCards = [],
  onSaveShortNameAliases,
  onAutoGenerateAliases,
  onDeleteShortNameAlias,
  onSaveVehicleWarnings,
  onSaveRouteRateCards,
  onSaveVehicleDirectory,
  onSavePartyRouteMaster,
  onQueuePartyInQuickInput,
  onToast,
}) => {
  const [subTab, setSubTab] = useState<'vehicles' | 'parties' | 'aliases' | 'rate_cards'>('parties');
  const [search, setSearch] = useState('');
  const [routeFilter, setRouteFilter] = useState('ALL');
  const importRef = useRef<HTMLInputElement | null>(null);

  // Alias & Vehicle Warning form states
  const [aliasMatCode, setAliasMatCode] = useState('');
  const [aliasMatShort, setAliasMatShort] = useState('');
  const [aliasPartyKey, setAliasPartyKey] = useState('');
  const [aliasPartyShort, setAliasPartyShort] = useState('');
  const [vehWarnLevel, setVehWarnLevel] = useState<'' | 'WARN' | 'HOLD'>('');
  const [vehWarnNote, setVehWarnNote] = useState('');

  // Vehicle form state
  const [editVehId, setEditVehId] = useState<string | null>(null);
  const [vehNo, setVehNo] = useState('');
  const [vehTransporter, setVehTransporter] = useState('');
  const [vehDriver, setVehDriver] = useState('');
  const [vehMobile, setVehMobile] = useState('');
  const [vehCapMt, setVehCapMt] = useState('');
  const [vehMaxBags, setVehMaxBags] = useState('');
  const [vehFreightMode, setVehFreightMode] = useState<'FIXED' | 'PER_MT' | 'PER_BAG'>('FIXED');
  const [vehFreightRate, setVehFreightRate] = useState('');
  const [vehBlacklisted, setVehBlacklisted] = useState(false);
  const [vehHoldReason, setVehHoldReason] = useState('');
  const [vehRcExp, setVehRcExp] = useState('');
  const [vehInsExp, setVehInsExp] = useState('');
  const [vehFitExp, setVehFitExp] = useState('');
  const [vehPermitExp, setVehPermitExp] = useState('');
  const [vehDlExp, setVehDlExp] = useState('');

  // Route Freight Rate Card form state
  const [editRateId, setEditRateId] = useState<string | null>(null);
  const [rcRoute, setRcRoute] = useState('');
  const [rcMode, setRcMode] = useState<'PER_MT' | 'PER_BAG' | 'FIXED'>('PER_BAG');
  const [rcRate, setRcRate] = useState('');
  const [rcTolPct, setRcTolPct] = useState('5');
  const [rcCapMt, setRcCapMt] = useState('');
  const [rcTransporter, setRcTransporter] = useState('');
  const [rcNotes, setRcNotes] = useState('');

  // Party / DR / AG / Route form state
  const [editPartyId, setEditPartyId] = useState<string | null>(null);
  const [pDrCode, setPDrCode] = useState('');
  const [pAgNo, setPAgNo] = useState('');
  const [pName, setPName] = useState('');
  const [pRoute, setPRoute] = useState('');
  const [pChannel, setPChannel] = useState<DispatchChannel>('STANDARD');
  const [pPosCode, setPPosCode] = useState('');
  const [pDefaultVeh, setPDefaultVeh] = useState('');
  const [pStatus, setPStatus] = useState<AgencyRuleStatus>('NORMAL');
  const [pSalesman, setPSalesman] = useState('');
  const [pSalesManager, setPSalesManager] = useState('');
  const [pCreditNote, setPCreditNote] = useState('');

  const allRoutes = useMemo(() => {
    const s = new Set<string>();
    partyRouteMaster.forEach((p) => {
      if (p.route?.trim()) s.add(p.route.trim().toUpperCase());
    });
    return Array.from(s).sort();
  }, [partyRouteMaster]);

  const filteredVehicles = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return vehicleDirectory;
    return vehicleDirectory.filter(
      (v) =>
        v.vehicleNo.toLowerCase().includes(q) ||
        v.transporterName.toLowerCase().includes(q) ||
        v.driverName.toLowerCase().includes(q) ||
        v.driverMobile.toLowerCase().includes(q)
    );
  }, [vehicleDirectory, search]);

  const filteredParties = useMemo(() => {
    const q = search.trim().toLowerCase();
    return partyRouteMaster.filter((p) => {
      if (routeFilter !== 'ALL' && (p.route || '').toUpperCase() !== routeFilter) return false;
      if (!q) return true;
      return (
        p.drCode.toLowerCase().includes(q) ||
        p.agNo.toLowerCase().includes(q) ||
        p.partyName.toLowerCase().includes(q) ||
        p.route.toLowerCase().includes(q) ||
        p.posCode.toLowerCase().includes(q) ||
        p.defaultVehicleNo.toLowerCase().includes(q) ||
        (p.salesman || '').toLowerCase().includes(q) ||
        (p.salesManager || '').toLowerCase().includes(q) ||
        p.creditNote.toLowerCase().includes(q)
      );
    });
  }, [partyRouteMaster, routeFilter, search]);

  const resetVehicleForm = () => {
    setEditVehId(null);
    setVehNo('');
    setVehTransporter('');
    setVehDriver('');
    setVehMobile('');
    setVehCapMt('');
    setVehMaxBags('');
    setVehFreightMode('FIXED');
    setVehFreightRate('');
    setVehWarnLevel('');
    setVehWarnNote('');
    setVehBlacklisted(false);
    setVehHoldReason('');
    setVehRcExp('');
    setVehInsExp('');
    setVehFitExp('');
    setVehPermitExp('');
    setVehDlExp('');
  };

  const resetPartyForm = () => {
    setEditPartyId(null);
    setPDrCode('');
    setPAgNo('');
    setPName('');
    setPRoute('');
    setPChannel('STANDARD');
    setPPosCode('');
    setPDefaultVeh('');
    setPStatus('NORMAL');
    setPSalesman('');
    setPSalesManager('');
    setPCreditNote('');
  };

  const knownMaterials = useMemo(() => {
    const map = new Map<string, string>();
    for (const r of cleanedData) {
      const mc = (r.productCode || '').trim().toUpperCase();
      if (mc && !map.has(mc)) map.set(mc, r.productDescription || '');
    }
    for (const r of archive) {
      const mc = (r.materialCode || '').trim().toUpperCase();
      if (mc && !map.has(mc)) map.set(mc, r.productDescription || '');
    }
    return Array.from(map.entries())
      .map(([materialCode, description]) => ({ materialCode, description }))
      .sort((a, b) => a.materialCode.localeCompare(b.materialCode));
  }, [cleanedData, archive]);

  const knownMaterialDescMap = useMemo(() => {
    const m = new Map<string, string>();
    for (const item of knownMaterials) m.set(item.materialCode, item.description);
    return m;
  }, [knownMaterials]);

  const knownPartyInfoMap = useMemo(() => {
    const m = new Map<string, { partyName: string; route: string; agNo: string }>();
    const upsert = (dr?: string, ag?: string, name?: string, route?: string) => {
      const k1 = (dr || '').trim().toUpperCase();
      const k2 = (ag || '').trim().toUpperCase();
      const payload = {
        partyName: String(name || '').trim(),
        route: String(route || '').trim(),
        agNo: k2,
      };
      if (k1 && (!m.has(k1) || (!m.get(k1)!.partyName && payload.partyName))) m.set(k1, payload);
      if (k2 && (!m.has(k2) || (!m.get(k2)!.partyName && payload.partyName))) m.set(k2, payload);
    };
    for (const p of partyRouteMaster) upsert(p.drCode, p.agNo, p.partyName, p.route);
    for (const r of cleanedData) upsert(r.drCode, r.agency, r.partyName, r.route);
    for (const r of archive) upsert(r.drCode, r.agNo, r.partyName, r.route);
    return m;
  }, [partyRouteMaster, cleanedData, archive]);

  const handleSaveVehicle = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanVeh = vehNo.trim().toUpperCase().replace(/\s+/g, '');
    if (!cleanVeh) return;
    const entry: VehicleDirectoryEntry = {
      id: editVehId || `vd_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      vehicleNo: cleanVeh,
      transporterName: vehTransporter.trim(),
      driverName: vehDriver.trim(),
      driverMobile: vehMobile.trim(),
      defaultCapacityMt: Math.max(0, Number(vehCapMt) || 0),
      maxBags: Math.max(0, Number(vehMaxBags) || 0),
      freightMode: vehFreightMode,
      freightRate: Math.max(0, Number(vehFreightRate) || 0),
      isBlacklisted: vehBlacklisted,
      holdReason: vehBlacklisted ? vehHoldReason.trim() || 'Blacklisted / Held' : undefined,
      rcExpiryIso: vehRcExp || undefined,
      insuranceExpiryIso: vehInsExp || undefined,
      fitnessExpiryIso: vehFitExp || undefined,
      permitExpiryIso: vehPermitExp || undefined,
      driverLicenseExpiryIso: vehDlExp || undefined,
    };
    const withoutDup = vehicleDirectory.filter(
      (v) => v.id !== editVehId && v.vehicleNo.toUpperCase() !== cleanVeh
    );
    onSaveVehicleDirectory(
      [entry, ...withoutDup].sort((a, b) => a.vehicleNo.localeCompare(b.vehicleNo))
    );
    if (onSaveVehicleWarnings) {
      const wKey = normalizeVehicleWarningKey(cleanVeh);
      const nextWarnings = { ...vehicleWarnings };
      if (vehWarnLevel) {
        nextWarnings[wKey] = {
          vehicleNo: cleanVeh,
          level: vehWarnLevel,
          note: vehWarnNote.trim() || (vehWarnLevel === 'HOLD' ? 'Hold / Blocked' : 'Driver Warning'),
          updatedAtIso: new Date().toISOString(),
        };
      } else {
        delete nextWarnings[wKey];
      }
      onSaveVehicleWarnings(nextWarnings);
    }
    onToast?.('success', 'Vehicle Master Saved', `${cleanVeh} saved in Vehicle Master.`);
    resetVehicleForm();
  };

  const handleSaveParty = (e: React.FormEvent) => {
    e.preventDefault();
    const dr = pDrCode.trim().toUpperCase();
    const ag = pAgNo.trim().toUpperCase();
    const name = pName.trim();
    if (!dr && !ag && !name) return;
    const entry: PartyRouteMasterEntry = {
      id: editPartyId || `prm_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      drCode: dr,
      agNo: ag,
      partyName: name || (ag ? `Agency ${ag}` : dr),
      route: pRoute.trim().toUpperCase(),
      defaultChannel: pChannel,
      posCode: pChannel === 'POS' ? pPosCode.trim().toUpperCase() : '',
      defaultVehicleNo: pDefaultVeh.trim().toUpperCase().replace(/\s+/g, ''),
      status: pStatus,
      creditNote: pCreditNote.trim(),
      salesman: pSalesman.trim() || undefined,
      salesManager: pSalesManager.trim() || undefined,
      updatedAt: new Date().toISOString(),
    };
    const withoutPrev = partyRouteMaster.filter((p) => {
      if (editPartyId && p.id === editPartyId) return false;
      if (dr && p.drCode.toUpperCase() === dr) return false;
      if (!dr && ag && p.agNo.toUpperCase() === ag) return false;
      return true;
    });
    onSavePartyRouteMaster([entry, ...withoutPrev]);
    onToast?.(
      'success',
      'DR / Agency / Route Saved',
      `${entry.agNo ? `AG ${entry.agNo} · ` : ''}${entry.drCode || entry.partyName} saved in Master Sheet.`
    );
    resetPartyForm();
  };

  const handleSyncBothFromData = () => {
    const partySync = buildSyncedPartyMasterEntries(
      partyRouteMaster,
      cleanedData,
      archive,
      agencyRules
    );
    const vehSync = buildSyncedVehicleDirectoryEntries(vehicleDirectory, archive, demandMeta);
    onSavePartyRouteMaster(partySync.entries);
    onSaveVehicleDirectory(vehSync.entries);
    onToast?.(
      'success',
      'Master Sheet Synced from Pending & Archive',
      `Parties: +${partySync.addedCount} added / ${partySync.updatedCount} enriched · Vehicles: +${vehSync.addedCount} added / ${vehSync.updatedCount} enriched.`
    );
  };

  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const parsed = await parseMasterSheetImportFile(file);
      let nextVeh = vehicleDirectory;
      let nextParties = partyRouteMaster;
      if (parsed.vehicles.length > 0) {
        const byVeh = new Map<string, VehicleDirectoryEntry>();
        vehicleDirectory.forEach((v) => byVeh.set(v.vehicleNo.toUpperCase(), v));
        parsed.vehicles.forEach((v) => byVeh.set(v.vehicleNo.toUpperCase(), v));
        nextVeh = Array.from(byVeh.values()).sort((a, b) =>
          a.vehicleNo.localeCompare(b.vehicleNo)
        );
        onSaveVehicleDirectory(nextVeh);
      }
      if (parsed.parties.length > 0) {
        const byKey = new Map<string, PartyRouteMasterEntry>();
        const keyOf = (p: PartyRouteMasterEntry) =>
          p.drCode ? `DR:${p.drCode.toUpperCase()}` : p.agNo ? `AG:${p.agNo.toUpperCase()}` : `PN:${p.partyName.toUpperCase()}`;
        partyRouteMaster.forEach((p) => byKey.set(keyOf(p), p));
        parsed.parties.forEach((p) => byKey.set(keyOf(p), p));
        nextParties = Array.from(byKey.values());
        onSavePartyRouteMaster(nextParties);
      }
      onToast?.(
        'success',
        'Master Sheet Imported (.xlsx)',
        `Imported ${parsed.vehicles.length} vehicle(s) & ${parsed.parties.length} DR/Agency/Route record(s).`
      );
    } catch (err) {
      onToast?.(
        'error',
        'Master Import Failed',
        err instanceof Error ? err.message : 'Unable to import Master Sheet Excel.'
      );
    }
  };

  return (
    <div className="space-y-4">
      <input
        ref={importRef}
        type="file"
        accept={getSpreadsheetFileAccept()}
        onChange={handleImportFile}
        className="hidden"
      />

      {/* Top Master Header Bar */}
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3.5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2.5">
          <div className="w-9 h-9 rounded-lg bg-indigo-700 text-white flex items-center justify-center shrink-0">
            <Database className="w-4 h-4" />
          </div>
          <div>
            <h1 className="text-base font-semibold text-slate-900">
              Master Sheet — Vehicle Master &amp; DR Code / Agency / Route Directory
            </h1>
            <p className="text-xs text-slate-500">
              Ek baar save karein — Quick Input, Manual Entry aur Line Edit mein Gaadi No, DR Code, AG No, Party Name &amp; Route auto-populate honge.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={handleSyncBothFromData}
            title="Auto-import all Vehicles, DR Codes, Agencies & Routes from Pending Orders & Demand Archive"
            className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 hover:bg-indigo-100 border border-indigo-300 rounded-md transition-colors whitespace-nowrap"
          >
            <RefreshCw className="w-3.5 h-3.5" />
            Sync from Pending &amp; Archive
          </button>
          <button
            type="button"
            onClick={() => importRef.current?.click()}
            className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
          >
            <Upload className="w-3.5 h-3.5" />
            Import .xlsx
          </button>
          <button
            type="button"
            onClick={() => {
              void exportMasterSheetExcel(vehicleDirectory, partyRouteMaster);
              onToast?.(
                'success',
                'Master Sheet Exported',
                `Exported ${vehicleDirectory.length} vehicles & ${partyRouteMaster.length} DR/Agency records.`
              );
            }}
            title="Export Master Sheet (.xlsx) [Ctrl+Alt+E]"
            className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            Export Master .xlsx
            <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num bg-indigo-800 border border-indigo-400/50 rounded">
              Ctrl+Alt+E
            </kbd>
          </button>
        </div>
      </div>

      {/* Sub-Tabs & Filter Bar */}
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-1.5 p-1 bg-slate-100 rounded-md">
          <button
            type="button"
            onClick={() => setSubTab('parties')}
            className={`gd-subtab-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded transition-colors ${
              subTab === 'parties'
                ? 'bg-white text-indigo-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <Users className="w-3.5 h-3.5" />
            DR Code / Agency / Route Master ({partyRouteMaster.length})
          </button>
          <button
            type="button"
            onClick={() => setSubTab('vehicles')}
            className={`gd-subtab-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded transition-colors ${
              subTab === 'vehicles'
                ? 'bg-white text-indigo-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <Truck className="w-3.5 h-3.5" />
            Vehicle Master ({vehicleDirectory.length})
          </button>
          <button
            type="button"
            onClick={() => setSubTab('aliases')}
            className={`gd-subtab-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded transition-colors ${
              subTab === 'aliases'
                ? 'bg-white text-indigo-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <Tag className="w-3.5 h-3.5" />
            Short Names / Nicknames (
            {Object.keys(shortNameAliases.materials || {}).length +
              Object.keys(shortNameAliases.parties || {}).length}
            )
          </button>
          <button
            type="button"
            onClick={() => setSubTab('rate_cards')}
            className={`gd-subtab-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded transition-colors ${
              subTab === 'rate_cards'
                ? 'bg-white text-indigo-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <Database className="w-3.5 h-3.5" />
            Route Rate Cards ({routeRateCards.length})
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {subTab === 'parties' && allRoutes.length > 0 && (
            <select
              aria-label="Filter master parties by route"
              value={routeFilter}
              onChange={(e) => setRouteFilter(e.target.value)}
              className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-700"
            >
              <option value="ALL">All Routes ({allRoutes.length})</option>
              {allRoutes.map((r) => (
                <option key={r} value={r}>
                  Route {r}
                </option>
              ))}
            </select>
          )}
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder={
                subTab === 'parties'
                  ? 'Search DR, AG No, Party, Route, Gaadi...'
                  : subTab === 'aliases'
                  ? 'Search Short Code, Material, DR...'
                  : 'Search Gaadi No, Transporter, Driver...'
              }
              className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md w-64 focus:outline-none focus:ring-2 focus:ring-indigo-600"
            />
          </div>
        </div>
      </div>

      {/* SUB-TAB 1: DR CODE / AGENCY / ROUTE MASTER */}
      {subTab === 'parties' && (
        <div className="space-y-4">
          <form
            onSubmit={handleSaveParty}
            className="no-print bg-white border border-slate-200 rounded-lg p-4 space-y-3 text-xs"
          >
            <div className="flex items-center justify-between">
              <div className="font-semibold text-slate-900">
                {editPartyId ? 'Edit DR / Agency / Route Entry' : 'Add New DR Code / Agency / Route Master'}
              </div>
              {editPartyId && (
                <button
                  type="button"
                  onClick={resetPartyForm}
                  className="inline-flex items-center gap-1 text-slate-500 hover:text-slate-900"
                >
                  <X className="w-3.5 h-3.5" />
                  Cancel Edit
                </button>
              )}
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2.5">
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">DR Code</label>
                <input
                  type="text"
                  value={pDrCode}
                  onChange={(e) => setPDrCode(e.target.value.toUpperCase())}
                  placeholder="e.g. DR1045"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num uppercase"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Agency (AG No)</label>
                <input
                  type="text"
                  value={pAgNo}
                  onChange={(e) => setPAgNo(e.target.value.toUpperCase())}
                  placeholder="e.g. 81"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num uppercase"
                />
              </div>
              <div className="lg:col-span-2">
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  Party / Agency / Dealer Name *
                </label>
                <input
                  type="text"
                  value={pName}
                  onChange={(e) => setPName(e.target.value)}
                  placeholder="e.g. Kisan Agro Agency"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Route</label>
                <input
                  type="text"
                  value={pRoute}
                  onChange={(e) => setPRoute(e.target.value.toUpperCase())}
                  placeholder="e.g. R01"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num uppercase"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Channel</label>
                <select
                  value={pChannel}
                  onChange={(e) => setPChannel(e.target.value as DispatchChannel)}
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white"
                >
                  <option value="STANDARD">STANDARD</option>
                  <option value="POS">POS COUNTER</option>
                  <option value="OPEN_MARKET">OPEN MARKET</option>
                  <option value="SELF_PICKUP">SELF PICKUP</option>
                </select>
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">POS Code</label>
                <input
                  type="text"
                  disabled={pChannel !== 'POS'}
                  value={pPosCode}
                  onChange={(e) => setPPosCode(e.target.value.toUpperCase())}
                  placeholder={pChannel === 'POS' ? 'POS-104' : 'Only if POS'}
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num uppercase disabled:bg-slate-100"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Default Gaadi No</label>
                <input
                  type="text"
                  value={pDefaultVeh}
                  onChange={(e) => setPDefaultVeh(e.target.value.toUpperCase())}
                  placeholder="e.g. HR38X1446"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num uppercase"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Priority / Hold</label>
                <select
                  value={pStatus}
                  onChange={(e) => setPStatus(e.target.value as AgencyRuleStatus)}
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white"
                >
                  <option value="NORMAL">NORMAL</option>
                  <option value="PRIORITY">PRIORITY</option>
                  <option value="HOLD">HOLD (Credit/Stop)</option>
                </select>
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Salesman</label>
                <input
                  type="text"
                  value={pSalesman}
                  onChange={(e) => setPSalesman(e.target.value)}
                  placeholder="e.g. Rajesh Kumar"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Sales Manager</label>
                <input
                  type="text"
                  value={pSalesManager}
                  onChange={(e) => setPSalesManager(e.target.value)}
                  placeholder="e.g. Amit Sharma"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded"
                />
              </div>
              <div className="lg:col-span-3 flex items-end gap-2">
                <div className="flex-1">
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">Credit / Route Note</label>
                  <input
                    type="text"
                    value={pCreditNote}
                    onChange={(e) => setPCreditNote(e.target.value)}
                    placeholder="Optional note"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded"
                  />
                </div>
                <button
                  type="submit"
                  className="inline-flex items-center gap-1 px-3 py-1.5 font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded whitespace-nowrap"
                >
                  {editPartyId ? <Check className="w-3.5 h-3.5" /> : <Plus className="w-3.5 h-3.5" />}
                  {editPartyId ? 'Update' : 'Save'}
                </button>
              </div>
            </div>
          </form>

          <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-indigo-900 text-white">
                  <th className="py-2 px-2.5 text-center border-r border-white/15">SR</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">AG No</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">DR Code</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">Party / Dealer Name</th>
                  <th className="py-2 px-2.5 text-center border-r border-white/15">Route</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">Channel / POS</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">Default Truck</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">Salesman</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">Sales Manager</th>
                  <th className="py-2 px-2.5 text-center border-r border-white/15">Status</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">Note</th>
                  <th className="no-print py-2 px-2.5 text-center">Actions</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredParties.length === 0 ? (
                  <tr>
                    <td colSpan={12} className="py-8 text-center text-slate-500">
                      Master sheet khaali hai — upar <strong>&ldquo;Sync from Pending &amp; Archive&rdquo;</strong> dabayein ya naya record add karein.
                    </td>
                  </tr>
                ) : (
                  filteredParties.map((p, idx) => (
                    <tr key={p.id} className="hover:bg-slate-50">
                      <td className="py-1.5 px-2.5 text-center font-mono-num text-slate-500">{idx + 1}</td>
                      <td className="py-1.5 px-2.5 font-mono-num font-bold text-indigo-800 whitespace-nowrap">
                        <CopyableValue value={p.agNo || '—'} label="AG No" />
                      </td>
                      <td className="py-1.5 px-2.5 font-mono-num whitespace-nowrap">
                        <CopyableValue value={p.drCode || '—'} label="DR Code" />
                      </td>
                      <td className="py-1.5 px-2.5 font-medium text-slate-900">{p.partyName}</td>
                      <td className="py-1.5 px-2.5 text-center font-mono-num font-semibold">{p.route || '—'}</td>
                      <td className="py-1.5 px-2.5 text-[11px] whitespace-nowrap">
                        {p.defaultChannel}
                        {p.posCode ? ` (${p.posCode})` : ''}
                      </td>
                      <td className="py-1.5 px-2.5 font-mono-num whitespace-nowrap">
                        {p.defaultVehicleNo ? (
                          <CopyableValue value={p.defaultVehicleNo} label="Default Truck" />
                        ) : (
                          '—'
                        )}
                      </td>
                      <td className="py-1.5 px-2.5 text-slate-700 whitespace-nowrap">
                        {p.salesman || <span className="text-slate-300">—</span>}
                      </td>
                      <td className="py-1.5 px-2.5 text-slate-700 whitespace-nowrap">
                        {p.salesManager || <span className="text-slate-300">—</span>}
                      </td>
                      <td className="py-1.5 px-2.5 text-center">
                        <span
                          className={`inline-block px-1.5 py-0.5 text-[10px] font-bold rounded ${
                            p.status === 'HOLD'
                              ? 'bg-red-100 text-red-800'
                              : p.status === 'PRIORITY'
                              ? 'bg-amber-100 text-amber-900'
                              : 'bg-slate-100 text-slate-700'
                          }`}
                        >
                          {p.status}
                        </span>
                      </td>
                      <td className="py-1.5 px-2.5 text-slate-600">{p.creditNote || '—'}</td>
                      <td className="no-print py-1.5 px-2.5 text-center whitespace-nowrap">
                        <div className="inline-flex items-center gap-1">
                          {onQueuePartyInQuickInput && (p.agNo || p.drCode) && (
                            <button
                              type="button"
                              onClick={() =>
                                onQueuePartyInQuickInput(
                                  p.agNo || p.drCode,
                                  p.defaultVehicleNo || undefined
                                )
                              }
                              title="Send AG/DR (+ Default Truck) to Quick Input"
                              className="px-2 py-0.5 text-[11px] font-semibold text-emerald-800 bg-emerald-50 hover:bg-emerald-100 border border-emerald-300 rounded"
                            >
                              + Queue
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => {
                              setEditPartyId(p.id);
                              setPDrCode(p.drCode);
                              setPAgNo(p.agNo);
                              setPName(p.partyName);
                              setPRoute(p.route);
                              setPChannel(p.defaultChannel);
                              setPPosCode(p.posCode);
                              setPDefaultVeh(p.defaultVehicleNo);
                              setPStatus(p.status);
                              setPSalesman(p.salesman || '');
                              setPSalesManager(p.salesManager || '');
                              setPCreditNote(p.creditNote);
                            }}
                            title="Edit Party Master"
                            className="p-1 text-blue-700 hover:bg-blue-50 rounded"
                          >
                            <Pencil className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              onSavePartyRouteMaster(partyRouteMaster.filter((x) => x.id !== p.id))
                            }
                            title="Delete Party Master"
                            className="p-1 text-red-700 hover:bg-red-50 rounded"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* SUB-TAB 2: VEHICLE MASTER */}
      {subTab === 'vehicles' && (
        <div className="space-y-4">
          <form
            onSubmit={handleSaveVehicle}
            className="no-print bg-white border border-slate-200 rounded-lg p-4 space-y-3 text-xs"
          >
            <div className="flex items-center justify-between">
              <div className="font-semibold text-slate-900">
                {editVehId ? 'Edit Vehicle Master Entry' : 'Add Vehicle / Transporter / Freight Master'}
              </div>
              {editVehId && (
                <button
                  type="button"
                  onClick={resetVehicleForm}
                  className="inline-flex items-center gap-1 text-slate-500 hover:text-slate-900"
                >
                  <X className="w-3.5 h-3.5" />
                  Cancel Edit
                </button>
              )}
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  Vehicle / Gaadi No *
                </label>
                <input
                  type="text"
                  required
                  value={vehNo}
                  onChange={(e) => setVehNo(e.target.value.toUpperCase())}
                  placeholder="e.g. HR38X1446"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num uppercase"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Transporter Name</label>
                <input
                  type="text"
                  value={vehTransporter}
                  onChange={(e) => setVehTransporter(e.target.value)}
                  placeholder="e.g. Haryana Freight"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Driver Name</label>
                <input
                  type="text"
                  value={vehDriver}
                  onChange={(e) => setVehDriver(e.target.value)}
                  placeholder="e.g. Rajesh Kumar"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Driver Mobile</label>
                <input
                  type="text"
                  value={vehMobile}
                  onChange={(e) => setVehMobile(e.target.value)}
                  placeholder="e.g. 98120XXXXX"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Capacity (MT)</label>
                <input
                  type="number"
                  min={0}
                  step={0.5}
                  value={vehCapMt}
                  onChange={(e) => setVehCapMt(e.target.value)}
                  placeholder="e.g. 25"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Max Bags</label>
                <input
                  type="number"
                  min={0}
                  value={vehMaxBags}
                  onChange={(e) => setVehMaxBags(e.target.value)}
                  placeholder="e.g. 500"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Freight Mode</label>
                <select
                  value={vehFreightMode}
                  onChange={(e) =>
                    setVehFreightMode(e.target.value as 'FIXED' | 'PER_MT' | 'PER_BAG')
                  }
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white"
                >
                  <option value="FIXED">FIXED PER TRIP (Rs)</option>
                  <option value="PER_MT">PER MT RATE (Rs/MT)</option>
                  <option value="PER_BAG">PER BAG (₹/50kg, 25kg = ½)</option>
                </select>
              </div>
              <div className="flex items-end gap-2">
                <div className="flex-1">
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">Freight Rate (Rs)</label>
                  <input
                    type="number"
                    min={0}
                    value={vehFreightRate}
                    onChange={(e) => setVehFreightRate(e.target.value)}
                    placeholder="e.g. 14500"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
                  />
                </div>
                <button
                  type="submit"
                  className="inline-flex items-center gap-1 px-3 py-1.5 font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded whitespace-nowrap"
                >
                  {editVehId ? <Check className="w-3.5 h-3.5" /> : <Plus className="w-3.5 h-3.5" />}
                  {editVehId ? 'Update' : 'Save'}
                </button>
              </div>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-2.5 pt-2 border-t border-slate-200">
              <div className="lg:col-span-2 flex items-end gap-2">
                <label className="inline-flex items-center gap-2 px-2.5 py-1.5 rounded border border-red-200 bg-red-50/70 text-red-900 font-semibold cursor-pointer">
                  <input
                    type="checkbox"
                    checked={vehBlacklisted}
                    onChange={(e) => setVehBlacklisted(e.target.checked)}
                    className="rounded border-red-400 text-red-700"
                  />
                  <span>Hold / Blacklist Truck</span>
                </label>
                {vehBlacklisted && (
                  <input
                    type="text"
                    value={vehHoldReason}
                    onChange={(e) => setVehHoldReason(e.target.value)}
                    placeholder="Reason (e.g. Shortage dispute)"
                    className="flex-1 px-2 py-1.5 border border-red-300 rounded text-xs bg-white"
                  />
                )}
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">RC Expiry</label>
                <input
                  type="date"
                  value={vehRcExp}
                  onChange={(e) => setVehRcExp(e.target.value)}
                  className="w-full px-2 py-1 border border-slate-300 rounded font-mono-num"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Insurance Exp</label>
                <input
                  type="date"
                  value={vehInsExp}
                  onChange={(e) => setVehInsExp(e.target.value)}
                  className="w-full px-2 py-1 border border-slate-300 rounded font-mono-num"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Fitness / Permit</label>
                <div className="grid grid-cols-2 gap-1">
                  <input
                    type="date"
                    title="Fitness Expiry"
                    value={vehFitExp}
                    onChange={(e) => setVehFitExp(e.target.value)}
                    className="w-full px-1 py-1 border border-slate-300 rounded font-mono-num text-[10px]"
                  />
                  <input
                    type="date"
                    title="Permit Expiry"
                    value={vehPermitExp}
                    onChange={(e) => setVehPermitExp(e.target.value)}
                    className="w-full px-1 py-1 border border-slate-300 rounded font-mono-num text-[10px]"
                  />
                </div>
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Driver DL Exp</label>
                <input
                  type="date"
                  value={vehDlExp}
                  onChange={(e) => setVehDlExp(e.target.value)}
                  className="w-full px-2 py-1 border border-slate-300 rounded font-mono-num"
                />
              </div>
            </div>
            {onSaveVehicleWarnings && (
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5 pt-2 border-t border-slate-200">
                <div>
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">
                    Gaadi Alert / Driver Flag
                  </label>
                  <select
                    value={vehWarnLevel}
                    onChange={(e) => setVehWarnLevel(e.target.value as '' | 'WARN' | 'HOLD')}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white"
                  >
                    <option value="">CLEAR (No Warning)</option>
                    <option value="WARN">WARN (Show Alert in Quick Input)</option>
                    <option value="HOLD">HOLD / STOP (Strong Red Block Alert)</option>
                  </select>
                </div>
                <div className="sm:col-span-2">
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">
                    Warning / Driver Note
                  </label>
                  <input
                    type="text"
                    disabled={!vehWarnLevel}
                    value={vehWarnNote}
                    onChange={(e) => setVehWarnNote(e.target.value)}
                    placeholder={
                      vehWarnLevel
                        ? 'e.g. Old payment pending / Driver refuses 25kg bags'
                        : 'Select WARN or HOLD to add a note'
                    }
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded disabled:bg-slate-100"
                  />
                </div>
              </div>
            )}
          </form>

          <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-slate-900 text-white">
                  <th className="py-2 px-2.5 text-center border-r border-white/15">SR</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">Vehicle No</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">Transporter</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">Driver Name</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">Mobile</th>
                  <th className="py-2 px-2.5 text-right border-r border-white/15">Cap (MT)</th>
                  <th className="py-2 px-2.5 text-right border-r border-white/15">Max Bags</th>
                  <th className="py-2 px-2.5 text-right border-r border-white/15">Freight Rate</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">Flag</th>
                  <th className="no-print py-2 px-2.5 text-center">Actions</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredVehicles.length === 0 ? (
                  <tr>
                    <td colSpan={10} className="py-8 text-center text-slate-500">
                      Vehicle master khaali hai — upar <strong>&ldquo;Sync from Pending &amp; Archive&rdquo;</strong> dabayein ya naya gaadi add karein.
                    </td>
                  </tr>
                ) : (
                  filteredVehicles.map((v, idx) => {
                    const vw = getVehicleWarning(v.vehicleNo, vehicleWarnings);
                    return (
                    <tr
                      key={v.id}
                      className={
                        vw?.level === 'HOLD'
                          ? 'bg-red-50/70 hover:bg-red-50'
                          : vw?.level === 'WARN'
                          ? 'bg-amber-50/70 hover:bg-amber-50'
                          : 'hover:bg-slate-50'
                      }
                    >
                      <td className="py-1.5 px-2.5 text-center font-mono-num text-slate-500">{idx + 1}</td>
                      <td className="py-1.5 px-2.5 font-mono-num font-bold text-slate-900 whitespace-nowrap">
                        <CopyableValue value={v.vehicleNo} label="Vehicle No" />
                      </td>
                      <td className="py-1.5 px-2.5">{v.transporterName || '—'}</td>
                      <td className="py-1.5 px-2.5">{v.driverName || '—'}</td>
                      <td className="py-1.5 px-2.5 font-mono-num">{v.driverMobile || '—'}</td>
                      <td className="py-1.5 px-2.5 text-right font-mono-num">
                        {v.defaultCapacityMt > 0 ? `${v.defaultCapacityMt} MT` : '—'}
                      </td>
                      <td className="py-1.5 px-2.5 text-right font-mono-num">
                        {v.maxBags > 0 ? v.maxBags : '—'}
                      </td>
                      <td className="py-1.5 px-2.5 text-right font-mono-num">
                        {v.freightRate > 0
                          ? v.freightMode === 'PER_MT'
                            ? `₹${v.freightRate.toLocaleString('en-IN')}/MT`
                            : v.freightMode === 'PER_BAG'
                            ? `₹${v.freightRate}/50kg (25kg ₹${(v.freightRate / 2).toFixed(1).replace(/\.0$/, '')})`
                            : `₹${v.freightRate.toLocaleString('en-IN')} (Fixed)`
                          : '—'}
                      </td>
                      <td className="py-1.5 px-2.5">
                        <div className="flex flex-wrap items-center gap-1">
                          {v.isBlacklisted && (
                            <span
                              title={v.holdReason || 'Vehicle Blacklisted / Held'}
                              className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[10px] font-bold bg-red-700 text-white"
                            >
                              BLACKLISTED
                              {v.holdReason ? ` · ${v.holdReason}` : ''}
                            </span>
                          )}
                          {[
                            { lbl: 'RC', dt: v.rcExpiryIso },
                            { lbl: 'INS', dt: v.insuranceExpiryIso },
                            { lbl: 'FIT', dt: v.fitnessExpiryIso },
                            { lbl: 'PRM', dt: v.permitExpiryIso },
                            { lbl: 'DL', dt: v.driverLicenseExpiryIso },
                          ]
                            .filter((d) => Boolean(d.dt))
                            .map((d) => {
                              const days = Math.floor(
                                (new Date(d.dt!).getTime() - Date.now()) / 86400000
                              );
                              if (Number.isNaN(days) || days > 15) return null;
                              return (
                                <span
                                  key={d.lbl}
                                  className={`px-1 py-0.5 rounded text-[10px] font-mono-num font-bold ${
                                    days < 0
                                      ? 'bg-red-100 text-red-800 border border-red-300'
                                      : 'bg-amber-100 text-amber-900 border border-amber-300'
                                  }`}
                                >
                                  {d.lbl} {days < 0 ? 'EXP' : `${days}d`}
                                </span>
                              );
                            })}
                          {vw ? (
                            <span
                              title={vw.note}
                              className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[10px] font-bold ${
                                vw.level === 'HOLD'
                                  ? 'bg-red-600 text-white'
                                  : 'bg-amber-200 text-amber-950'
                              }`}
                            >
                              <AlertTriangle className="w-2.5 h-2.5" />
                              {vw.level}
                              {vw.note ? ` · ${vw.note}` : ''}
                            </span>
                          ) : !v.isBlacklisted ? (
                            <span className="text-slate-400">OK</span>
                          ) : null}
                        </div>
                      </td>
                      <td className="no-print py-1.5 px-2.5 text-center whitespace-nowrap">
                        <div className="inline-flex items-center gap-1">
                          {onSaveVehicleWarnings && (
                            <button
                              type="button"
                              onClick={() => {
                                const key = normalizeVehicleWarningKey(v.vehicleNo);
                                const next = { ...vehicleWarnings };
                                if (!vw) {
                                  next[key] = {
                                    vehicleNo: v.vehicleNo,
                                    level: 'WARN',
                                    note: 'Check driver / vehicle before loading',
                                    updatedAtIso: new Date().toISOString(),
                                  };
                                } else if (vw.level === 'WARN') {
                                  next[key] = {
                                    ...vw,
                                    level: 'HOLD',
                                    updatedAtIso: new Date().toISOString(),
                                  };
                                } else {
                                  delete next[key];
                                }
                                onSaveVehicleWarnings(next);
                              }}
                              title="Cycle Gaadi Warning: OK → WARN → HOLD → OK"
                              className="p-1 text-amber-700 hover:bg-amber-50 rounded"
                            >
                              <ShieldAlert className="w-3.5 h-3.5" />
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => {
                              setEditVehId(v.id);
                              setVehNo(v.vehicleNo);
                              setVehTransporter(v.transporterName);
                              setVehDriver(v.driverName);
                              setVehMobile(v.driverMobile);
                              setVehCapMt(v.defaultCapacityMt ? String(v.defaultCapacityMt) : '');
                              setVehMaxBags(v.maxBags ? String(v.maxBags) : '');
                              setVehFreightMode(v.freightMode);
                              setVehFreightRate(v.freightRate ? String(v.freightRate) : '');
                              setVehWarnLevel(vw?.level || '');
                              setVehWarnNote(vw?.note || '');
                              setVehBlacklisted(Boolean(v.isBlacklisted));
                              setVehHoldReason(v.holdReason || '');
                              setVehRcExp(v.rcExpiryIso || '');
                              setVehInsExp(v.insuranceExpiryIso || '');
                              setVehFitExp(v.fitnessExpiryIso || '');
                              setVehPermitExp(v.permitExpiryIso || '');
                              setVehDlExp(v.driverLicenseExpiryIso || '');
                            }}
                            title="Edit Vehicle"
                            className="p-1 text-blue-700 hover:bg-blue-50 rounded"
                          >
                            <Pencil className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              onSaveVehicleDirectory(vehicleDirectory.filter((x) => x.id !== v.id))
                            }
                            title="Delete Vehicle"
                            className="p-1 text-red-700 hover:bg-red-50 rounded"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                  })
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* SUB-TAB 3: SHORT NAMES & NICKNAMES (#2) */}
      {subTab === 'aliases' && (
        <div className="space-y-4 text-xs">
          {onAutoGenerateAliases && (
            <div className="bg-violet-50 border border-violet-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
              <div>
                <div className="font-bold text-violet-950 text-sm">
                  Auto Easy &amp; 100% Unique Short Names Active
                </div>
                <p className="text-[11px] text-violet-800 mt-0.5">
                  Nayi pending sheet ya party aate hi memorable, 1-token aur bilkul unique short codes apne-aap ban jaate hain. Zaroorat ho to kisi bhi code ko Edit ya Regenerate kar sakte hain.
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => onAutoGenerateAliases('missing')}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-violet-950 bg-white border border-violet-300 hover:bg-violet-100 rounded-md"
                >
                  <RefreshCw className="w-3.5 h-3.5" />
                  Fill Missing Auto Codes
                </button>
                <button
                  type="button"
                  onClick={() => onAutoGenerateAliases('all')}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-violet-700 hover:bg-violet-800 rounded-md"
                >
                  <Tag className="w-3.5 h-3.5" />
                  Regenerate All Easy &amp; Unique
                </button>
              </div>
            </div>
          )}

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
          {/* Material Short Codes */}
          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <div className="flex flex-wrap items-start justify-between gap-2">
              <div>
                <h2 className="text-sm font-bold text-slate-900">
                  Material Code Short Names ({Object.keys(shortNameAliases.materials || {}).length})
                </h2>
                <p className="text-[11px] text-slate-500">
                  Har SAP Material ke liye yaad rehne wala unique short tag (e.g. GCF50, MPP50) — Demand View, Quick Input aur Print/80mm Slip mein dikhta hai.
                </p>
              </div>
              {onAutoGenerateAliases && (
                <button
                  type="button"
                  onClick={() => onAutoGenerateAliases('materials_all')}
                  className="px-2 py-1 text-[11px] font-semibold text-violet-900 bg-violet-50 border border-violet-300 hover:bg-violet-100 rounded whitespace-nowrap"
                >
                  Auto-Refresh Materials
                </button>
              )}
            </div>
            <datalist id="ms-known-materials">
              {knownMaterials.map((m) => (
                <option key={m.materialCode} value={m.materialCode}>
                  {m.description}
                </option>
              ))}
            </datalist>
            <form
              onSubmit={(e) => {
                e.preventDefault();
                if (!onSaveShortNameAliases) return;
                const mc = aliasMatCode.trim().toUpperCase();
                const lbl = aliasMatShort.trim().toUpperCase().replace(/\s+/g, '');
                if (!mc || !lbl) return;
                const conflict = Object.entries(shortNameAliases.materials || {}).find(
                  ([k, v]) => k.toUpperCase() !== mc && v.trim().toUpperCase() === lbl
                );
                if (conflict) {
                  onToast?.(
                    'warning',
                    'Duplicate Material Short Tag',
                    `${lbl} pehle se ${conflict[0]} ke liye use ho raha hai — unique tag dein.`
                  );
                  return;
                }
                onSaveShortNameAliases({
                  ...shortNameAliases,
                  materials: {
                    ...(shortNameAliases.materials || {}),
                    [mc]: lbl,
                  },
                });
                onToast?.('success', 'Material Short Name Saved', `${mc} → ${lbl}`);
                setAliasMatCode('');
                setAliasMatShort('');
              }}
              className="flex flex-wrap items-end gap-2"
            >
              <div className="flex-1 min-w-[140px]">
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Material Code</label>
                <input
                  type="text"
                  list="ms-known-materials"
                  value={aliasMatCode}
                  onChange={(e) => setAliasMatCode(e.target.value.toUpperCase())}
                  placeholder="e.g. 10004521"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num uppercase"
                />
              </div>
              <div className="w-32">
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Short Tag</label>
                <input
                  type="text"
                  value={aliasMatShort}
                  onChange={(e) => setAliasMatShort(e.target.value.toUpperCase())}
                  placeholder="e.g. GCF50"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num uppercase"
                />
              </div>
              <button
                type="submit"
                className="inline-flex items-center gap-1 px-3 py-1.5 font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded"
              >
                <Plus className="w-3.5 h-3.5" />
                Save
              </button>
            </form>

            <div className="border border-slate-200 rounded divide-y divide-slate-100 max-h-80 overflow-y-auto">
              {Object.entries(shortNameAliases.materials || {})
                .filter(([mc, lbl]) => {
                  const q = search.trim().toLowerCase();
                  const desc = (knownMaterialDescMap.get(mc) || '').toLowerCase();
                  return (
                    !q ||
                    mc.toLowerCase().includes(q) ||
                    lbl.toLowerCase().includes(q) ||
                    desc.includes(q)
                  );
                })
                .map(([mc, lbl]) => {
                  const desc = knownMaterialDescMap.get(mc) || '';
                  return (
                    <div key={mc} className="px-3 py-1.5 flex items-center justify-between gap-2 hover:bg-slate-50">
                      <div className="min-w-0 flex items-center gap-2 flex-wrap">
                        <span className="px-1.5 py-0.5 rounded bg-violet-100 border border-violet-300 text-violet-900 font-mono-num font-bold shrink-0">
                          {lbl}
                        </span>
                        <span className="text-slate-400 shrink-0">→</span>
                        <span className="font-mono-num font-semibold text-slate-900 shrink-0">{mc}</span>
                        {desc && (
                          <span className="text-[11px] text-slate-500 truncate max-w-[220px]" title={desc}>
                            · {desc}
                          </span>
                        )}
                      </div>
                      <div className="flex items-center gap-1 shrink-0">
                        <button
                          type="button"
                          title="Edit Short Tag"
                          onClick={() => {
                            setAliasMatCode(mc);
                            setAliasMatShort(lbl);
                          }}
                          className="p-1 text-blue-700 hover:bg-blue-50 rounded"
                        >
                          <Pencil className="w-3.5 h-3.5" />
                        </button>
                        {(onDeleteShortNameAlias || onSaveShortNameAliases) && (
                          <button
                            type="button"
                            title="Delete Short Tag"
                            onClick={() => {
                              if (onDeleteShortNameAlias) {
                                onDeleteShortNameAlias('materials', mc);
                              } else if (onSaveShortNameAliases) {
                                const nextMats = { ...(shortNameAliases.materials || {}) };
                                delete nextMats[mc];
                                onSaveShortNameAliases({ ...shortNameAliases, materials: nextMats });
                              }
                            }}
                            className="p-1 text-red-700 hover:bg-red-50 rounded"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        )}
                      </div>
                    </div>
                  );
                })}
              {Object.keys(shortNameAliases.materials || {}).length === 0 && (
                <div className="p-6 text-center text-slate-400">
                  Koi Material Short Name abhi save nahi hai.
                </div>
              )}
            </div>
          </div>

          {/* Party / DR Nicknames */}
          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <div className="flex flex-wrap items-start justify-between gap-2">
              <div>
                <h2 className="text-sm font-bold text-slate-900">
                  Party / Dealer Nicknames ({Object.keys(shortNameAliases.parties || {}).length})
                </h2>
                <p className="text-[11px] text-slate-500">
                  Quick Input mein direct unique nickname (e.g. SHIVA, KISAN) type karein — live preview, suggestions aur demand generation sab automatic resolve honge.
                </p>
              </div>
              {onAutoGenerateAliases && (
                <button
                  type="button"
                  onClick={() => onAutoGenerateAliases('parties_all')}
                  className="px-2 py-1 text-[11px] font-semibold text-violet-900 bg-violet-50 border border-violet-300 hover:bg-violet-100 rounded whitespace-nowrap"
                >
                  Auto-Refresh Parties
                </button>
              )}
            </div>
            <form
              onSubmit={(e) => {
                e.preventDefault();
                if (!onSaveShortNameAliases) return;
                const pk = aliasPartyKey.trim().toUpperCase();
                const nick = aliasPartyShort.trim().toUpperCase().replace(/\s+/g, '');
                if (!pk || !nick) return;
                if (/^(?:DR|AG|POS|SO|CLR)?\d+$/.test(nick)) {
                  onToast?.(
                    'warning',
                    'Invalid Nickname',
                    'Nickname mein kam se kam 1 alphabet hona chahiye aur pure DR/AG number jaisa nahi hona chahiye.'
                  );
                  return;
                }
                const conflict = Object.entries(shortNameAliases.parties || {}).find(
                  ([k, v]) => k.toUpperCase() !== pk && v.trim().toUpperCase().replace(/\s+/g, '') === nick
                );
                if (conflict) {
                  onToast?.(
                    'warning',
                    'Duplicate Party Nickname',
                    `${nick} pehle se ${conflict[0]} ke liye set hai — unique nickname dein.`
                  );
                  return;
                }
                onSaveShortNameAliases({
                  ...shortNameAliases,
                  parties: {
                    ...(shortNameAliases.parties || {}),
                    [pk]: nick,
                  },
                });
                onToast?.('success', 'Party Nickname Saved', `${pk} → ${nick}`);
                setAliasPartyKey('');
                setAliasPartyShort('');
              }}
              className="flex flex-wrap items-end gap-2"
            >
              <div className="w-36">
                <label className="block text-[11px] font-medium text-slate-600 mb-1">DR Code / AG No</label>
                <input
                  type="text"
                  value={aliasPartyKey}
                  onChange={(e) => setAliasPartyKey(e.target.value.toUpperCase())}
                  placeholder="e.g. DR1045"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num uppercase"
                />
              </div>
              <div className="flex-1 min-w-[140px]">
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Unique Nickname</label>
                <input
                  type="text"
                  value={aliasPartyShort}
                  onChange={(e) => setAliasPartyShort(e.target.value.toUpperCase())}
                  placeholder="e.g. KISAN"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded uppercase font-mono-num"
                />
              </div>
              <button
                type="submit"
                className="inline-flex items-center gap-1 px-3 py-1.5 font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded"
              >
                <Plus className="w-3.5 h-3.5" />
                Save
              </button>
            </form>

            <div className="border border-slate-200 rounded divide-y divide-slate-100 max-h-80 overflow-y-auto">
              {Object.entries(shortNameAliases.parties || {})
                .filter(([pk, nick]) => {
                  const q = search.trim().toLowerCase();
                  const info = knownPartyInfoMap.get(pk);
                  const pname = (info?.partyName || '').toLowerCase();
                  const proute = (info?.route || '').toLowerCase();
                  return (
                    !q ||
                    pk.toLowerCase().includes(q) ||
                    nick.toLowerCase().includes(q) ||
                    pname.includes(q) ||
                    proute.includes(q)
                  );
                })
                .map(([pk, nick]) => {
                  const info = knownPartyInfoMap.get(pk);
                  return (
                    <div key={pk} className="px-3 py-1.5 flex items-center justify-between gap-2 hover:bg-slate-50">
                      <div className="min-w-0 flex items-center gap-2 flex-wrap">
                        <span className="px-1.5 py-0.5 rounded bg-violet-100 border border-violet-300 text-violet-900 font-mono-num font-bold shrink-0">
                          {nick}
                        </span>
                        <span className="text-slate-400 shrink-0">↔</span>
                        <span className="font-mono-num font-semibold text-slate-900 shrink-0">{pk}</span>
                        {info?.partyName && (
                          <span className="text-[11px] text-slate-600 truncate max-w-[200px]" title={info.partyName}>
                            · {info.partyName}
                          </span>
                        )}
                        {info?.route && (
                          <span className="text-[10px] text-slate-400 shrink-0">({info.route})</span>
                        )}
                      </div>
                      <div className="flex items-center gap-1 shrink-0">
                        <button
                          type="button"
                          title="Edit Nickname"
                          onClick={() => {
                            setAliasPartyKey(pk);
                            setAliasPartyShort(nick);
                          }}
                          className="p-1 text-blue-700 hover:bg-blue-50 rounded"
                        >
                          <Pencil className="w-3.5 h-3.5" />
                        </button>
                        {(onDeleteShortNameAlias || onSaveShortNameAliases) && (
                          <button
                            type="button"
                            title="Delete Nickname"
                            onClick={() => {
                              if (onDeleteShortNameAlias) {
                                onDeleteShortNameAlias('parties', pk);
                              } else if (onSaveShortNameAliases) {
                                const nextParties = { ...(shortNameAliases.parties || {}) };
                                delete nextParties[pk];
                                onSaveShortNameAliases({ ...shortNameAliases, parties: nextParties });
                              }
                            }}
                            className="p-1 text-red-700 hover:bg-red-50 rounded"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        )}
                      </div>
                    </div>
                  );
                })}
              {Object.keys(shortNameAliases.parties || {}).length === 0 && (
                <div className="p-6 text-center text-slate-400">
                  Koi Party Nickname abhi save nahi hai.
                </div>
              )}
            </div>
          </div>
          </div>
        </div>
      )}

      {/* SUB-TAB 4: ROUTE FREIGHT RATE CARDS */}
      {subTab === 'rate_cards' && (
        <div className="space-y-4 text-xs">
          <form
            onSubmit={(e) => {
              e.preventDefault();
              if (!onSaveRouteRateCards) return;
              const cleanRoute = rcRoute.trim().toUpperCase();
              const rate = Math.max(0, Number(rcRate) || 0);
              if (!cleanRoute || rate <= 0) return;
              const card: RouteFreightRateCard = {
                id: editRateId || `rrc_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
                route: cleanRoute,
                rate,
                rateUnit: rcMode,
                maxOverRatePct: Math.max(0, Math.min(50, Number(rcTolPct) || 5)),
                note: [rcTransporter.trim(), rcNotes.trim()].filter(Boolean).join(' · ') || undefined,
                updatedAt: new Date().toISOString(),
              };
              const next = [card, ...routeRateCards.filter((c) => c.id !== editRateId)];
              onSaveRouteRateCards(next);
              onToast?.('success', 'Route Rate Card Saved', `${cleanRoute} approved rate ₹${rate} saved.`);
              setEditRateId(null);
              setRcRoute('');
              setRcRate('');
              setRcTolPct('5');
              setRcCapMt('');
              setRcTransporter('');
              setRcNotes('');
            }}
            className="no-print bg-white border border-slate-200 rounded-lg p-4 space-y-3"
          >
            <div className="flex items-center justify-between">
              <div className="font-semibold text-slate-900">
                {editRateId ? 'Edit Route Freight Benchmark' : 'Add Route Freight Rate Card (Over-Rate Alert Benchmark)'}
              </div>
              {editRateId && (
                <button
                  type="button"
                  onClick={() => {
                    setEditRateId(null);
                    setRcRoute('');
                    setRcRate('');
                  }}
                  className="text-slate-500 hover:text-slate-900"
                >
                  Cancel Edit
                </button>
              )}
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-2.5">
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Route Code *</label>
                <input
                  type="text"
                  required
                  value={rcRoute}
                  onChange={(e) => setRcRoute(e.target.value.toUpperCase())}
                  placeholder="e.g. R01 or HISSAR"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num uppercase"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Rate Basis</label>
                <select
                  value={rcMode}
                  onChange={(e) => setRcMode(e.target.value as 'PER_MT' | 'PER_BAG' | 'FIXED')}
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white"
                >
                  <option value="PER_BAG">₹ / 50kg Bag</option>
                  <option value="PER_MT">₹ / MT</option>
                  <option value="FIXED">Fixed ₹ / Trip</option>
                </select>
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Approved Rate (₹) *</label>
                <input
                  type="number"
                  required
                  min={1}
                  step="0.5"
                  value={rcRate}
                  onChange={(e) => setRcRate(e.target.value)}
                  placeholder="e.g. 32"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Tolerance %</label>
                <input
                  type="number"
                  min={0}
                  max={50}
                  value={rcTolPct}
                  onChange={(e) => setRcTolPct(e.target.value)}
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Transporter (Opt.)</label>
                <input
                  type="text"
                  value={rcTransporter}
                  onChange={(e) => setRcTransporter(e.target.value)}
                  placeholder="Optional"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded"
                />
              </div>
              <div className="flex items-end gap-2">
                <div className="flex-1">
                  <label className="block text-[11px] font-medium text-slate-600 mb-1">Notes</label>
                  <input
                    type="text"
                    value={rcNotes}
                    onChange={(e) => setRcNotes(e.target.value)}
                    placeholder="Contract note"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded"
                  />
                </div>
                <button
                  type="submit"
                  className="inline-flex items-center gap-1 px-3 py-1.5 font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded whitespace-nowrap"
                >
                  <Plus className="w-3.5 h-3.5" />
                  {editRateId ? 'Update' : 'Save'}
                </button>
              </div>
            </div>
          </form>

          <div className="bg-white border border-slate-200 rounded-lg overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-indigo-900 text-white">
                  <th className="py-2 px-3 text-left">Route</th>
                  <th className="py-2 px-3 text-left">Basis</th>
                  <th className="py-2 px-3 text-right">Approved Rate ₹</th>
                  <th className="py-2 px-3 text-right">Tolerance %</th>
                  <th className="py-2 px-3 text-left">Transporter</th>
                  <th className="py-2 px-3 text-left">Notes</th>
                  <th className="py-2 px-3 text-center">Actions</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {routeRateCards.length === 0 ? (
                  <tr>
                    <td colSpan={7} className="py-8 text-center text-slate-500">
                      Koi Route Rate Card set nahi hai — upar route ka approved freight rate save karein taaki Quick Input aur Freight Ledger mein automatic Over-Rate alert mile.
                    </td>
                  </tr>
                ) : (
                  routeRateCards.map((c) => (
                    <tr key={c.id} className="hover:bg-slate-50">
                      <td className="py-2 px-3 font-mono-num font-bold text-indigo-900">{c.route}</td>
                      <td className="py-2 px-3 font-mono-num">{c.rateUnit}</td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold">
                        ₹{c.rate.toLocaleString('en-IN')}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num">±{c.maxOverRatePct ?? 5}%</td>
                      <td className="py-2 px-3">—</td>
                      <td className="py-2 px-3 text-slate-600">{c.note || '—'}</td>
                      <td className="py-2 px-3 text-center whitespace-nowrap">
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => {
                              setEditRateId(c.id);
                              setRcRoute(c.route);
                              setRcMode(c.rateUnit);
                              setRcRate(String(c.rate));
                              setRcTolPct(String(c.maxOverRatePct ?? 5));
                              setRcCapMt('');
                              setRcTransporter('');
                              setRcNotes(c.note || '');
                            }}
                            className="p-1 text-blue-700 hover:bg-blue-50 rounded"
                          >
                            <Pencil className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              onSaveRouteRateCards?.(routeRateCards.filter((x) => x.id !== c.id))
                            }
                            className="p-1 text-red-700 hover:bg-red-50 rounded"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
});
