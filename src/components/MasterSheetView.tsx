import React, { useMemo, useRef, useState } from 'react';
import {
  Check,
  Database,
  Download,
  Pencil,
  Plus,
  RefreshCw,
  Search,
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
  VehicleDirectoryEntry,
} from '../types/demand';
import {
  buildSyncedPartyMasterEntries,
  buildSyncedVehicleDirectoryEntries,
} from '../utils/partyVehicleCatalog';
import { exportMasterSheetExcel, parseMasterSheetImportFile } from '../utils/excelIO';
import { CopyableValue } from './CopyableValue';

interface MasterSheetViewProps {
  vehicleDirectory: VehicleDirectoryEntry[];
  partyRouteMaster: PartyRouteMasterEntry[];
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  agencyRules: Record<string, AgencyRule>;
  demandMeta: Record<string, DemandLogisticsMeta>;
  onSaveVehicleDirectory: (entries: VehicleDirectoryEntry[]) => void;
  onSavePartyRouteMaster: (entries: PartyRouteMasterEntry[]) => void;
  onQueuePartyInQuickInput?: (tokens: string, vehicleNo?: string) => void;
  onToast?: (
    tone: 'success' | 'info' | 'warning' | 'error',
    title: string,
    message: string
  ) => void;
}

export const MasterSheetView: React.FC<MasterSheetViewProps> = ({
  vehicleDirectory,
  partyRouteMaster,
  cleanedData,
  archive,
  agencyRules,
  demandMeta,
  onSaveVehicleDirectory,
  onSavePartyRouteMaster,
  onQueuePartyInQuickInput,
  onToast,
}) => {
  const [subTab, setSubTab] = useState<'vehicles' | 'parties'>('parties');
  const [search, setSearch] = useState('');
  const [routeFilter, setRouteFilter] = useState('ALL');
  const importRef = useRef<HTMLInputElement | null>(null);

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
    setPCreditNote('');
  };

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
    };
    const withoutDup = vehicleDirectory.filter(
      (v) => v.id !== editVehId && v.vehicleNo.toUpperCase() !== cleanVeh
    );
    onSaveVehicleDirectory(
      [entry, ...withoutDup].sort((a, b) => a.vehicleNo.localeCompare(b.vehicleNo))
    );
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
        accept=".xlsx,.xls,.xlsm,.csv"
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
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 hover:bg-indigo-100 border border-indigo-300 rounded-md transition-colors whitespace-nowrap"
          >
            <RefreshCw className="w-3.5 h-3.5" />
            Sync from Pending &amp; Archive
          </button>
          <button
            type="button"
            onClick={() => importRef.current?.click()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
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
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md whitespace-nowrap"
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
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded transition-colors ${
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
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded transition-colors ${
              subTab === 'vehicles'
                ? 'bg-white text-indigo-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <Truck className="w-3.5 h-3.5" />
            Vehicle Master ({vehicleDirectory.length})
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
              <div className="flex items-end gap-2">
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
                  <th className="py-2 px-2.5 text-center border-r border-white/15">Status</th>
                  <th className="py-2 px-2.5 text-left border-r border-white/15">Note</th>
                  <th className="no-print py-2 px-2.5 text-center">Actions</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredParties.length === 0 ? (
                  <tr>
                    <td colSpan={10} className="py-8 text-center text-slate-500">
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
                  <th className="no-print py-2 px-2.5 text-center">Actions</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredVehicles.length === 0 ? (
                  <tr>
                    <td colSpan={9} className="py-8 text-center text-slate-500">
                      Vehicle master khaali hai — upar <strong>&ldquo;Sync from Pending &amp; Archive&rdquo;</strong> dabayein ya naya gaadi add karein.
                    </td>
                  </tr>
                ) : (
                  filteredVehicles.map((v, idx) => (
                    <tr key={v.id} className="hover:bg-slate-50">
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
                      <td className="no-print py-1.5 px-2.5 text-center whitespace-nowrap">
                        <div className="inline-flex items-center gap-1">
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
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
};
