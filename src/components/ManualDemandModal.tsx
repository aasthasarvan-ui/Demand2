import React, { useEffect, useMemo, useState } from 'react';
import {
  CheckCircle2,
  ClipboardPaste,
  History,
  Plus,
  Sparkles,
  Trash2,
  Truck,
  X,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  DemandMatrixData,
  DispatchChannel,
  ManualDemandEntryPayload,
  PartyRouteMasterEntry,
  VehicleDirectoryEntry,
} from '../types/demand';
import {
  formatDispatchChannelLabel,
  formatDisplayDate,
  getUniqueCatalogProducts,
  lookupPartyMeta,
  lookupProductDescription,
} from '../utils/demandEngine';
import {
  buildKnownPartySuggestions,
  buildKnownVehicleSuggestions,
  filterPartySuggestions,
  filterVehicleSuggestions,
  KnownPartySuggestion,
} from '../utils/partyVehicleCatalog';

interface ManualRowState {
  id: string;
  productCode: string;
  lineItemNo: string;
  plantCode: string;
  productDescription: string;
  qty: string;
  descAutoMatched: boolean;
  matchSource: 'cleaned' | 'archive' | 'none';
}

interface ManualDemandModalProps {
  mode: 'create' | 'append';
  activeMatrix: DemandMatrixData | null;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  vehicleDirectory?: VehicleDirectoryEntry[];
  partyRouteMaster?: PartyRouteMasterEntry[];
  defaultVehicleNo?: string;
  defaultRoute?: string;
  defaultChannel?: DispatchChannel;
  defaultPosCode?: string;
  defaultDrCode?: string;
  onClose: () => void;
  onSubmit: (payload: ManualDemandEntryPayload, targetMode: 'create' | 'append') => boolean;
  onOpenPasteVa05?: () => void;
}

const CHANNEL_OPTIONS: Array<{ value: DispatchChannel; label: string; hint: string }> = [
  { value: 'STANDARD', label: 'Standard', hint: 'Regular Agency / DR dispatch' },
  { value: 'POS', label: 'POS + DR Code', hint: 'Point-of-Sale counter / retail dispatch' },
  { value: 'OPEN_MARKET', label: 'Open Market + DR Code', hint: 'Open market cash / spot dispatch' },
];

export const ManualDemandModal: React.FC<ManualDemandModalProps> = ({
  mode,
  activeMatrix,
  cleanedData,
  archive,
  vehicleDirectory = [],
  partyRouteMaster = [],
  defaultVehicleNo = '',
  defaultRoute = '',
  defaultChannel = 'STANDARD',
  defaultPosCode = '',
  defaultDrCode = '',
  onClose,
  onSubmit,
  onOpenPasteVa05,
}) => {
  const canAppend = Boolean(activeMatrix && !activeMatrix.isMultiDemand);
  const [targetMode, setTargetMode] = useState<'create' | 'append'>(
    mode === 'append' && canAppend ? 'append' : 'create'
  );

  const initialPartyMatch = useMemo(
    () => lookupPartyMeta(defaultDrCode, defaultDrCode, cleanedData, archive),
    [defaultDrCode, cleanedData, archive]
  );

  const isPrefillPos = /^POS[\s\-_]*[A-Z0-9]+$/i.test(defaultDrCode.trim());

  const [channel, setChannel] = useState<DispatchChannel>(() => {
    if (initialPartyMatch?.channel) return initialPartyMatch.channel;
    if (isPrefillPos) return 'POS';
    return defaultChannel || 'STANDARD';
  });
  const [vehicleNo, setVehicleNo] = useState(() =>
    (defaultVehicleNo || activeMatrix?.vehicleNo || '').toUpperCase()
  );
  const [posCode, setPosCode] = useState(() => {
    const resolvedChannel =
      initialPartyMatch?.channel || (isPrefillPos ? 'POS' : defaultChannel || 'STANDARD');
    if (resolvedChannel !== 'POS') return '';
    return (
      defaultPosCode ||
      initialPartyMatch?.posCode ||
      (isPrefillPos ? defaultDrCode : '')
    ).toUpperCase();
  });
  const [drCode, setDrCode] = useState(() =>
    (initialPartyMatch?.drCode || (isPrefillPos ? '' : defaultDrCode) || '').toUpperCase()
  );
  const [agNo, setAgNo] = useState(() => initialPartyMatch?.agNo || '');
  const [salesOrder, setSalesOrder] = useState('');
  const [route, setRoute] = useState(() =>
    initialPartyMatch?.route || defaultRoute || (mode === 'append' && activeMatrix?.route && activeMatrix.route !== 'ALL' ? activeMatrix.route : '')
  );
  const [partyName, setPartyName] = useState(() => initialPartyMatch?.partyName || '');
  const [distributionChannel, setDistributionChannel] = useState('');
  const [plantCode, setPlantCode] = useState('');
  const [partyManuallyEdited, setPartyManuallyEdited] = useState(false);
  const [syncToPendingList, setSyncToPendingList] = useState(true);
  const [activePartyQuery, setActivePartyQuery] = useState('');

  const [items, setItems] = useState<ManualRowState[]>([
    {
      id: `mr_${Date.now()}`,
      productCode: '',
      lineItemNo: '',
      plantCode: '',
      productDescription: '',
      qty: '',
      descAutoMatched: true,
      matchSource: 'none',
    },
  ]);
  const [formError, setFormError] = useState('');

  const catalogProducts = useMemo(
    () => getUniqueCatalogProducts(cleanedData, archive),
    [cleanedData, archive]
  );

  const knownVehicles = useMemo(
    () => buildKnownVehicleSuggestions(vehicleDirectory, archive),
    [vehicleDirectory, archive]
  );

  const vehicleSuggestions = useMemo(
    () =>
      vehicleNo.trim()
        ? filterVehicleSuggestions(knownVehicles, vehicleNo, 6)
        : knownVehicles.slice(0, 6),
    [knownVehicles, vehicleNo]
  );

  const knownParties = useMemo(
    () => buildKnownPartySuggestions(cleanedData, archive, partyRouteMaster),
    [cleanedData, archive, partyRouteMaster]
  );

  const partyQueryEffective =
    activePartyQuery.trim() ||
    drCode.trim() ||
    agNo.trim() ||
    posCode.trim() ||
    partyName.trim();

  const partySuggestions = useMemo(
    () =>
      partyQueryEffective
        ? filterPartySuggestions(knownParties, partyQueryEffective, 6)
        : [],
    [knownParties, partyQueryEffective]
  );

  // Party Last-Order SKU Memory: lookup most recent archived dispatch lines for typed DR / AG / POS / Party Name
  const lastPartyDispatch = useMemo(() => {
    const cleanNumToken = (v: string) => {
      const up = v
        .trim()
        .toUpperCase()
        .replace(/^(DR|AG|POS)[-\s:_]*/i, '')
        .replace(/[\s-]+/g, '');
      if (!up || up === 'MANUAL' || up === 'NODR') return '';
      return /^\d+$/.test(up) ? up.replace(/^0+/, '') || '0' : up;
    };
    const drT = cleanNumToken(drCode);
    const agT = cleanNumToken(agNo);
    const posT = cleanNumToken(posCode);
    const nameT = partyName.trim().toUpperCase();
    if (!drT && !agT && !posT && nameT.length < 4) return null;

    const matchingRecs = archive.filter((rec) => {
      if ((Number(rec.qty) || 0) <= 0) return false;
      const rDr = cleanNumToken(rec.drCode || '');
      const rAg = cleanNumToken(rec.agNo || '');
      const rPos = cleanNumToken(rec.posCode || '');
      const rName = (rec.partyName || '').trim().toUpperCase();
      if (drT && rDr && drT === rDr) return true;
      if (posT && rPos && posT === rPos) return true;
      if (agT && rAg && agT === rAg) return true;
      if (nameT.length >= 4 && rName && rName === nameT) return true;
      return false;
    });
    if (matchingRecs.length === 0) return null;

    // Pick newest demandId by dateTime
    let bestDemandId = matchingRecs[0].demandId;
    let bestMs = new Date(matchingRecs[0].dateTime).getTime() || 0;
    for (const r of matchingRecs) {
      const ms = new Date(r.dateTime).getTime() || 0;
      if (ms > bestMs) {
        bestMs = ms;
        bestDemandId = r.demandId;
      }
    }

    const bestLines = matchingRecs.filter(
      (r) => r.demandId.trim().toUpperCase() === bestDemandId.trim().toUpperCase()
    );
    const skuMap = new Map<
      string,
      {
        productCode: string;
        productDescription: string;
        lineItemNo: string;
        plantCode: string;
        qty: number;
      }
    >();
    for (const l of bestLines) {
      const code = (l.materialCode || '').trim().toUpperCase();
      if (!code) continue;
      const prev = skuMap.get(code);
      if (prev) {
        prev.qty += Number(l.qty) || 0;
      } else {
        skuMap.set(code, {
          productCode: code,
          productDescription: l.productDescription || code,
          lineItemNo: l.lineItemNo || '',
          plantCode: l.plantCode || '',
          qty: Number(l.qty) || 0,
        });
      }
    }
    const lines = Array.from(skuMap.values());
    if (lines.length === 0) return null;

    const head = bestLines[0];
    return {
      demandId: bestDemandId,
      dateLabel: formatDisplayDate(head.dateTime),
      vehicleNo: head.vehicleNo || '',
      route: head.route || '',
      distributionChannel: head.distributionChannel || '',
      plantCode: head.plantCode || '',
      totalBags: lines.reduce((s, x) => s + x.qty, 0),
      lines,
    };
  }, [archive, drCode, agNo, posCode, partyName]);

  const handleApplyLastPartyDispatch = () => {
    if (!lastPartyDispatch) return;
    if (!route.trim() && lastPartyDispatch.route) setRoute(lastPartyDispatch.route);
    if (!distributionChannel.trim() && lastPartyDispatch.distributionChannel) {
      setDistributionChannel(lastPartyDispatch.distributionChannel);
    }
    if (!plantCode.trim() && lastPartyDispatch.plantCode) {
      setPlantCode(lastPartyDispatch.plantCode);
    }
    setItems(
      lastPartyDispatch.lines.map((l, idx) => ({
        id: `mr_last_${Date.now()}_${idx}`,
        productCode: l.productCode,
        lineItemNo: l.lineItemNo || String((idx + 1) * 10),
        plantCode: l.plantCode || plantCode.trim().toUpperCase(),
        productDescription: l.productDescription,
        qty: String(l.qty),
        descAutoMatched: true,
        matchSource: 'archive',
      }))
    );
  };

  const handleApplyPartySuggestion = (sugg: KnownPartySuggestion) => {
    if (sugg.drCode) setDrCode(sugg.drCode);
    if (sugg.agNo) setAgNo(sugg.agNo);
    if (sugg.posCode) setPosCode(sugg.posCode);
    if (sugg.partyName) {
      setPartyName(sugg.partyName);
      setPartyManuallyEdited(true);
    }
    if (sugg.route) setRoute(sugg.route);
    if (sugg.channel) setChannel(sugg.channel);
    if (sugg.defaultVehicleNo && !vehicleNo.trim() && targetMode !== 'append') {
      setVehicleNo(sugg.defaultVehicleNo);
    }
    if (!salesOrder.trim() && sugg.latestSalesOrder) {
      setSalesOrder(sugg.latestSalesOrder);
    }
    setActivePartyQuery('');
  };

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  const tryAutoFillPartyMeta = (nextDr: string, nextAg: string) => {
    const match = lookupPartyMeta(nextDr, nextAg, cleanedData, archive);
    if (!match) return;
    if (!partyManuallyEdited && !partyName.trim() && match.partyName) {
      setPartyName(match.partyName);
    }
    if (!agNo.trim() && match.agNo) {
      setAgNo(match.agNo);
    }
    if (!drCode.trim() && match.drCode) {
      setDrCode(match.drCode);
    }
    if (!route.trim() && match.route) {
      setRoute(match.route);
    }
    if (!posCode.trim() && match.posCode) {
      setPosCode(match.posCode);
    }
  };

  const handleDrChange = (val: string) => {
    const up = val.toUpperCase();
    setDrCode(up);
    setActivePartyQuery(up);
    tryAutoFillPartyMeta(up, agNo);
  };

  const handlePosChange = (val: string) => {
    const up = val.toUpperCase();
    setPosCode(up);
    setActivePartyQuery(up);
    if (up.trim()) {
      tryAutoFillPartyMeta(up, agNo);
    }
  };

  const handleAgChange = (val: string) => {
    const up = val.toUpperCase();
    setAgNo(up);
    setActivePartyQuery(up);
    tryAutoFillPartyMeta(drCode, up);
  };

  const handleProductCodeChange = (rowId: string, nextCode: string) => {
    const lookup = lookupProductDescription(nextCode, cleanedData, archive);
    setItems((prev) =>
      prev.map((row) => {
        if (row.id !== rowId) return row;
        const shouldAutoDesc = row.descAutoMatched || !row.productDescription.trim();
        return {
          ...row,
          productCode: nextCode,
          productDescription: shouldAutoDesc
            ? lookup.productDescription
            : row.productDescription,
          matchSource: lookup.source,
          descAutoMatched: shouldAutoDesc ? true : row.descAutoMatched,
        };
      })
    );
  };

  const handleDescriptionChange = (rowId: string, nextDesc: string) => {
    setItems((prev) =>
      prev.map((row) =>
        row.id === rowId
          ? {
              ...row,
              productDescription: nextDesc,
              descAutoMatched: nextDesc.trim() === '',
            }
          : row
      )
    );
  };

  const handleAddRow = () => {
    setItems((prev) => [
      ...prev,
      {
        id: `mr_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        productCode: '',
        lineItemNo: String((prev.length + 1) * 10),
        plantCode: plantCode.trim().toUpperCase(),
        productDescription: '',
        qty: '',
        descAutoMatched: true,
        matchSource: 'none',
      },
    ]);
  };

  const handleRemoveRow = (rowId: string) => {
    setItems((prev) => (prev.length <= 1 ? prev : prev.filter((r) => r.id !== rowId)));
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    setFormError('');

    const cleanVeh =
      targetMode === 'append' && activeMatrix
        ? activeMatrix.vehicleNo
        : vehicleNo.trim().toUpperCase();

    if (!cleanVeh) {
      setFormError('Please enter Vehicle / Gaadi Number.');
      return;
    }

    if (channel === 'POS' && !posCode.trim() && !drCode.trim()) {
      setFormError('For POS plan, please enter POS Code or DR Code.');
      return;
    }

    if (!drCode.trim() && !agNo.trim() && !salesOrder.trim() && !partyName.trim()) {
      setFormError('Please enter at least one identifier (DR Code, Agency No, Order No, or Party Name).');
      return;
    }

    const parsedItems = items
      .map((r) => ({
        productCode: r.productCode.trim(),
        lineItemNo: r.lineItemNo.trim() || undefined,
        plantCode: (r.plantCode.trim() || plantCode.trim()).toUpperCase() || undefined,
        productDescription: r.productDescription.trim(),
        qty: Math.max(0, Number(r.qty) || 0),
      }))
      .filter((r) => r.productCode && r.qty > 0);

    if (parsedItems.length === 0) {
      setFormError('Please add at least one Product Code with Quantity greater than 0.');
      return;
    }

    const ok = onSubmit(
      {
        vehicleNo: cleanVeh,
        route: route.trim(),
        agNo: agNo.trim(),
        drCode: drCode.trim().toUpperCase(),
        salesOrder: salesOrder.trim().toUpperCase(),
        partyName: partyName.trim(),
        channel,
        posCode: posCode.trim().toUpperCase(),
        distributionChannel: distributionChannel.trim().toUpperCase() || undefined,
        plantCode: plantCode.trim().toUpperCase() || undefined,
        items: parsedItems,
        syncToPendingList,
      },
      targetMode
    );

    if (ok) {
      onClose();
    }
  };

  const effectiveChannelPreview = formatDispatchChannelLabel(channel, posCode);

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/55 backdrop-blur-[1px] flex items-center justify-center p-4"
      role="dialog"
      aria-modal="true"
    >
      <div className="w-full max-w-4xl bg-white border border-slate-200 rounded-lg shadow-xl overflow-hidden flex flex-col max-h-[92vh]">
        {/* Header */}
        <div className="px-5 py-4 border-b border-slate-200 flex items-start justify-between gap-4 bg-slate-50 shrink-0">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Manual Demand Entry — Missing Pending Order / POS / Open Market
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Agar kisi agency ya party ka order Pending Orders mein nahi mila, toh DR Code, Agency,
              Order No, Product Code aur Quantity manually add karein. Product Description Pending
              Orders se automatic fetch hoga.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close modal"
            className="p-1 text-slate-400 hover:text-slate-700 rounded transition-colors"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-5 overflow-y-auto flex-1 space-y-5">
          {/* Target Mode Switcher (when an active editable truck exists) */}
          {canAppend && activeMatrix && (
            <div className="p-3 bg-indigo-50/70 border border-indigo-200 rounded-md flex flex-wrap items-center justify-between gap-3">
              <div className="text-xs text-indigo-950 font-medium flex items-center gap-2">
                <Truck className="w-4 h-4 text-indigo-700 shrink-0" />
                <span>
                  Active Truck Loaded:{' '}
                  <strong className="font-mono-num">{activeMatrix.vehicleNo}</strong> (
                  {activeMatrix.colorCode})
                </span>
              </div>
              <div className="flex items-center gap-1 p-1 bg-white border border-indigo-200 rounded-md">
                <button
                  type="button"
                  onClick={() => setTargetMode('append')}
                  className={`px-3 py-1 text-xs font-semibold rounded transition-colors whitespace-nowrap ${
                    targetMode === 'append'
                      ? 'bg-indigo-700 text-white'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Add to Active Truck ({activeMatrix.vehicleNo})
                </button>
                <button
                  type="button"
                  onClick={() => setTargetMode('create')}
                  className={`px-3 py-1 text-xs font-semibold rounded transition-colors whitespace-nowrap ${
                    targetMode === 'create'
                      ? 'bg-indigo-700 text-white'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Create New Truck Demand
                </button>
              </div>
            </div>
          )}

          {/* Demand Plan Channel Selection */}
          <div>
            <div className="flex items-center justify-between mb-1.5">
              <span className="text-xs font-semibold uppercase tracking-wide text-slate-600">
                Demand Plan Channel / Market Type
              </span>
              <span className="text-[11px] font-mono-num text-indigo-700 font-semibold">
                Selected: {effectiveChannelPreview}
              </span>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
              {CHANNEL_OPTIONS.map((opt) => {
                const selected = channel === opt.value;
                return (
                  <button
                    key={opt.value}
                    type="button"
                    onClick={() => setChannel(opt.value)}
                    className={`px-3 py-2.5 text-left rounded-md border transition-colors ${
                      selected
                        ? 'bg-blue-50 border-blue-600 ring-1 ring-blue-600'
                        : 'bg-white border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <div className="text-xs font-semibold text-slate-900">{opt.label}</div>
                    <div className="text-[11px] text-slate-500 mt-0.5">{opt.hint}</div>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Vehicle / POS / Party / Order Identity Grid */}
          <datalist id="manual-known-vehicles">
            {knownVehicles.map((v) => (
              <option key={v.vehicleNo} value={v.vehicleNo}>
                {[
                  v.transporterName,
                  v.driverName,
                  v.defaultCapacityMt > 0 ? `${v.defaultCapacityMt}T` : '',
                  v.tripCount > 0 ? `${v.tripCount} trip` : '',
                ]
                  .filter(Boolean)
                  .join(' · ')}
              </option>
            ))}
          </datalist>
          <datalist id="manual-known-dr-codes">
            {knownParties
              .filter((p) => p.drCode)
              .slice(0, 250)
              .map((p) => (
                <option key={`dr_${p.key}`} value={p.drCode}>
                  {`${p.agNo ? `AG ${p.agNo} · ` : ''}${p.partyName}${p.route ? ` (${p.route})` : ''}`}
                </option>
              ))}
          </datalist>
          <datalist id="manual-known-party-names">
            {knownParties.slice(0, 250).map((p) => (
              <option key={`pn_${p.key}`} value={p.partyName}>
                {`${p.agNo ? `AG ${p.agNo} · ` : ''}${p.drCode}${p.route ? ` (${p.route})` : ''}`}
              </option>
            ))}
          </datalist>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Vehicle / Gaadi No *
              </label>
              <input
                type="text"
                list="manual-known-vehicles"
                disabled={targetMode === 'append' && canAppend}
                value={
                  targetMode === 'append' && activeMatrix ? activeMatrix.vehicleNo : vehicleNo
                }
                onChange={(e) => setVehicleNo(e.target.value.toUpperCase())}
                placeholder="e.g. HR38X1446"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md disabled:bg-slate-100 disabled:text-slate-600 focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
              {!(targetMode === 'append' && canAppend) && vehicleSuggestions.length > 0 && (
                <div className="mt-1 flex flex-wrap gap-1">
                  {vehicleSuggestions.slice(0, 3).map((vs) => (
                    <button
                      key={vs.vehicleNo}
                      type="button"
                      onClick={() => setVehicleNo(vs.vehicleNo)}
                      title={`${vs.transporterName || 'Saved Truck'}${
                        vs.defaultCapacityMt > 0 ? ` · ${vs.defaultCapacityMt}T` : ''
                      }${vs.tripCount > 0 ? ` · ${vs.tripCount} trips` : ''}`}
                      className="px-1.5 py-0.5 text-[10px] font-mono-num font-semibold bg-slate-100 hover:bg-blue-50 text-slate-700 hover:text-blue-800 border border-slate-300 rounded"
                    >
                      {vs.vehicleNo}
                      {vs.tripCount > 0 ? ` (${vs.tripCount})` : ''}
                    </button>
                  ))}
                </div>
              )}
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                POS Code {channel === 'POS' ? '(Recommended)' : '(Optional)'}
              </label>
              <input
                type="text"
                value={posCode}
                onChange={(e) => handlePosChange(e.target.value)}
                placeholder="e.g. POS-104"
                className={`w-full px-3 py-2 text-xs font-mono-num uppercase border rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600 ${
                  channel === 'POS'
                    ? 'border-sky-400 bg-sky-50/40'
                    : 'border-slate-300'
                }`}
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                DR Code
              </label>
              <input
                type="text"
                list="manual-known-dr-codes"
                value={drCode}
                onChange={(e) => handleDrChange(e.target.value)}
                placeholder="e.g. DR001122"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Agency (AG No)
              </label>
              <input
                type="text"
                value={agNo}
                onChange={(e) => handleAgChange(e.target.value)}
                placeholder="e.g. 81"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Order No (Sales Order)
              </label>
              <input
                type="text"
                value={salesOrder}
                onChange={(e) => setSalesOrder(e.target.value.toUpperCase())}
                placeholder="e.g. 1200984511 (or MANUAL)"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Route
              </label>
              <input
                type="text"
                value={route}
                onChange={(e) => setRoute(e.target.value)}
                placeholder="e.g. R-1"
                className="w-full px-3 py-2 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Party / Shop Name
              </label>
              <input
                type="text"
                list="manual-known-party-names"
                value={partyName}
                onChange={(e) => {
                  setPartyManuallyEdited(true);
                  setPartyName(e.target.value);
                  setActivePartyQuery(e.target.value);
                }}
                placeholder="Auto-fills if DR / Agency found, or type to pick known party"
                className="w-full px-3 py-2 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Distribution Channel
              </label>
              <datalist id="manual-dist-channels">
                <option value="10">10 - Trade / Dealer</option>
                <option value="20">20 - Institutional / Direct</option>
                <option value="30">30 - POS / Retail</option>
                <option value="TRADE" />
                <option value="INSTITUTIONAL" />
                <option value="OPEN MARKET" />
              </datalist>
              <input
                type="text"
                list="manual-dist-channels"
                value={distributionChannel}
                onChange={(e) => setDistributionChannel(e.target.value.toUpperCase())}
                placeholder="e.g. 10, 20, TRADE"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Default Plant Code
              </label>
              <input
                type="text"
                value={plantCode}
                onChange={(e) => setPlantCode(e.target.value.toUpperCase())}
                placeholder="e.g. 1001"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>
          </div>

          {partySuggestions.length > 0 && (
            <div className="p-2.5 bg-blue-50/70 border border-blue-200 rounded-md">
              <div className="text-[11px] font-semibold text-blue-900 mb-1.5">
                Quick Party Auto-Fill Suggestions (click to populate DR, AG, POS, Route &amp; Party):
              </div>
              <div className="flex flex-wrap gap-1.5">
                {partySuggestions.map((ps) => (
                  <button
                    key={ps.key}
                    type="button"
                    onClick={() => handleApplyPartySuggestion(ps)}
                    className={`px-2 py-1 text-[11px] rounded border text-left transition-colors ${
                      ps.creditBlocked || ps.overdueDays > 0
                        ? 'bg-rose-50 border-rose-300 text-rose-900 hover:bg-rose-100'
                        : 'bg-white border-blue-200 text-slate-800 hover:bg-blue-100'
                    }`}
                  >
                    <span className="font-mono-num font-bold text-blue-800">
                      {ps.agNo ? `AG ${ps.agNo}` : ps.posCode || ps.drCode}
                    </span>
                    {ps.drCode ? (
                      <span className="font-mono-num text-slate-500"> · {ps.drCode}</span>
                    ) : null}
                    <span className="font-medium"> · {ps.partyName}</span>
                    {ps.route ? <span className="text-slate-500"> ({ps.route})</span> : null}
                  </button>
                ))}
              </div>
            </div>
          )}

          {/* Last-Order SKU Memory + Paste VA05 Shortcut */}
          {(lastPartyDispatch || onOpenPasteVa05) && (
            <div className="p-2.5 bg-indigo-50/75 border border-indigo-200 rounded-md flex flex-wrap items-center justify-between gap-2 text-xs">
              {lastPartyDispatch ? (
                <div className="flex flex-wrap items-center gap-2 text-indigo-950">
                  <History className="w-4 h-4 text-indigo-700 shrink-0" />
                  <span>
                    <strong>Last Order Memory:</strong> {lastPartyDispatch.dateLabel}
                    {lastPartyDispatch.vehicleNo ? ` (${lastPartyDispatch.vehicleNo})` : ''} —{' '}
                    <span className="font-mono-num font-semibold">
                      {lastPartyDispatch.lines.length} SKU(s), {lastPartyDispatch.totalBags} bags
                    </span>
                  </span>
                </div>
              ) : (
                <span className="text-[11px] text-indigo-900">
                  SAP VA05 me naya order ban gaya ho to seedhe paste bhi kar sakte hain:
                </span>
              )}
              <div className="flex flex-wrap items-center gap-1.5">
                {lastPartyDispatch && (
                  <button
                    type="button"
                    onClick={handleApplyLastPartyDispatch}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded"
                  >
                    <Sparkles className="w-3 h-3" />
                    1-Click Fill Last SKUs ({lastPartyDispatch.lines.length})
                  </button>
                )}
                {onOpenPasteVa05 && (
                  <button
                    type="button"
                    onClick={() => {
                      onClose();
                      onOpenPasteVa05();
                    }}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-blue-900 bg-white border border-blue-300 hover:bg-blue-50 rounded"
                  >
                    <ClipboardPaste className="w-3 h-3 text-blue-700" />
                    Paste VA05 Row
                  </button>
                )}
              </div>
            </div>
          )}

          {/* Product Lines Table (Auto Product Description Lookup from Pending Orders) */}
          <div className="border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-3.5 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
              <div>
                <div className="text-xs font-semibold text-slate-900 flex items-center gap-1.5">
                  <Sparkles className="w-3.5 h-3.5 text-blue-700" />
                  Product Lines (Product Code → Auto Product Description from Pending Orders)
                </div>
                <div className="text-[11px] text-slate-500">
                  {catalogProducts.length} unique products indexed from Pending Orders &amp; Archive
                </div>
              </div>
              <button
                type="button"
                onClick={handleAddRow}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded-md"
              >
                <Plus className="w-3.5 h-3.5" />
                Add Product Line
              </button>
            </div>

            <datalist id="manual-product-catalog">
              {catalogProducts.map((p) => (
                <option key={p.productCode} value={p.productCode}>
                  {p.productDescription}
                </option>
              ))}
            </datalist>

            <div className="divide-y divide-slate-200">
              {items.map((row, idx) => (
                <div
                  key={row.id}
                  className="p-3 grid grid-cols-1 sm:grid-cols-12 gap-2.5 items-start"
                >
                  <div className="sm:col-span-2">
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">
                      Product Code #{idx + 1} *
                    </label>
                    <input
                      type="text"
                      list="manual-product-catalog"
                      value={row.productCode}
                      onChange={(e) => handleProductCodeChange(row.id, e.target.value)}
                      placeholder="Product Code"
                      className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                    />
                  </div>

                  <div className="sm:col-span-2">
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">
                      Item # (SAP)
                    </label>
                    <input
                      type="text"
                      value={row.lineItemNo}
                      onChange={(e) =>
                        setItems((prev) =>
                          prev.map((r) =>
                            r.id === row.id ? { ...r, lineItemNo: e.target.value.toUpperCase() } : r
                          )
                        )
                      }
                      placeholder="e.g. 10"
                      className="w-full px-2.5 py-1.5 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                    />
                  </div>

                  <div className="sm:col-span-2">
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">
                      Item Plant
                    </label>
                    <input
                      type="text"
                      value={row.plantCode}
                      onChange={(e) =>
                        setItems((prev) =>
                          prev.map((r) =>
                            r.id === row.id ? { ...r, plantCode: e.target.value.toUpperCase() } : r
                          )
                        )
                      }
                      placeholder={plantCode || '1001'}
                      className="w-full px-2.5 py-1.5 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                    />
                  </div>

                  <div className="sm:col-span-3">
                    <div className="flex items-center justify-between mb-1">
                      <label className="text-[11px] font-medium text-slate-600">
                        Product Description
                      </label>
                      {row.matchSource === 'cleaned' && (
                        <span className="text-[10px] font-semibold text-emerald-700">
                          Auto from Pending
                        </span>
                      )}
                      {row.matchSource === 'archive' && (
                        <span className="text-[10px] font-semibold text-blue-700">
                          Auto from Archive
                        </span>
                      )}
                      {row.productCode.trim() && row.matchSource === 'none' && (
                        <span className="text-[10px] text-amber-700">
                          Custom
                        </span>
                      )}
                    </div>
                    <input
                      type="text"
                      value={row.productDescription}
                      onChange={(e) => handleDescriptionChange(row.id, e.target.value)}
                      placeholder="Auto-fills on Product Code match"
                      className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                    />
                  </div>

                  <div className="sm:col-span-2">
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">
                      Quantity *
                    </label>
                    <input
                      type="number"
                      min={1}
                      step={1}
                      value={row.qty}
                      onChange={(e) =>
                        setItems((prev) =>
                          prev.map((r) => (r.id === row.id ? { ...r, qty: e.target.value } : r))
                        )
                      }
                      placeholder="0"
                      className="w-full px-2.5 py-1.5 text-xs text-right font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                    />
                  </div>

                  <div className="sm:col-span-1 pt-5 flex justify-end">
                    <button
                      type="button"
                      disabled={items.length <= 1}
                      onClick={() => handleRemoveRow(row.id)}
                      title="Remove line"
                      className="p-1.5 text-slate-400 hover:text-red-700 hover:bg-red-50 rounded disabled:opacity-30"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>

          {formError && (
            <div className="px-3 py-2 text-xs font-medium text-red-800 bg-red-50 border border-red-200 rounded-md">
              {formError}
            </div>
          )}

          {/* Pending Orders List Sync Option */}
          <label className="flex items-start gap-2.5 p-3 bg-emerald-50/70 border border-emerald-200 rounded-md cursor-pointer select-none">
            <input
              type="checkbox"
              checked={syncToPendingList}
              onChange={(e) => setSyncToPendingList(e.target.checked)}
              className="mt-0.5 rounded border-emerald-400 text-emerald-700 focus:ring-emerald-600"
            />
            <span className="text-xs text-emerald-950">
              <strong className="font-semibold">
                Also add / update in Pending Orders List (Cleaned Data)
              </strong>
              <span className="block text-[11px] text-emerald-800 mt-0.5">
                Checked hone par yeh manual order Cleaned Data (Pending Orders), Remaining Balance aur future demand checks mein bhi reflect hoga (Over-Planned warning nahi aayegi).
              </span>
            </span>
          </label>

          {/* Footer Buttons */}
          <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-slate-100">
            <div className="text-[11px] text-slate-500">
              Manual rows appear across Demand View, Row-Wise, SAP Punch List &amp; Excel exports.
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onClose}
                className="px-4 py-2 text-xs font-medium text-slate-700 border border-slate-300 rounded-md hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                type="submit"
                className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md"
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                {targetMode === 'append' && canAppend
                  ? `Add Lines to ${activeMatrix?.vehicleNo}`
                  : 'Create Manual Demand'}
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
};
