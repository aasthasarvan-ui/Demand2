import React, { useEffect, useMemo, useState } from 'react';
import { CheckCircle2, Plus, Sparkles, Trash2, Truck, X } from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  DemandMatrixData,
  DispatchChannel,
  ManualDemandEntryPayload,
} from '../types/demand';
import {
  formatDispatchChannelLabel,
  getUniqueCatalogProducts,
  lookupPartyMeta,
  lookupProductDescription,
} from '../utils/demandEngine';

interface ManualRowState {
  id: string;
  productCode: string;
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
  defaultVehicleNo?: string;
  defaultRoute?: string;
  defaultChannel?: DispatchChannel;
  defaultPosCode?: string;
  defaultDrCode?: string;
  onClose: () => void;
  onSubmit: (payload: ManualDemandEntryPayload, targetMode: 'create' | 'append') => boolean;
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
  defaultVehicleNo = '',
  defaultRoute = '',
  defaultChannel = 'STANDARD',
  defaultPosCode = '',
  defaultDrCode = '',
  onClose,
  onSubmit,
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
    if (mode === 'append' && activeMatrix?.planChannel) return activeMatrix.planChannel;
    if (initialPartyMatch?.channel) return initialPartyMatch.channel;
    if (isPrefillPos) return 'POS';
    return defaultChannel || 'STANDARD';
  });
  const [vehicleNo, setVehicleNo] = useState(() =>
    (defaultVehicleNo || activeMatrix?.vehicleNo || '').toUpperCase()
  );
  const [posCode, setPosCode] = useState(() =>
    (
      defaultPosCode ||
      (mode === 'append' ? activeMatrix?.posCode || '' : '') ||
      initialPartyMatch?.posCode ||
      (isPrefillPos ? defaultDrCode : '')
    ).toUpperCase()
  );
  const [drCode, setDrCode] = useState(() =>
    (initialPartyMatch?.drCode || (isPrefillPos ? '' : defaultDrCode) || '').toUpperCase()
  );
  const [agNo, setAgNo] = useState(() => initialPartyMatch?.agNo || '');
  const [salesOrder, setSalesOrder] = useState('');
  const [route, setRoute] = useState(() =>
    initialPartyMatch?.route || defaultRoute || (mode === 'append' && activeMatrix?.route && activeMatrix.route !== 'ALL' ? activeMatrix.route : '')
  );
  const [partyName, setPartyName] = useState(() => initialPartyMatch?.partyName || '');
  const [partyManuallyEdited, setPartyManuallyEdited] = useState(false);

  const [items, setItems] = useState<ManualRowState[]>([
    {
      id: `mr_${Date.now()}`,
      productCode: '',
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
    tryAutoFillPartyMeta(up, agNo);
  };

  const handlePosChange = (val: string) => {
    const up = val.toUpperCase();
    setPosCode(up);
    if (up.trim()) {
      tryAutoFillPartyMeta(up, agNo);
    }
  };

  const handleAgChange = (val: string) => {
    const up = val.toUpperCase();
    setAgNo(up);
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
        items: parsedItems,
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
        <div className="px-5 py-4 border-b border-slate-200 flex items-start justify-between gap-4 bg-slate-50">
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

        <form onSubmit={handleSubmit} className="p-5 overflow-y-auto space-y-5">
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
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Vehicle / Gaadi No *
              </label>
              <input
                type="text"
                disabled={targetMode === 'append' && canAppend}
                value={
                  targetMode === 'append' && activeMatrix ? activeMatrix.vehicleNo : vehicleNo
                }
                onChange={(e) => setVehicleNo(e.target.value.toUpperCase())}
                placeholder="e.g. HR38X1446"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md disabled:bg-slate-100 disabled:text-slate-600 focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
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

            <div className="sm:col-span-2">
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Party / Shop Name
              </label>
              <input
                type="text"
                value={partyName}
                onChange={(e) => {
                  setPartyManuallyEdited(true);
                  setPartyName(e.target.value);
                }}
                placeholder="Auto-fills if DR / Agency found, or enter party name"
                className="w-full px-3 py-2 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>
          </div>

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
                  <div className="sm:col-span-3">
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">
                      Product Code #{idx + 1} *
                    </label>
                    <input
                      type="text"
                      list="manual-product-catalog"
                      value={row.productCode}
                      onChange={(e) => handleProductCodeChange(row.id, e.target.value)}
                      placeholder="Type / pick Product Code"
                      className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                    />
                  </div>

                  <div className="sm:col-span-6">
                    <div className="flex items-center justify-between mb-1">
                      <label className="text-[11px] font-medium text-slate-600">
                        Product Description
                      </label>
                      {row.matchSource === 'cleaned' && (
                        <span className="text-[10px] font-semibold text-emerald-700">
                          Auto from Pending Order
                        </span>
                      )}
                      {row.matchSource === 'archive' && (
                        <span className="text-[10px] font-semibold text-blue-700">
                          Auto from Archive
                        </span>
                      )}
                      {row.productCode.trim() && row.matchSource === 'none' && (
                        <span className="text-[10px] text-amber-700">
                          Custom (not in Pending Orders)
                        </span>
                      )}
                    </div>
                    <input
                      type="text"
                      value={row.productDescription}
                      onChange={(e) => handleDescriptionChange(row.id, e.target.value)}
                      placeholder="Auto-fills on Product Code match (editable)"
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
