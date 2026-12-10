import React, { useEffect, useMemo, useState } from 'react';
import { Check, Pencil, X } from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  DemandMatrixData,
  DemandMatrixRow,
  DispatchChannel,
  PartyRouteMasterEntry,
  RowWiseDemandLine,
} from '../types/demand';
import {
  buildKnownPartySuggestions,
  filterPartySuggestions,
  KnownPartySuggestion,
} from '../utils/partyVehicleCatalog';
import { normalizeDateIso } from '../utils/demandEngine';

export interface MatrixRowEditPayload {
  partyName: string;
  agNo: string;
  drCode: string;
  route: string;
  salesOrder: string;
  orderDate: string;
  channel: DispatchChannel;
  posCode: string;
  distributionChannel: string;
  plantCode: string;
  quantities: Record<string, number>;
  lineItemNos: Record<string, string>;
  plantCodes: Record<string, string>;
}

export interface RowWiseLineEditPayload {
  salesOrder: string;
  orderDate: string;
  partyName: string;
  agNo: string;
  drCode: string;
  route: string;
  qty: number;
  channel: DispatchChannel;
  posCode: string;
  distributionChannel: string;
  plantCode: string;
  lineItemNo: string;
  sapObdNo: string;
}

const CHANNEL_OPTIONS: Array<{ value: DispatchChannel; label: string }> = [
  { value: 'STANDARD', label: 'STANDARD' },
  { value: 'POS', label: 'POS COUNTER' },
  { value: 'OPEN_MARKET', label: 'OPEN MARKET' },
  { value: 'SELF_PICKUP', label: 'SELF PICKUP (EX-FACTORY)' },
];

interface EditDemandMatrixRowModalProps {
  open: boolean;
  onClose: () => void;
  matrix: DemandMatrixData;
  rowIndex: number;
  row: DemandMatrixRow;
  cleanedData?: CleanedOrderRow[];
  archive?: ArchiveRecord[];
  partyRouteMaster?: PartyRouteMasterEntry[];
  onSaveRow: (rowIndex: number, payload: MatrixRowEditPayload) => void;
}

export const EditDemandMatrixRowModal: React.FC<EditDemandMatrixRowModalProps> = ({
  open,
  onClose,
  matrix,
  rowIndex,
  row,
  cleanedData = [],
  archive = [],
  partyRouteMaster = [],
  onSaveRow,
}) => {
  const [partyName, setPartyName] = useState(row.partyName || '');
  const [agNo, setAgNo] = useState(row.agNo || '');
  const [drCode, setDrCode] = useState(row.drCode || '');
  const [route, setRoute] = useState(row.route || '');
  const [salesOrder, setSalesOrder] = useState(row.salesOrder || '');
  const [orderDate, setOrderDate] = useState(normalizeDateIso(row.orderDate) || row.orderDate || '');
  const [channel, setChannel] = useState<DispatchChannel>(
    row.channel || matrix.planChannel || 'STANDARD'
  );
  const [posCode, setPosCode] = useState(row.posCode || '');
  const [distributionChannel, setDistributionChannel] = useState(row.distributionChannel || '');
  const [plantCode, setPlantCode] = useState(row.plantCode || '');
  const [quantities, setQuantities] = useState<Record<string, number>>(() => ({
    ...row.quantities,
  }));
  const [lineItemNos, setLineItemNos] = useState<Record<string, string>>(() => ({
    ...(row.lineItemNos || {}),
  }));
  const [plantCodes, setPlantCodes] = useState<Record<string, string>>(() => ({
    ...(row.plantCodes || {}),
  }));
  const [partySearchHint, setPartySearchHint] = useState('');

  const knownParties = useMemo(
    () => buildKnownPartySuggestions(cleanedData, archive, partyRouteMaster),
    [cleanedData, archive, partyRouteMaster]
  );

  const partySuggestions = useMemo(() => {
    const q = partySearchHint.trim();
    if (!q) return [];
    return filterPartySuggestions(knownParties, q, 6);
  }, [knownParties, partySearchHint]);

  const applySuggestedParty = (ps: KnownPartySuggestion) => {
    if (ps.partyName) setPartyName(ps.partyName);
    if (ps.agNo) setAgNo(ps.agNo);
    if (ps.drCode) setDrCode(ps.drCode);
    if (ps.route) setRoute(ps.route);
    if (ps.latestSalesOrder) setSalesOrder(ps.latestSalesOrder);
    if (ps.channel) setChannel(ps.channel);
    if (ps.posCode) setPosCode(ps.posCode);
    setPartySearchHint('');
  };

  useEffect(() => {
    if (!open) return;
    setPartyName(row.partyName || '');
    setAgNo(row.agNo || '');
    setDrCode(row.drCode || '');
    setRoute(row.route || '');
    setSalesOrder(row.salesOrder || '');
    setOrderDate(normalizeDateIso(row.orderDate) || row.orderDate || '');
    setChannel(row.channel || matrix.planChannel || 'STANDARD');
    setPosCode(row.posCode || '');
    setDistributionChannel(row.distributionChannel || '');
    setPlantCode(row.plantCode || '');
    setQuantities({ ...row.quantities });
    setLineItemNos({ ...(row.lineItemNos || {}) });
    setPlantCodes({ ...(row.plantCodes || {}) });
  }, [open, row, rowIndex, matrix.planChannel]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open) return null;

  const rowTotal = matrix.products.reduce(
    (sum, prod) => sum + Math.max(0, Number(quantities[prod.key]) || 0),
    0
  );

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanQuantities: Record<string, number> = {};
    const cleanLineItems: Record<string, string> = {};
    const cleanPlantCodes: Record<string, string> = {};
    for (const prod of matrix.products) {
      cleanQuantities[prod.key] = Math.max(0, Number(quantities[prod.key]) || 0);
      const li = (lineItemNos[prod.key] || '').trim();
      if (li) cleanLineItems[prod.key] = li;
      const pl = (plantCodes[prod.key] || '').trim().toUpperCase();
      if (pl) cleanPlantCodes[prod.key] = pl;
    }
    onSaveRow(rowIndex, {
      partyName: partyName.trim() || row.partyName,
      agNo: agNo.trim().toUpperCase(),
      drCode: drCode.trim().toUpperCase(),
      route: route.trim().toUpperCase(),
      salesOrder: salesOrder.trim().toUpperCase(),
      orderDate: normalizeDateIso(orderDate) || orderDate.trim(),
      channel,
      posCode: channel === 'POS' ? posCode.trim().toUpperCase() : '',
      distributionChannel: distributionChannel.trim().toUpperCase(),
      plantCode: plantCode.trim().toUpperCase(),
      quantities: cleanQuantities,
      lineItemNos: cleanLineItems,
      plantCodes: cleanPlantCodes,
    });
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/55 flex items-center justify-center p-4 no-print">
      <div className="bg-white border border-slate-200 rounded-lg shadow-xl max-w-2xl w-full max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-3 shrink-0">
          <div className="flex items-center gap-2">
            <Pencil className="w-4 h-4 text-blue-700 shrink-0" />
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                Edit Demand Line #{rowIndex + 1} — {matrix.vehicleNo} ({matrix.colorCode})
              </h2>
              <p className="text-[11px] text-slate-500">
                Demand ID: <span className="font-mono-num font-medium">{matrix.demandId}</span> · Total Line Qty:{' '}
                <strong className="font-mono-num text-slate-900">{rowTotal}</strong>
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close line editor"
            className="p-1 text-slate-400 hover:text-slate-700 rounded"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-5 space-y-4 overflow-y-auto flex-1 text-xs">
          <datalist id="edit-row-known-parties">
            {knownParties.slice(0, 250).map((p) => (
              <option key={`erp_${p.key}`} value={p.partyName}>
                {`${p.agNo ? `AG ${p.agNo} · ` : ''}${p.drCode}${p.route ? ` (${p.route})` : ''}`}
              </option>
            ))}
          </datalist>
          <datalist id="edit-row-known-drs">
            {knownParties
              .filter((p) => p.drCode)
              .slice(0, 250)
              .map((p) => (
                <option key={`erd_${p.key}`} value={p.drCode}>
                  {`${p.agNo ? `AG ${p.agNo} · ` : ''}${p.partyName}`}
                </option>
              ))}
          </datalist>
          <datalist id="edit-row-known-sos">
            {knownParties
              .filter((p) => p.latestSalesOrder)
              .slice(0, 250)
              .map((p) => (
                <option key={`ers_${p.key}`} value={p.latestSalesOrder}>
                  {`${p.partyName}${p.agNo ? ` (AG ${p.agNo})` : ''}`}
                </option>
              ))}
          </datalist>

          {partySuggestions.length > 0 && (
            <div className="p-2 bg-blue-50 border border-blue-200 rounded-md">
              <div className="text-[10px] font-semibold text-blue-900 mb-1">
                Populated Party Suggestions (click to autofill Party, AG, DR, SO &amp; Route):
              </div>
              <div className="flex flex-wrap gap-1">
                {partySuggestions.map((ps) => (
                  <button
                    key={ps.key}
                    type="button"
                    onClick={() => applySuggestedParty(ps)}
                    className="px-2 py-0.5 text-[11px] bg-white hover:bg-blue-100 border border-blue-200 rounded text-slate-800"
                  >
                    <strong className="font-mono-num text-blue-800">
                      {ps.agNo ? `AG ${ps.agNo}` : ps.drCode}
                    </strong>{' '}
                    · {ps.partyName}
                    {ps.route ? ` (${ps.route})` : ''}
                  </button>
                ))}
              </div>
            </div>
          )}

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div className="sm:col-span-2">
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Party Name
              </label>
              <input
                type="text"
                required
                list="edit-row-known-parties"
                value={partyName}
                onChange={(e) => {
                  setPartyName(e.target.value);
                  setPartySearchHint(e.target.value);
                }}
                className="w-full px-3 py-2 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Sales Order (SO No)
              </label>
              <input
                type="text"
                list="edit-row-known-sos"
                value={salesOrder}
                onChange={(e) => {
                  const up = e.target.value.toUpperCase();
                  setSalesOrder(up);
                  setPartySearchHint(up);
                }}
                placeholder="e.g. 201458901"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Sales Order Date (SO Date)
              </label>
              <input
                type="date"
                value={orderDate}
                onChange={(e) => setOrderDate(e.target.value)}
                className="w-full px-3 py-2 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Route
              </label>
              <input
                type="text"
                value={route}
                onChange={(e) => setRoute(e.target.value.toUpperCase())}
                placeholder="e.g. R01"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Agency No (AG No)
              </label>
              <input
                type="text"
                value={agNo}
                onChange={(e) => {
                  const up = e.target.value.toUpperCase();
                  setAgNo(up);
                  setPartySearchHint(up);
                }}
                placeholder="e.g. 81"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                DR Code
              </label>
              <input
                type="text"
                list="edit-row-known-drs"
                value={drCode}
                onChange={(e) => {
                  const up = e.target.value.toUpperCase();
                  setDrCode(up);
                  setPartySearchHint(up);
                }}
                placeholder="e.g. DR1045"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Dispatch Channel
              </label>
              <select
                value={channel}
                onChange={(e) => setChannel(e.target.value as DispatchChannel)}
                className="w-full px-3 py-2 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              >
                {CHANNEL_OPTIONS.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    {opt.label}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                POS Code (If Channel = POS)
              </label>
              <input
                type="text"
                disabled={channel !== 'POS'}
                value={posCode}
                onChange={(e) => setPosCode(e.target.value.toUpperCase())}
                placeholder={channel === 'POS' ? 'e.g. POS1717' : 'Only for POS channel'}
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600 disabled:bg-slate-100 disabled:text-slate-400"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Distribution Channel (Dist. Chl)
              </label>
              <datalist id="edit-row-dist-channels">
                <option value="10">10 - Trade / Dealer</option>
                <option value="20">20 - Institutional / Direct</option>
                <option value="30">30 - POS / Retail</option>
                <option value="TRADE" />
                <option value="INSTITUTIONAL" />
                <option value="OPEN MARKET" />
              </datalist>
              <input
                type="text"
                list="edit-row-dist-channels"
                value={distributionChannel}
                onChange={(e) => setDistributionChannel(e.target.value.toUpperCase())}
                placeholder="e.g. 10, 20, TRADE"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Order / Default Plant Code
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

          <div className="border-t border-slate-200 pt-3 space-y-2">
            <div className="flex items-center justify-between">
              <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-600">
                SKU Quantities, Item # &amp; Plant ({matrix.products.length} products)
              </span>
              <span className="text-[11px] font-mono-num font-semibold text-blue-700">
                Line Total: {rowTotal} bags
              </span>
            </div>
            <div className="max-h-56 overflow-y-auto border border-slate-200 rounded-md divide-y divide-slate-100">
              {matrix.products.map((prod) => {
                const q = quantities[prod.key] ?? 0;
                const li = lineItemNos[prod.key] || '';
                const pl = plantCodes[prod.key] || '';
                return (
                  <div
                    key={prod.key}
                    className="px-3 py-2 flex items-center justify-between gap-2 hover:bg-slate-50"
                  >
                    <div className="min-w-0 flex-1">
                      <div className="font-medium text-slate-900 truncate">
                        {prod.productDescription}
                      </div>
                      <div className="text-[11px] font-mono-num text-slate-500">
                        {prod.materialCode}
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <input
                        type="text"
                        value={li}
                        onChange={(e) =>
                          setLineItemNos((prev) => ({
                            ...prev,
                            [prod.key]: e.target.value.toUpperCase(),
                          }))
                        }
                        placeholder="Item #"
                        title="SAP Sales Order Line Item No (e.g. 10, 20)"
                        className="w-16 px-1.5 py-1.5 text-xs font-mono-num text-center uppercase border border-slate-300 rounded bg-white focus:outline-none focus:ring-2 focus:ring-blue-600"
                      />
                      <input
                        type="text"
                        value={pl}
                        onChange={(e) =>
                          setPlantCodes((prev) => ({
                            ...prev,
                            [prod.key]: e.target.value.toUpperCase(),
                          }))
                        }
                        placeholder="Plant"
                        title="SAP Delivering Plant Code (e.g. 1001)"
                        className="w-16 px-1.5 py-1.5 text-xs font-mono-num text-center uppercase border border-slate-300 rounded bg-white focus:outline-none focus:ring-2 focus:ring-blue-600"
                      />
                      <input
                        type="number"
                        min={0}
                        value={q}
                        onChange={(e) => {
                          const val = Math.max(0, Number(e.target.value) || 0);
                          setQuantities((prev) => ({
                            ...prev,
                            [prod.key]: val,
                          }));
                        }}
                        className="w-20 px-2 py-1.5 text-xs font-mono-num text-right border border-slate-300 rounded bg-white focus:outline-none focus:ring-2 focus:ring-blue-600"
                      />
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          <div className="pt-3 border-t border-slate-200 flex items-center justify-end gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
            >
              Cancel
            </button>
            <button
              type="submit"
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
            >
              <Check className="w-3.5 h-3.5" />
              Save Line Changes
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};

interface EditRowWiseLineModalProps {
  open: boolean;
  onClose: () => void;
  line: RowWiseDemandLine;
  cleanedData?: CleanedOrderRow[];
  archive?: ArchiveRecord[];
  partyRouteMaster?: PartyRouteMasterEntry[];
  onSaveLine: (originalLine: RowWiseDemandLine, payload: RowWiseLineEditPayload) => void;
}

export const EditRowWiseLineModal: React.FC<EditRowWiseLineModalProps> = ({
  open,
  onClose,
  line,
  cleanedData = [],
  archive = [],
  partyRouteMaster = [],
  onSaveLine,
}) => {
  const [salesOrder, setSalesOrder] = useState(line.salesOrder || '');
  const [orderDate, setOrderDate] = useState(normalizeDateIso(line.orderDate) || line.orderDate || '');
  const [partyName, setPartyName] = useState(line.partyName || '');
  const [agNo, setAgNo] = useState(line.agNo || '');
  const [drCode, setDrCode] = useState(line.drCode || '');
  const [route, setRoute] = useState(line.route || '');
  const [qty, setQty] = useState<number>(Number(line.qty) || 0);
  const [channel, setChannel] = useState<DispatchChannel>(line.channel || 'STANDARD');
  const [posCode, setPosCode] = useState(line.posCode || '');
  const [distributionChannel, setDistributionChannel] = useState(line.distributionChannel || '');
  const [plantCode, setPlantCode] = useState(line.plantCode || '');
  const [lineItemNo, setLineItemNo] = useState(line.lineItemNo || '');
  const [sapObdNo, setSapObdNo] = useState(line.sapObdNo || '');
  const [partySearchHint, setPartySearchHint] = useState('');

  const knownParties = useMemo(
    () => buildKnownPartySuggestions(cleanedData, archive, partyRouteMaster),
    [cleanedData, archive, partyRouteMaster]
  );

  const partySuggestions = useMemo(() => {
    const q = partySearchHint.trim();
    if (!q) return [];
    return filterPartySuggestions(knownParties, q, 5);
  }, [knownParties, partySearchHint]);

  const applySuggestedParty = (ps: KnownPartySuggestion) => {
    if (ps.partyName) setPartyName(ps.partyName);
    if (ps.agNo) setAgNo(ps.agNo);
    if (ps.drCode) setDrCode(ps.drCode);
    if (ps.route) setRoute(ps.route);
    if (ps.latestSalesOrder) setSalesOrder(ps.latestSalesOrder);
    if (ps.channel) setChannel(ps.channel);
    if (ps.posCode) setPosCode(ps.posCode);
    setPartySearchHint('');
  };

  useEffect(() => {
    if (!open) return;
    setSalesOrder(line.salesOrder || '');
    setOrderDate(normalizeDateIso(line.orderDate) || line.orderDate || '');
    setPartyName(line.partyName || '');
    setAgNo(line.agNo || '');
    setDrCode(line.drCode || '');
    setRoute(line.route || '');
    setQty(Number(line.qty) || 0);
    setChannel(line.channel || 'STANDARD');
    setPosCode(line.posCode || '');
    setDistributionChannel(line.distributionChannel || '');
    setPlantCode(line.plantCode || '');
    setLineItemNo(line.lineItemNo || '');
    setSapObdNo(line.sapObdNo || '');
  }, [open, line]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open) return null;

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    onSaveLine(line, {
      salesOrder: salesOrder.trim().toUpperCase(),
      orderDate: normalizeDateIso(orderDate) || orderDate.trim(),
      partyName: partyName.trim() || line.partyName,
      agNo: agNo.trim().toUpperCase(),
      drCode: drCode.trim().toUpperCase(),
      route: route.trim().toUpperCase(),
      qty: Math.max(0, Number(qty) || 0),
      channel,
      posCode: channel === 'POS' ? posCode.trim().toUpperCase() : '',
      distributionChannel: distributionChannel.trim().toUpperCase(),
      plantCode: plantCode.trim().toUpperCase(),
      lineItemNo: lineItemNo.trim(),
      sapObdNo: sapObdNo.trim().toUpperCase(),
    });
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/55 flex items-center justify-center p-4 no-print">
      <div className="bg-white border border-slate-200 rounded-lg shadow-xl max-w-lg w-full max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-3 shrink-0">
          <div className="flex items-center gap-2">
            <Pencil className="w-4 h-4 text-blue-700 shrink-0" />
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                Edit Row-Wise Demand Line — {line.vehicleNo} ({line.colorCode})
              </h2>
              <p className="text-[11px] text-slate-500">
                {line.productDescription} ·{' '}
                <span className="font-mono-num">{line.materialCode}</span>
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close row-wise line editor"
            className="p-1 text-slate-400 hover:text-slate-700 rounded"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-5 space-y-4 overflow-y-auto flex-1 text-xs">
          <datalist id="edit-rw-known-parties">
            {knownParties.slice(0, 250).map((p) => (
              <option key={`rwp_${p.key}`} value={p.partyName}>
                {`${p.agNo ? `AG ${p.agNo} · ` : ''}${p.drCode}${p.route ? ` (${p.route})` : ''}`}
              </option>
            ))}
          </datalist>
          <datalist id="edit-rw-known-drs">
            {knownParties
              .filter((p) => p.drCode)
              .slice(0, 250)
              .map((p) => (
                <option key={`rwd_${p.key}`} value={p.drCode}>
                  {`${p.agNo ? `AG ${p.agNo} · ` : ''}${p.partyName}`}
                </option>
              ))}
          </datalist>

          {partySuggestions.length > 0 && (
            <div className="p-2 bg-blue-50 border border-blue-200 rounded-md">
              <div className="text-[10px] font-semibold text-blue-900 mb-1">
                Quick Party Auto-Fill Suggestions:
              </div>
              <div className="flex flex-wrap gap-1">
                {partySuggestions.map((ps) => (
                  <button
                    key={ps.key}
                    type="button"
                    onClick={() => applySuggestedParty(ps)}
                    className="px-2 py-0.5 text-[11px] bg-white hover:bg-blue-100 border border-blue-200 rounded text-slate-800"
                  >
                    <strong className="font-mono-num text-blue-800">
                      {ps.agNo ? `AG ${ps.agNo}` : ps.drCode}
                    </strong>{' '}
                    · {ps.partyName}
                  </button>
                ))}
              </div>
            </div>
          )}

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div className="sm:col-span-2">
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Party Name
              </label>
              <input
                type="text"
                required
                list="edit-rw-known-parties"
                value={partyName}
                onChange={(e) => {
                  setPartyName(e.target.value);
                  setPartySearchHint(e.target.value);
                }}
                className="w-full px-3 py-2 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Sales Order (SO No)
              </label>
              <input
                type="text"
                value={salesOrder}
                onChange={(e) => {
                  const up = e.target.value.toUpperCase();
                  setSalesOrder(up);
                  setPartySearchHint(up);
                }}
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Sales Order Date (SO Date)
              </label>
              <input
                type="date"
                value={orderDate}
                onChange={(e) => setOrderDate(e.target.value)}
                className="w-full px-3 py-2 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Quantity (0 = remove line)
              </label>
              <input
                type="number"
                min={0}
                value={qty}
                onChange={(e) => setQty(Math.max(0, Number(e.target.value) || 0))}
                className="w-full px-3 py-2 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Agency No (AG No)
              </label>
              <input
                type="text"
                value={agNo}
                onChange={(e) => {
                  const up = e.target.value.toUpperCase();
                  setAgNo(up);
                  setPartySearchHint(up);
                }}
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                DR Code
              </label>
              <input
                type="text"
                list="edit-rw-known-drs"
                value={drCode}
                onChange={(e) => {
                  const up = e.target.value.toUpperCase();
                  setDrCode(up);
                  setPartySearchHint(up);
                }}
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Route
              </label>
              <input
                type="text"
                value={route}
                onChange={(e) => setRoute(e.target.value.toUpperCase())}
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                SAP OBD No
              </label>
              <input
                type="text"
                value={sapObdNo}
                onChange={(e) => setSapObdNo(e.target.value.toUpperCase())}
                placeholder="Optional OBD No"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Dispatch Channel
              </label>
              <select
                value={channel}
                onChange={(e) => setChannel(e.target.value as DispatchChannel)}
                className="w-full px-3 py-2 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              >
                {CHANNEL_OPTIONS.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    {opt.label}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                POS Code (If Channel = POS)
              </label>
              <input
                type="text"
                disabled={channel !== 'POS'}
                value={posCode}
                onChange={(e) => setPosCode(e.target.value.toUpperCase())}
                placeholder={channel === 'POS' ? 'e.g. POS1717' : 'Only for POS channel'}
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600 disabled:bg-slate-100 disabled:text-slate-400"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                Distribution Channel
              </label>
              <input
                type="text"
                list="edit-rw-dist-channels"
                value={distributionChannel}
                onChange={(e) => setDistributionChannel(e.target.value.toUpperCase())}
                placeholder="e.g. 10, 20, TRADE"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
              <datalist id="edit-rw-dist-channels">
                <option value="10" />
                <option value="20" />
                <option value="30" />
                <option value="TRADE" />
                <option value="INSTITUTIONAL" />
              </datalist>
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                SAP Line Item #
              </label>
              <input
                type="text"
                value={lineItemNo}
                onChange={(e) => setLineItemNo(e.target.value.toUpperCase())}
                placeholder="e.g. 10, 20"
                className="w-full px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>

            <div>
              <label className="block text-[11px] font-medium text-slate-700 mb-1">
                SAP Plant Code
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

          <div className="pt-3 border-t border-slate-200 flex items-center justify-end gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
            >
              Cancel
            </button>
            <button
              type="submit"
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
            >
              <Check className="w-3.5 h-3.5" />
              Save Changes
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
