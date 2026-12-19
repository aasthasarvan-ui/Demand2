import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowUpRight,
  Building2,
  Calendar,
  CheckCircle2,
  ClipboardCopy,
  Download,
  FileSpreadsheet,
  Filter,
  Layers,
  Package,
  Printer,
  RotateCcw,
  Search,
  ShieldCheck,
  UserCheck,
  Users,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  DemandLogisticsMeta,
  DetailedMisFilter,
  DetailedMisViewId,
  Full360RecoCategory,
  Full360RecoLineItem,
  PartyRouteMasterEntry,
  PersistedSapBillingRecoSnapshot,
  SapBillingPlantSyncItem,
  ToastNotice,
  VehicleDirectoryEntry,
} from '../types/demand';
import {
  buildDefaultDetailedMisFilter,
  buildDetailedMisAndFullReco,
} from '../utils/detailedMisEngine';
import { exportDetailedMisWorkbook } from '../utils/detailedMisExport';
import { formatDisplayDate } from '../utils/demandEngine';
import { copyTextToClipboard } from '../utils/clipboard';

interface DetailedMisAndRecoPanelProps {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  partyRouteMaster: PartyRouteMasterEntry[];
  sapRecoSnapshot: PersistedSapBillingRecoSnapshot | null;
  sapKeepDemandKeys?: string[];
  vehicleDirectory?: VehicleDirectoryEntry[];
  defaultBagWeightKg: number;
  mode: 'detailed_mis' | 'full_reco_360';
  onLoadDemand: (demandId: string) => void;
  onOpenVl06oReco?: () => void;
  onOpenMasterSheet?: () => void;
  onOpenRemainingBalance?: () => void;
  onSyncSapPlants?: (items: SapBillingPlantSyncItem[]) => void;
  onToast: (tone: ToastNotice['type'], title: string, message?: string) => void;
}

type RecoCategoryFilter =
  | 'ALL'
  | 'DISCREPANCY'
  | 'SHORT_OVER'
  | 'UNBILLED_TRUCK'
  | 'PLANNED_PENDING'
  | 'OPEN_PENDING'
  | 'EXTRA_SAP'
  | 'VEH_SWAP'
  | 'PLANT_SHIFT'
  | 'HOLD_CF'
  | 'CREDIT_BLOCK'
  | 'KEEP_NOTE'
  | 'OK_MATCHED';

const MIS_VIEWS: Array<{
  id: DetailedMisViewId;
  label: string;
  icon: React.ComponentType<{ className?: string }>;
}> = [
  { id: 'full_reco_360', label: '360° Full Reco', icon: ShieldCheck },
  { id: 'date_wise', label: 'Date-Wise Daily', icon: Calendar },
  { id: 'party_date', label: 'Party × Date', icon: Users },
  { id: 'salesman_wise', label: 'Salesman-Wise', icon: UserCheck },
  { id: 'sales_manager_wise', label: 'Sales Manager', icon: Users },
  { id: 'channel_plant', label: 'Channel × Plant', icon: Building2 },
  { id: 'product_wise', label: 'Product / SKU', icon: Package },
];

const RECO_CATEGORY_LABEL: Record<Full360RecoCategory, { text: string; tone: string }> = {
  OK_EXACT: { text: 'Exact OK', tone: 'text-emerald-700 bg-emerald-50 border-emerald-200' },
  OK_ATP_SPLIT: { text: 'ATP Split OK', tone: 'text-teal-700 bg-teal-50 border-teal-200' },
  OPEN_PENDING: { text: 'Open Unplanned', tone: 'text-slate-700 bg-slate-100 border-slate-200' },
  PLANNED_PENDING_OBD: { text: 'Pending OBD', tone: 'text-amber-800 bg-amber-50 border-amber-200' },
  CARRY_FORWARD_HOLD: { text: 'Hold / CF', tone: 'text-indigo-700 bg-indigo-50 border-indigo-200' },
  SHORT_BILLED: { text: 'Short Billed', tone: 'text-rose-700 bg-rose-50 border-rose-200' },
  OVER_BILLED: { text: 'Over Billed', tone: 'text-orange-700 bg-orange-50 border-orange-200' },
  UNBILLED_IN_TRUCK: { text: 'Unbilled in Truck', tone: 'text-rose-800 bg-rose-50 border-rose-300' },
  EXTRA_UNPLANNED_SAP: { text: 'Extra SAP Row', tone: 'text-purple-800 bg-purple-50 border-purple-200' },
  VEHICLE_SWAP: { text: 'Gaadi Swap', tone: 'text-amber-800 bg-amber-50 border-amber-300' },
  PLANT_SHIFT: { text: 'Plant Shift', tone: 'text-indigo-800 bg-indigo-50 border-indigo-200' },
  OVER_PLANNED: { text: 'Over Planned', tone: 'text-rose-800 bg-rose-50 border-rose-200' },
  CREDIT_BLOCKED: { text: 'Credit Block', tone: 'text-red-800 bg-red-50 border-red-200' },
  KEEP_DEMAND_SAP_NOTE: { text: 'SAP Note Pending', tone: 'text-sky-800 bg-sky-50 border-sky-200' },
};

const formatInr = (val: number): string =>
  val > 0 ? `₹${Math.round(val).toLocaleString('en-IN')}` : '—';

export const DetailedMisAndRecoPanel: React.FC<DetailedMisAndRecoPanelProps> = ({
  cleanedData,
  archive,
  demandMeta,
  partyRouteMaster,
  sapRecoSnapshot,
  sapKeepDemandKeys,
  vehicleDirectory,
  defaultBagWeightKg,
  mode,
  onLoadDemand,
  onOpenVl06oReco,
  onOpenMasterSheet,
  onOpenRemainingBalance,
  onSyncSapPlants,
  onToast,
}) => {
  const [activeView, setActiveView] = useState<DetailedMisViewId>(() =>
    mode === 'full_reco_360' ? 'full_reco_360' : 'party_date'
  );
  const [filters, setFilters] = useState<DetailedMisFilter>(() =>
    buildDefaultDetailedMisFilter()
  );
  const [recoFilter, setRecoFilter] = useState<RecoCategoryFilter>('ALL');
  const [exporting, setExporting] = useState(false);

  useEffect(() => {
    setActiveView(mode === 'full_reco_360' ? 'full_reco_360' : 'party_date');
  }, [mode]);

  const effectiveKeepKeys = useMemo(() => {
    if (sapKeepDemandKeys && sapKeepDemandKeys.length > 0) return sapKeepDemandKeys;
    try {
      const raw = localStorage.getItem('sap_vl06o_kept_demand_audit_v1');
      if (!raw) return [];
      const parsed = JSON.parse(raw);
      return Array.isArray(parsed) ? parsed.filter((x): x is string => typeof x === 'string') : [];
    } catch {
      return [];
    }
  }, [sapKeepDemandKeys, sapRecoSnapshot?.savedAtIso]);

  const bundle = useMemo(
    () =>
      buildDetailedMisAndFullReco({
        cleanedData,
        archive,
        demandMeta,
        partyRouteMaster,
        sapRecoSnapshot,
        sapKeepDemandKeys: effectiveKeepKeys,
        vehicleDirectory,
        filters,
        defaultBagWeightKg,
      }),
    [
      cleanedData,
      archive,
      demandMeta,
      partyRouteMaster,
      sapRecoSnapshot,
      effectiveKeepKeys,
      vehicleDirectory,
      filters,
      defaultBagWeightKg,
    ]
  );

  // Reco category counts
  const recoCounts = useMemo(() => {
    const counts = {
      all: bundle.full360Reco.items.length,
      discrepancy: 0,
      shortOver: 0,
      unbilledTruck: 0,
      plannedPending: 0,
      openPending: 0,
      extraSap: 0,
      vehSwap: 0,
      plantShift: 0,
      holdCf: 0,
      creditBlock: 0,
      keepNote: 0,
      okMatched: 0,
    };
    for (const item of bundle.full360Reco.items) {
      if (item.isDiscrepancy) counts.discrepancy += 1;
      if (item.plantMismatch || item.category === 'PLANT_SHIFT') counts.plantShift += 1;
      if (item.category === 'SHORT_BILLED' || item.category === 'OVER_BILLED' || item.category === 'OVER_PLANNED') {
        counts.shortOver += 1;
      } else if (item.category === 'UNBILLED_IN_TRUCK') counts.unbilledTruck += 1;
      else if (item.category === 'PLANNED_PENDING_OBD') counts.plannedPending += 1;
      else if (item.category === 'OPEN_PENDING') counts.openPending += 1;
      else if (item.category === 'EXTRA_UNPLANNED_SAP') counts.extraSap += 1;
      else if (item.category === 'VEHICLE_SWAP') counts.vehSwap += 1;
      else if (item.category === 'CARRY_FORWARD_HOLD') counts.holdCf += 1;
      else if (item.category === 'CREDIT_BLOCKED') counts.creditBlock += 1;
      else if (item.category === 'KEEP_DEMAND_SAP_NOTE') counts.keepNote += 1;
      else if (item.category === 'OK_EXACT' || item.category === 'OK_ATP_SPLIT') counts.okMatched += 1;
    }
    return counts;
  }, [bundle.full360Reco.items]);

  const visibleRecoItems = useMemo(() => {
    return bundle.full360Reco.items.filter((it) => {
      switch (recoFilter) {
        case 'DISCREPANCY':
          return it.isDiscrepancy;
        case 'SHORT_OVER':
          return (
            it.category === 'SHORT_BILLED' ||
            it.category === 'OVER_BILLED' ||
            it.category === 'OVER_PLANNED'
          );
        case 'UNBILLED_TRUCK':
          return it.category === 'UNBILLED_IN_TRUCK';
        case 'PLANNED_PENDING':
          return it.category === 'PLANNED_PENDING_OBD';
        case 'OPEN_PENDING':
          return it.category === 'OPEN_PENDING';
        case 'EXTRA_SAP':
          return it.category === 'EXTRA_UNPLANNED_SAP';
        case 'VEH_SWAP':
          return it.category === 'VEHICLE_SWAP';
        case 'PLANT_SHIFT':
          return Boolean(it.plantMismatch || it.category === 'PLANT_SHIFT');
        case 'HOLD_CF':
          return it.category === 'CARRY_FORWARD_HOLD';
        case 'CREDIT_BLOCK':
          return it.category === 'CREDIT_BLOCKED';
        case 'KEEP_NOTE':
          return it.category === 'KEEP_DEMAND_SAP_NOTE';
        case 'OK_MATCHED':
          return it.category === 'OK_EXACT' || it.category === 'OK_ATP_SPLIT';
        default:
          return true;
      }
    });
  }, [bundle.full360Reco.items, recoFilter]);

  const plantSyncItems = useMemo<SapBillingPlantSyncItem[]>(() => {
    return bundle.full360Reco.items
      .filter((it) => Boolean(it.plantMismatch && it.sapPlantCode))
      .map((it) => ({
        demandId: it.demandId || undefined,
        salesOrder: it.salesOrder || undefined,
        drCode: it.drCode || undefined,
        materialCode: it.materialCode || undefined,
        plantCode: it.sapPlantCode!,
      }));
  }, [bundle.full360Reco.items]);

  const filterLabel = useMemo(() => {
    const parts: string[] = [];
    if (filters.dateMode === 'SINGLE' && filters.singleDateIso) {
      parts.push(formatDisplayDate(filters.singleDateIso));
    } else if (filters.dateMode === 'MONTH' && filters.monthKey) {
      parts.push(filters.monthKey);
    } else if (filters.dateMode === 'RANGE' && (filters.fromDateIso || filters.toDateIso)) {
      parts.push(`${filters.fromDateIso || '...'} to ${filters.toDateIso || '...'}`);
    } else {
      parts.push('All Dates');
    }
    if (filters.plantFilter !== 'ALL') parts.push(`Plant ${filters.plantFilter}`);
    if (filters.distChannelFilter !== 'ALL') parts.push(`DC ${filters.distChannelFilter}`);
    if (filters.routeFilter !== 'ALL') parts.push(filters.routeFilter);
    if (filters.salesManagerFilter !== 'ALL') parts.push(`Mgr: ${filters.salesManagerFilter}`);
    if (filters.salesmanFilter !== 'ALL') parts.push(`SM: ${filters.salesmanFilter}`);
    return parts.join(' | ');
  }, [filters]);

  const hasActiveFilters =
    filters.dateMode !== 'ALL' ||
    filters.plantFilter !== 'ALL' ||
    filters.distChannelFilter !== 'ALL' ||
    filters.routeFilter !== 'ALL' ||
    filters.salesManagerFilter !== 'ALL' ||
    filters.salesmanFilter !== 'ALL' ||
    filters.searchQuery.trim() !== '';

  const handleResetFilters = () => {
    setFilters(buildDefaultDetailedMisFilter());
    setRecoFilter('ALL');
  };

  const handleExportWorkbook = async () => {
    try {
      setExporting(true);
      await exportDetailedMisWorkbook(bundle, filterLabel);
      onToast('success', '7-Sheet Excel Exported', `Saved MIS & 360° Reconciliation (${filterLabel}).`);
    } catch (err) {
      onToast('error', 'Excel Export Failed', err instanceof Error ? err.message : 'Unable to export workbook.');
    } finally {
      setExporting(false);
    }
  };

  const handleCopyActiveTsv = () => {
    let lines: string[] = [];
    if (activeView === 'full_reco_360') {
      lines.push(
        [
          'Category',
          'Status',
          'Date',
          'Demand ID',
          'Gaadi',
          'SAP Gaadi',
          'OBD',
          'SO',
          'DR Code',
          'Party',
          'Route',
          'Plant',
          'Dist Ch',
          'Salesman',
          'Sales Manager',
          'SKU',
          'Product',
          'SAP Open',
          'Planned',
          'Billed',
          'Rem Bal',
          'Diff',
          'Diagnosis',
          'Suggested Fix',
        ].join('\t')
      );
      visibleRecoItems.forEach((it) => {
        lines.push(
          [
            it.category,
            it.isDiscrepancy ? 'ACTION' : 'OK',
            it.dateIso,
            it.demandId || '-',
            it.vehicleNo || '-',
            it.sapVehicleNo || '-',
            it.obdNo || '-',
            it.salesOrder || '-',
            it.drCode || '-',
            it.partyName || '-',
            it.route || '-',
            it.plantCode || '-',
            it.distributionChannelLabel || '-',
            it.salesman,
            it.salesManager,
            it.materialCode || '-',
            it.productDescription || '-',
            it.sapOpenQty,
            it.plannedQty,
            it.actualBilledQty,
            it.remainingBalanceQty,
            it.varianceQty,
            it.diagnosis,
            it.suggestedAction,
          ].join('\t')
        );
      });
    } else if (activeView === 'date_wise') {
      lines.push(
        [
          'Date',
          'Demands',
          'Trucks',
          'Parties',
          'Punched',
          'Pending Punch',
          'Hold',
          'Planned Bags',
          'Planned MT',
          'Billed Bags',
          'Billed MT',
          'Cut/Gap',
          'Carry-Fwd',
          'Eff %',
          'Est Value INR',
        ].join('\t')
      );
      bundle.dateWise.forEach((d) => {
        lines.push(
          [
            formatDisplayDate(d.dateIso),
            d.demandsCount,
            d.vehiclesCount,
            d.partiesCount,
            d.punchedDemandsCount,
            d.pendingPunchDemandsCount,
            d.holdDemandsCount,
            d.plannedBags,
            d.plannedMt.toFixed(2),
            d.billedBags,
            d.billedMt.toFixed(2),
            d.cutOrGapBags,
            d.carryForwardBags,
            d.efficiencyPct,
            d.estimatedValueInr,
          ].join('\t')
        );
      });
    } else if (activeView === 'party_date') {
      lines.push(
        [
          'Date',
          'DR Code',
          'AG No',
          'Party Name',
          'Route',
          'Salesman',
          'Sales Manager',
          'Plant',
          'Dist Ch',
          'Trucks',
          'OBDs',
          'Planned Bags',
          'Planned MT',
          'Billed Bags',
          'Billed MT',
          'Cut/Gap',
          'Open Bal',
          'Fill %',
          'Est Value INR',
          'Status',
        ].join('\t')
      );
      bundle.partyDate.forEach((r) => {
        lines.push(
          [
            formatDisplayDate(r.dateIso),
            r.drCode || '-',
            r.agNo || '-',
            r.partyName,
            r.route,
            r.salesman,
            r.salesManager,
            r.plantCode,
            r.distributionChannelLabel,
            r.vehicleNos.join(', ') || '-',
            r.obdNos.join(', ') || '-',
            r.plannedBags,
            r.plannedMt.toFixed(2),
            r.billedBags,
            r.billedMt.toFixed(2),
            r.cutOrGapBags,
            r.pendingUnplannedBags,
            r.fillRatePct,
            r.estimatedValueInr,
            r.statusLabel,
          ].join('\t')
        );
      });
    } else if (activeView === 'salesman_wise') {
      lines.push(
        [
          'Salesman',
          'Sales Manager(s)',
          'Parties',
          'Routes',
          'Demands',
          'Trucks',
          'Open Pool',
          'Planned Bags',
          'Planned MT',
          'Billed Bags',
          'Billed MT',
          'Remaining Open',
          'Cut/Gap',
          'Fill %',
          'Share %',
          'Est Value INR',
        ].join('\t')
      );
      bundle.salesmanWise.forEach((s) => {
        lines.push(
          [
            s.salesman,
            s.salesManagers.join(', ') || 'Unassigned',
            s.partiesCount,
            s.routesCount,
            s.demandsCount,
            s.vehiclesCount,
            s.openPendingPoolBags,
            s.plannedBags,
            s.plannedMt.toFixed(2),
            s.billedBags,
            s.billedMt.toFixed(2),
            s.remainingOpenBags,
            s.cutOrGapBags,
            s.fillRatePct,
            s.sharePct,
            s.estimatedValueInr,
          ].join('\t')
        );
      });
    } else if (activeView === 'sales_manager_wise') {
      lines.push(
        [
          'Sales Manager',
          'Salesmen Count',
          'Team',
          'Parties',
          'Demands',
          'Trucks',
          'Open Pool',
          'Planned Bags',
          'Planned MT',
          'Billed Bags',
          'Billed MT',
          'Remaining Open',
          'Cut/Gap',
          'Fill %',
          'Share %',
          'Est Value INR',
        ].join('\t')
      );
      bundle.salesManagerWise.forEach((m) => {
        lines.push(
          [
            m.salesManager,
            m.salesmenCount,
            m.salesmenList.join(', ') || '-',
            m.partiesCount,
            m.demandsCount,
            m.vehiclesCount,
            m.openPendingPoolBags,
            m.plannedBags,
            m.plannedMt.toFixed(2),
            m.billedBags,
            m.billedMt.toFixed(2),
            m.remainingOpenBags,
            m.cutOrGapBags,
            m.fillRatePct,
            m.sharePct,
            m.estimatedValueInr,
          ].join('\t')
        );
      });
    } else if (activeView === 'channel_plant') {
      lines.push(
        [
          'Plant',
          'Dist Channel Code',
          'Dist Channel',
          'Demands',
          'Trucks',
          'Parties',
          'Open Pool',
          'Planned Bags',
          'Planned MT',
          'Billed Bags',
          'Billed MT',
          'Remaining Open',
          'Cut/Gap',
          'Fill %',
          'Share %',
          'Est Value INR',
        ].join('\t')
      );
      bundle.channelPlantWise.forEach((c) => {
        lines.push(
          [
            c.plantCode,
            c.distributionChannel,
            c.distributionChannelLabel,
            c.demandsCount,
            c.vehiclesCount,
            c.partiesCount,
            c.openPendingPoolBags,
            c.plannedBags,
            c.plannedMt.toFixed(2),
            c.billedBags,
            c.billedMt.toFixed(2),
            c.remainingOpenBags,
            c.cutOrGapBags,
            c.fillRatePct,
            c.sharePct,
            c.estimatedValueInr,
          ].join('\t')
        );
      });
    } else if (activeView === 'product_wise') {
      lines.push(
        [
          'SKU Code',
          'Product Description',
          'Plant',
          'Dist Channel',
          'Parties',
          'Trucks',
          'Open Pool',
          'Planned Bags',
          'Planned MT',
          'Billed Bags',
          'Billed MT',
          'Remaining Open',
          'Cut/Gap',
          'Share %',
          'Est Value INR',
        ].join('\t')
      );
      bundle.productWise.forEach((p) => {
        lines.push(
          [
            p.materialCode,
            p.productDescription,
            p.plantCode,
            p.distributionChannelLabel,
            p.partiesCount,
            p.vehiclesCount,
            p.openPendingPoolBags,
            p.plannedBags,
            p.plannedMt.toFixed(2),
            p.billedBags,
            p.billedMt.toFixed(2),
            p.remainingOpenBags,
            p.cutOrGapBags,
            p.sharePct,
            p.estimatedValueInr,
          ].join('\t')
        );
      });
    }

    copyTextToClipboard(lines.join('\n')).then((ok) => {
      if (ok) {
        onToast('success', 'Copied to Clipboard', `${lines.length - 1} rows copied as Excel TSV.`);
      } else {
        onToast('error', 'Copy Failed', 'Browser clipboard permission denied.');
      }
    });
  };

  const renderRecoJumpButton = (item: Full360RecoLineItem) => {
    const canSyncPlant = Boolean(onSyncSapPlants && item.plantMismatch && item.sapPlantCode);
    const canOpenDemand = Boolean(
      item.demandId &&
        (item.category !== 'EXTRA_UNPLANNED_SAP' ||
          archive.some((a) => a.demandId.toUpperCase() === item.demandId.toUpperCase()))
    );

    if (canSyncPlant && item.sapPlantCode) {
      return (
        <div className="flex flex-wrap items-center justify-end gap-1">
          <button
            type="button"
            onClick={() =>
              onSyncSapPlants!([
                {
                  demandId: item.demandId || undefined,
                  salesOrder: item.salesOrder || undefined,
                  drCode: item.drCode || undefined,
                  materialCode: item.materialCode || undefined,
                  plantCode: item.sapPlantCode!,
                },
              ])
            }
            className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-bold text-white bg-indigo-700 hover:bg-indigo-800 rounded whitespace-nowrap"
          >
            <Building2 className="w-3 h-3" />
            Sync → {item.sapPlantCode}
          </button>
          {canOpenDemand && (
            <button
              type="button"
              onClick={() => onLoadDemand(item.demandId)}
              className="inline-flex items-center gap-0.5 px-2 py-1 text-[11px] font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 rounded whitespace-nowrap"
            >
              Open
              <ArrowUpRight className="w-3 h-3" />
            </button>
          )}
        </div>
      );
    }

    if (canOpenDemand) {
      return (
        <button
          type="button"
          onClick={() => onLoadDemand(item.demandId)}
          className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 rounded whitespace-nowrap"
        >
          Open Demand
          <ArrowUpRight className="w-3 h-3" />
        </button>
      );
    }
    if (
      onOpenVl06oReco &&
      (item.category === 'EXTRA_UNPLANNED_SAP' ||
        item.category === 'SHORT_BILLED' ||
        item.category === 'OVER_BILLED' ||
        item.category === 'UNBILLED_IN_TRUCK' ||
        item.category === 'VEHICLE_SWAP' ||
        item.category === 'KEEP_DEMAND_SAP_NOTE')
    ) {
      return (
        <button
          type="button"
          onClick={onOpenVl06oReco}
          className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-indigo-700 bg-indigo-50 hover:bg-indigo-100 rounded whitespace-nowrap"
        >
          VL06O Reco
          <ArrowUpRight className="w-3 h-3" />
        </button>
      );
    }
    if (onOpenRemainingBalance && (item.category === 'OPEN_PENDING' || item.category === 'CREDIT_BLOCKED' || item.category === 'OVER_PLANNED')) {
      return (
        <button
          type="button"
          onClick={onOpenRemainingBalance}
          className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded whitespace-nowrap"
        >
          Balance
          <ArrowUpRight className="w-3 h-3" />
        </button>
      );
    }
    return <span className="text-[11px] text-slate-400">—</span>;
  };

  const renderEmptyRow = (colSpan: number, label: string) => (
    <tr>
      <td colSpan={colSpan} className="px-4 py-10 text-center text-xs text-slate-500">
        {label}
      </td>
    </tr>
  );

  const hasAnyData =
    cleanedData.length > 0 ||
    archive.length > 0 ||
    Boolean(sapRecoSnapshot && sapRecoSnapshot.result.totalSapRows > 0);

  if (!hasAnyData) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center space-y-2">
        <FileSpreadsheet className="w-8 h-8 text-slate-400 mx-auto" />
        <h3 className="text-base font-semibold text-slate-900">
          No Dispatch, Pending Order, or VL06O Data Loaded Yet
        </h3>
        <p className="text-xs text-slate-500 max-w-md mx-auto">
          Upload Pending SAP Orders (VA05), plan truck demands, or upload a VL06O billing sheet to generate Salesman, Sales Manager, Party × Date, Channel × Plant, Product MIS, and 360° Full Reconciliation.
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {/* Header & View Switcher */}
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
            <Layers className="w-4 h-4 text-blue-700" />
            {activeView === 'full_reco_360'
              ? '360° Full End-to-End Reconciliation (Zero-Gap Audit)'
              : 'Multi-Dimensional Daily MIS Reports'}
          </h2>
          <p className="text-xs text-slate-500 mt-0.5">
            {filterLabel} · {bundle.totals.demandsCount} demands · {bundle.totals.partiesCount} parties ·{' '}
            {bundle.full360Reco.hasVl06oSnapshot
              ? `VL06O synced: ${bundle.full360Reco.vl06oFileName}${
                  bundle.full360Reco.vl06oPlantOverride
                    ? ` (Plant ${bundle.full360Reco.vl06oPlantOverride})`
                    : ''
                }`
              : 'No VL06O uploaded yet (using Archive OBD status)'}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={handleCopyActiveTsv}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
          >
            <ClipboardCopy className="w-3.5 h-3.5" />
            Copy Active TSV
          </button>
          <button
            type="button"
            onClick={() => void handleExportWorkbook()}
            disabled={exporting}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md whitespace-nowrap disabled:opacity-60"
          >
            <Download className="w-3.5 h-3.5" />
            {exporting ? 'Exporting...' : 'Export 7-Sheet .xlsx'}
          </button>
          <button
            type="button"
            onClick={() => window.print()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
          >
            <Printer className="w-3.5 h-3.5" />
            Print A4
          </button>
        </div>
      </div>

      {/* View Sub-Navigation */}
      <div className="no-print flex flex-wrap items-center gap-1.5 bg-white border border-slate-200 rounded-lg p-1.5">
        {MIS_VIEWS.map((v) => {
          const Icon = v.icon;
          const active = activeView === v.id;
          return (
            <button
              key={v.id}
              type="button"
              onClick={() => setActiveView(v.id)}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap ${
                active
                  ? v.id === 'full_reco_360'
                    ? 'bg-slate-900 text-white'
                    : 'bg-blue-700 text-white'
                  : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
              }`}
            >
              <Icon className="w-3.5 h-3.5" />
              <span>{v.label}</span>
              {v.id === 'full_reco_360' && bundle.full360Reco.discrepancyCount > 0 && (
                <span
                  className={`font-mono-num text-[10px] px-1.5 py-0.5 rounded ${
                    active ? 'bg-rose-600 text-white' : 'bg-rose-100 text-rose-800'
                  }`}
                >
                  {bundle.full360Reco.discrepancyCount}
                </span>
              )}
            </button>
          );
        })}
      </div>

      {/* Global Filter Bar */}
      <div className="no-print bg-white border border-slate-200 rounded-lg p-3 space-y-2.5">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-700">
            <Filter className="w-3.5 h-3.5 text-slate-500" />
            <span>Period &amp; Dimension Filters</span>
          </div>
          {hasActiveFilters && (
            <button
              type="button"
              onClick={handleResetFilters}
              className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded whitespace-nowrap"
            >
              <RotateCcw className="w-3 h-3" />
              Reset Filters
            </button>
          )}
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 xl:grid-cols-8 gap-2 text-xs">
          {/* Date Mode */}
          <div>
            <label className="block text-[10px] font-semibold uppercase tracking-wide text-slate-500 mb-1">
              Date Mode
            </label>
            <select
              value={filters.dateMode}
              onChange={(e) =>
                setFilters((prev) => ({
                  ...prev,
                  dateMode: e.target.value as DetailedMisFilter['dateMode'],
                }))
              }
              className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded text-slate-900"
            >
              <option value="ALL">All Dates</option>
              <option value="SINGLE">Single Date</option>
              <option value="RANGE">Date Range</option>
              <option value="MONTH">Month</option>
            </select>
          </div>

          {/* Date Picker Control */}
          {filters.dateMode === 'SINGLE' && (
            <div>
              <label className="block text-[10px] font-semibold uppercase tracking-wide text-slate-500 mb-1">
                Select Date
              </label>
              <input
                type="date"
                value={filters.singleDateIso}
                onChange={(e) =>
                  setFilters((prev) => ({ ...prev, singleDateIso: e.target.value }))
                }
                className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded text-slate-900 font-mono-num"
              />
            </div>
          )}

          {filters.dateMode === 'MONTH' && (
            <div>
              <label className="block text-[10px] font-semibold uppercase tracking-wide text-slate-500 mb-1">
                Month
              </label>
              <select
                value={filters.monthKey}
                onChange={(e) =>
                  setFilters((prev) => ({ ...prev, monthKey: e.target.value }))
                }
                className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded text-slate-900 font-mono-num"
              >
                {bundle.filterOptions.availableMonths.length === 0 ? (
                  <option value={filters.monthKey}>{filters.monthKey}</option>
                ) : (
                  bundle.filterOptions.availableMonths.map((m) => (
                    <option key={m} value={m}>
                      {m}
                    </option>
                  ))
                )}
              </select>
            </div>
          )}

          {filters.dateMode === 'RANGE' && (
            <>
              <div>
                <label className="block text-[10px] font-semibold uppercase tracking-wide text-slate-500 mb-1">
                  From Date
                </label>
                <input
                  type="date"
                  value={filters.fromDateIso}
                  onChange={(e) =>
                    setFilters((prev) => ({ ...prev, fromDateIso: e.target.value }))
                  }
                  className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded text-slate-900 font-mono-num"
                />
              </div>
              <div>
                <label className="block text-[10px] font-semibold uppercase tracking-wide text-slate-500 mb-1">
                  To Date
                </label>
                <input
                  type="date"
                  value={filters.toDateIso}
                  onChange={(e) =>
                    setFilters((prev) => ({ ...prev, toDateIso: e.target.value }))
                  }
                  className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded text-slate-900 font-mono-num"
                />
              </div>
            </>
          )}

          {/* Plant */}
          <div>
            <label className="block text-[10px] font-semibold uppercase tracking-wide text-slate-500 mb-1">
              Plant
            </label>
            <select
              value={filters.plantFilter}
              onChange={(e) =>
                setFilters((prev) => ({ ...prev, plantFilter: e.target.value }))
              }
              className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded text-slate-900"
            >
              <option value="ALL">All Plants</option>
              {bundle.filterOptions.plants.map((p) => (
                <option key={p} value={p}>
                  {p}
                </option>
              ))}
            </select>
          </div>

          {/* Dist Channel */}
          <div>
            <label className="block text-[10px] font-semibold uppercase tracking-wide text-slate-500 mb-1">
              Dist Channel
            </label>
            <select
              value={filters.distChannelFilter}
              onChange={(e) =>
                setFilters((prev) => ({ ...prev, distChannelFilter: e.target.value }))
              }
              className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded text-slate-900"
            >
              <option value="ALL">All Channels</option>
              {bundle.filterOptions.distChannels.map((c) => (
                <option key={c.code} value={c.code}>
                  {c.label}
                </option>
              ))}
            </select>
          </div>

          {/* Route */}
          <div>
            <label className="block text-[10px] font-semibold uppercase tracking-wide text-slate-500 mb-1">
              Route
            </label>
            <select
              value={filters.routeFilter}
              onChange={(e) =>
                setFilters((prev) => ({ ...prev, routeFilter: e.target.value }))
              }
              className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded text-slate-900"
            >
              <option value="ALL">All Routes</option>
              {bundle.filterOptions.routes.map((r) => (
                <option key={r} value={r}>
                  {r}
                </option>
              ))}
            </select>
          </div>

          {/* Sales Manager */}
          <div>
            <label className="block text-[10px] font-semibold uppercase tracking-wide text-slate-500 mb-1">
              Sales Manager
            </label>
            <select
              value={filters.salesManagerFilter}
              onChange={(e) =>
                setFilters((prev) => ({ ...prev, salesManagerFilter: e.target.value }))
              }
              className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded text-slate-900"
            >
              <option value="ALL">All Managers</option>
              {bundle.filterOptions.salesManagers.map((m) => (
                <option key={m} value={m}>
                  {m}
                </option>
              ))}
            </select>
          </div>

          {/* Salesman */}
          <div>
            <label className="block text-[10px] font-semibold uppercase tracking-wide text-slate-500 mb-1">
              Salesman
            </label>
            <select
              value={filters.salesmanFilter}
              onChange={(e) =>
                setFilters((prev) => ({ ...prev, salesmanFilter: e.target.value }))
              }
              className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded text-slate-900"
            >
              <option value="ALL">All Salesmen</option>
              {bundle.filterOptions.salesmen.map((s) => (
                <option key={s} value={s}>
                  {s}
                </option>
              ))}
            </select>
          </div>

          {/* Search */}
          <div className={filters.dateMode === 'RANGE' ? 'sm:col-span-2 lg:col-span-1 xl:col-span-1' : ''}>
            <label className="block text-[10px] font-semibold uppercase tracking-wide text-slate-500 mb-1">
              Search
            </label>
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={filters.searchQuery}
                onChange={(e) =>
                  setFilters((prev) => ({ ...prev, searchQuery: e.target.value }))
                }
                placeholder="Party / Gaadi / SO / SKU..."
                className="w-full pl-7 pr-2 py-1.5 text-xs bg-white border border-slate-300 rounded text-slate-900"
              />
            </div>
          </div>
        </div>
      </div>

      {/* Master Sheet Assignment Tip Banner (only if unassigned salesman/manager lines exist) */}
      {(bundle.totals.unassignedSalesmanLines > 0 || bundle.totals.unassignedManagerLines > 0) && (
        <div className="no-print bg-amber-50 border border-amber-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-950">
          <div>
            <span className="font-semibold">Salesman / Manager Mapping Tip:</span>{' '}
            <span>
              {bundle.totals.unassignedSalesmanLines} lines par Salesman aur{' '}
              {bundle.totals.unassignedManagerLines} lines par Sales Manager abhi &ldquo;Unassigned&rdquo; hai. SAP VA05 Excel mein column import karein ya Master Sheet Party Directory mein 1 baar save kar dein — saari purani aur nayi reports auto-enrich ho jayengi.
            </span>
          </div>
          {onOpenMasterSheet && (
            <button
              type="button"
              onClick={onOpenMasterSheet}
              className="px-2.5 py-1 text-xs font-semibold text-amber-950 bg-white border border-amber-300 hover:bg-amber-100 rounded whitespace-nowrap"
            >
              Map in Master Sheet
            </button>
          )}
        </div>
      )}

      {/* 5 Summary KPI Cards */}
      <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <div className="text-[11px] font-medium text-slate-500">Planned Dispatch</div>
          <div className="text-xl font-bold text-slate-900 font-mono-num tabular-nums mt-1">
            {bundle.totals.plannedBags.toLocaleString()} <span className="text-xs font-normal text-slate-500">bags</span>
          </div>
          <div className="text-[11px] text-slate-500 font-mono-num tabular-nums mt-0.5">
            {bundle.totals.plannedMt.toFixed(2)} MT · {bundle.totals.demandsCount} demands · {bundle.totals.vehiclesCount} trucks
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <div className="text-[11px] font-medium text-slate-500">Actual Billed / OBD</div>
          <div className="text-xl font-bold text-emerald-700 font-mono-num tabular-nums mt-1">
            {bundle.totals.billedBags.toLocaleString()} <span className="text-xs font-normal text-slate-500">bags</span>
          </div>
          <div className="text-[11px] text-slate-500 font-mono-num tabular-nums mt-0.5">
            {bundle.totals.billedMt.toFixed(2)} MT · Billing Eff {bundle.totals.efficiencyPct}%
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <div className="text-[11px] font-medium text-slate-500">Open Pending Pool</div>
          <div className="text-xl font-bold text-blue-700 font-mono-num tabular-nums mt-1">
            {bundle.totals.remainingOpenBags.toLocaleString()} <span className="text-xs font-normal text-slate-500">rem</span>
          </div>
          <div className="text-[11px] text-slate-500 font-mono-num tabular-nums mt-0.5">
            Total VA05 Pool: {bundle.totals.openPendingPoolBags.toLocaleString()} bags
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <div className="text-[11px] font-medium text-slate-500">Cut / Unbilled Gap</div>
          <div className="text-xl font-bold text-rose-700 font-mono-num tabular-nums mt-1">
            {bundle.totals.cutOrGapBags.toLocaleString()} <span className="text-xs font-normal text-slate-500">bags</span>
          </div>
          <div className="text-[11px] text-slate-500 font-mono-num tabular-nums mt-0.5">
            Est. Value: {formatInr(bundle.totals.estimatedValueInr)}
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-3.5">
          <div className="text-[11px] font-medium text-slate-500">360° Full Audit Status</div>
          <div
            className={`text-xl font-bold font-mono-num tabular-nums mt-1 ${
              bundle.full360Reco.isZeroError ? 'text-emerald-700' : 'text-rose-700'
            }`}
          >
            {bundle.full360Reco.isZeroError
              ? 'ZERO-GAP OK'
              : `${bundle.full360Reco.discrepancyCount} GAPS`}
          </div>
          <div className="text-[11px] text-slate-500 mt-0.5 flex items-center gap-1">
            {bundle.full360Reco.isZeroError ? (
              <>
                <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600" />
                <span>Kuch bhi missing nahi</span>
              </>
            ) : (
              <>
                <AlertTriangle className="w-3.5 h-3.5 text-rose-600" />
                <span>Action items 360° tab mein dekhein</span>
              </>
            )}
          </div>
        </div>
      </div>

      {/* =========================================================
          VIEW 1: 360° FULL RECONCILIATION
          ========================================================= */}
      {activeView === 'full_reco_360' && (
        <div className="space-y-4">
          {/* Funnel Conservation Matrix */}
          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <h3 className="text-sm font-semibold text-slate-900">
                  End-to-End Bag Conservation (Pending SAP → Planned Demand → VL06O Billed → Remaining / Hold)
                </h3>
                <p className="text-xs text-slate-500">
                  Har ek bag ka hisab — koi pending order, short billing, extra SAP row, hold truck, ya gaadi swap bina trace ke nahi bachega.
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {onSyncSapPlants && plantSyncItems.length > 0 && (
                  <button
                    type="button"
                    onClick={() => onSyncSapPlants(plantSyncItems)}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md whitespace-nowrap"
                  >
                    <Building2 className="w-3.5 h-3.5" />
                    Sync Plant → VL06O ({plantSyncItems.length} lines)
                  </button>
                )}
                {onOpenVl06oReco && (
                  <button
                    type="button"
                    onClick={onOpenVl06oReco}
                    className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 rounded-md whitespace-nowrap"
                  >
                    Open VL06O Reconciler
                    <ArrowUpRight className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-3 text-xs">
              <div className="border border-slate-200 rounded-md p-3 bg-slate-50/70 space-y-1.5">
                <div className="font-semibold text-slate-800">1. SAP Pending Order Pool (VA05)</div>
                <div className="flex justify-between">
                  <span className="text-slate-600">Total Open SAP Pool</span>
                  <span className="font-mono-num tabular-nums font-bold text-slate-900">
                    {bundle.full360Reco.totalPendingBags.toLocaleString()} b ({bundle.full360Reco.totalPendingLines} lines)
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-600">Allocated to Demands</span>
                  <span className="font-mono-num tabular-nums font-semibold text-emerald-700">
                    {bundle.full360Reco.totalPlannedFromPendingBags.toLocaleString()} b
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-600">Remaining Unplanned</span>
                  <span className="font-mono-num tabular-nums font-semibold text-blue-700">
                    {bundle.full360Reco.totalRemainingOpenBags.toLocaleString()} b
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-600">Credit / Delivery Blocked</span>
                  <span className="font-mono-num tabular-nums font-semibold text-rose-700">
                    {bundle.full360Reco.totalCreditBlockedBags.toLocaleString()} b
                  </span>
                </div>
                {bundle.full360Reco.totalOverPlannedBags > 0 && (
                  <div className="flex justify-between">
                    <span className="text-rose-700 font-medium">Over-Planned vs Open</span>
                    <span className="font-mono-num tabular-nums font-bold text-rose-700">
                      +{bundle.full360Reco.totalOverPlannedBags.toLocaleString()} b
                    </span>
                  </div>
                )}
              </div>

              <div className="border border-slate-200 rounded-md p-3 bg-slate-50/70 space-y-1.5">
                <div className="font-semibold text-slate-800">2. Demand Archive Lifecycle</div>
                <div className="flex justify-between">
                  <span className="text-slate-600">Total Planned Demands</span>
                  <span className="font-mono-num tabular-nums font-bold text-slate-900">
                    {bundle.full360Reco.totalArchivePlannedBags.toLocaleString()} b ({bundle.full360Reco.totalArchivePlannedMt.toFixed(2)} MT)
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-600">OBD Punched / Billed</span>
                  <span className="font-mono-num tabular-nums font-semibold text-emerald-700">
                    {bundle.full360Reco.punchedArchiveBags.toLocaleString()} b
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-600">Active Unpunched Demands</span>
                  <span className="font-mono-num tabular-nums font-semibold text-amber-700">
                    {bundle.full360Reco.unpunchedActiveBags.toLocaleString()} b
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-600">Hold / Carry-Forward</span>
                  <span className="font-mono-num tabular-nums font-semibold text-indigo-700">
                    {bundle.full360Reco.holdCarryForwardBags.toLocaleString()} b ({bundle.full360Reco.holdDemandsCount} demands)
                  </span>
                </div>
              </div>

              <div className="border border-slate-200 rounded-md p-3 bg-slate-50/70 space-y-1.5">
                <div className="font-semibold text-slate-800">3. SAP VL06O Verification Breakdown</div>
                <div className="flex justify-between">
                  <span className="text-slate-600">Exact + ATP Split Match</span>
                  <span className="font-mono-num tabular-nums font-semibold text-emerald-700">
                    {(bundle.full360Reco.vl06oExactMatchedBags + bundle.full360Reco.vl06oAtpSplitBags).toLocaleString()} b
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-600">Short Billed / Over Billed</span>
                  <span className="font-mono-num tabular-nums font-semibold text-rose-700">
                    -{bundle.full360Reco.vl06oShortBags.toLocaleString()} / +{bundle.full360Reco.vl06oOverBags.toLocaleString()} b
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-600">Unbilled in Truck / No VL06O</span>
                  <span className="font-mono-num tabular-nums font-semibold text-amber-700">
                    {bundle.full360Reco.vl06oUnbilledInTruckBags.toLocaleString()} / {bundle.full360Reco.vl06oNoSapMatchTruckBags.toLocaleString()} b
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-600">Extra Unplanned SAP / Swaps</span>
                  <span className="font-mono-num tabular-nums font-semibold text-purple-700">
                    +{bundle.full360Reco.vl06oExtraUnplannedSapBags.toLocaleString()} b · {bundle.full360Reco.vl06oVehicleMismatchCount} veh
                    {(bundle.full360Reco.unsyncedPlantShiftCount || 0) > 0
                      ? ` · ${bundle.full360Reco.unsyncedPlantShiftCount} plant`
                      : ''}
                  </span>
                </div>
              </div>
            </div>
          </div>

          {/* 360 Reco Filter Strip */}
          <div className="no-print bg-white border border-slate-200 rounded-lg p-3 flex flex-wrap items-center gap-1.5 text-xs">
            {(
              [
                ['ALL', `All Lines (${recoCounts.all})`],
                ['DISCREPANCY', `Action Needed (${recoCounts.discrepancy})`],
                ['SHORT_OVER', `Short / Over (${recoCounts.shortOver})`],
                ['UNBILLED_TRUCK', `Unbilled in Truck (${recoCounts.unbilledTruck})`],
                ['PLANNED_PENDING', `Pending OBD (${recoCounts.plannedPending})`],
                ['EXTRA_SAP', `Extra SAP (${recoCounts.extraSap})`],
                ['VEH_SWAP', `Gaadi Swap (${recoCounts.vehSwap})`],
                ['PLANT_SHIFT', `Plant Shift (${recoCounts.plantShift})`],
                ['KEEP_NOTE', `SAP Note (${recoCounts.keepNote})`],
                ['HOLD_CF', `Hold / CF (${recoCounts.holdCf})`],
                ['CREDIT_BLOCK', `Credit Block (${recoCounts.creditBlock})`],
                ['OPEN_PENDING', `Open Balance (${recoCounts.openPending})`],
                ['OK_MATCHED', `100% OK (${recoCounts.okMatched})`],
              ] as Array<[RecoCategoryFilter, string]>
            ).map(([id, label]) => (
              <button
                key={id}
                type="button"
                onClick={() => setRecoFilter(id)}
                className={`px-2.5 py-1 rounded font-semibold transition-colors whitespace-nowrap ${
                  recoFilter === id
                    ? id === 'DISCREPANCY'
                      ? 'bg-rose-700 text-white'
                      : 'bg-slate-900 text-white'
                    : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                }`}
              >
                {label}
              </button>
            ))}
          </div>

          {/* 360 Line-by-Line Table */}
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="overflow-x-auto max-h-[620px]">
              <table className="w-full border-collapse text-xs">
                <thead className="sticky top-0 z-10">
                  <tr className="bg-slate-900 text-white">
                    <th className="px-3 py-2 text-left">Status</th>
                    <th className="px-3 py-2 text-left">Date / Demand / Gaadi</th>
                    <th className="px-3 py-2 text-left">Party &amp; SO / OBD</th>
                    <th className="px-3 py-2 text-left">Salesman / Manager / Plant</th>
                    <th className="px-3 py-2 text-left">Material / SKU</th>
                    <th className="px-3 py-2 text-right">Open</th>
                    <th className="px-3 py-2 text-right">Plan</th>
                    <th className="px-3 py-2 text-right">Billed</th>
                    <th className="px-3 py-2 text-right">Rem Bal</th>
                    <th className="px-3 py-2 text-right">Diff</th>
                    <th className="px-3 py-2 text-left">Diagnosis &amp; Suggested Fix</th>
                    <th className="px-3 py-2 text-right no-print">Action</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {visibleRecoItems.length === 0
                    ? renderEmptyRow(12, 'Is filter ke liye koi 360° reconciliation line nahi mili.')
                    : visibleRecoItems.map((it) => {
                        const badge = RECO_CATEGORY_LABEL[it.category];
                        return (
                          <tr
                            key={it.id}
                            className={
                              it.isDiscrepancy
                                ? 'bg-rose-50/40 hover:bg-rose-50/80'
                                : 'hover:bg-slate-50'
                            }
                          >
                            <td className="px-3 py-2 align-top whitespace-nowrap">
                              <span
                                className={`inline-block px-2 py-0.5 text-[10px] font-bold rounded border ${badge.tone}`}
                              >
                                {badge.text}
                              </span>
                            </td>
                            <td className="px-3 py-2 align-top">
                              <div className="font-mono-num font-semibold text-slate-900">
                                {it.dateIso ? formatDisplayDate(it.dateIso) : '—'}
                              </div>
                              <div className="text-[11px] font-mono-num text-slate-700">
                                {it.vehicleNo || '—'}
                                {it.sapVehicleNo && it.sapVehicleNo !== it.vehicleNo
                                  ? ` → SAP:${it.sapVehicleNo}`
                                  : ''}
                              </div>
                              {it.demandId && (
                                <div className="text-[10.5px] font-mono-num text-slate-500">
                                  {it.demandId} {it.colorCode ? `· ${it.colorCode}` : ''}
                                </div>
                              )}
                            </td>
                            <td className="px-3 py-2 align-top">
                              <div className="font-semibold text-slate-900">{it.partyName || '—'}</div>
                              <div className="text-[11px] font-mono-num text-slate-600">
                                {it.drCode || '—'}
                                {it.agNo ? ` · AG ${it.agNo}` : ''} · {it.route}
                              </div>
                              <div className="text-[10.5px] font-mono-num text-slate-500">
                                SO: {it.salesOrder || '—'}
                                {it.obdNo ? ` · OBD: ${it.obdNo}` : ''}
                              </div>
                            </td>
                            <td className="px-3 py-2 align-top">
                              <div className="text-slate-900 font-medium">{it.salesman}</div>
                              <div className="text-[11px] text-slate-500">Mgr: {it.salesManager}</div>
                              <div className="text-[10.5px] font-mono-num text-slate-500">
                                {it.plantCode}
                                {it.plantMismatch && it.sapPlantCode ? (
                                  <span className="text-indigo-700 font-bold"> → SAP:{it.sapPlantCode}</span>
                                ) : null}{' '}
                                · {it.distributionChannelLabel}
                              </div>
                            </td>
                            <td className="px-3 py-2 align-top">
                              <div className="font-medium text-slate-900">{it.productDescription || '—'}</div>
                              <div className="text-[11px] font-mono-num text-slate-500">{it.materialCode || '—'}</div>
                            </td>
                            <td className="px-3 py-2 align-top text-right font-mono-num tabular-nums text-slate-700">
                              {it.sapOpenQty > 0 ? it.sapOpenQty.toLocaleString() : '—'}
                            </td>
                            <td className="px-3 py-2 align-top text-right font-mono-num tabular-nums font-semibold text-slate-900">
                              {it.plannedQty > 0 ? it.plannedQty.toLocaleString() : '—'}
                            </td>
                            <td className="px-3 py-2 align-top text-right font-mono-num tabular-nums font-semibold text-emerald-700">
                              {it.actualBilledQty > 0 ? it.actualBilledQty.toLocaleString() : '—'}
                            </td>
                            <td className="px-3 py-2 align-top text-right font-mono-num tabular-nums text-blue-700">
                              {it.remainingBalanceQty > 0 ? it.remainingBalanceQty.toLocaleString() : '—'}
                            </td>
                            <td
                              className={`px-3 py-2 align-top text-right font-mono-num tabular-nums font-bold ${
                                it.varianceQty > 0
                                  ? 'text-orange-700'
                                  : it.varianceQty < 0
                                  ? 'text-rose-700'
                                  : 'text-emerald-700'
                              }`}
                            >
                              {it.varianceQty === 0
                                ? '0'
                                : it.varianceQty > 0
                                ? `+${it.varianceQty}`
                                : it.varianceQty}
                            </td>
                            <td className="px-3 py-2 align-top max-w-xs">
                              <div className="text-slate-800">{it.diagnosis}</div>
                              <div className="text-[11px] text-blue-800 font-medium mt-0.5">
                                Fix: {it.suggestedAction}
                              </div>
                            </td>
                            <td className="px-3 py-2 align-top text-right no-print">
                              {renderRecoJumpButton(it)}
                            </td>
                          </tr>
                        );
                      })}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* =========================================================
          VIEW 2: DATE-WISE DAILY MIS
          ========================================================= */}
      {activeView === 'date_wise' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-slate-900 text-white">
                  <th className="px-3 py-2 text-left">Date</th>
                  <th className="px-3 py-2 text-right">Demands</th>
                  <th className="px-3 py-2 text-right">Trucks</th>
                  <th className="px-3 py-2 text-right">Parties</th>
                  <th className="px-3 py-2 text-right">Punched</th>
                  <th className="px-3 py-2 text-right">Pend Punch</th>
                  <th className="px-3 py-2 text-right">Hold</th>
                  <th className="px-3 py-2 text-right">Planned Bags</th>
                  <th className="px-3 py-2 text-right">Planned MT</th>
                  <th className="px-3 py-2 text-right">Billed Bags</th>
                  <th className="px-3 py-2 text-right">Billed MT</th>
                  <th className="px-3 py-2 text-right">Cut / Gap</th>
                  <th className="px-3 py-2 text-right">Carry-Fwd</th>
                  <th className="px-3 py-2 text-right">Eff %</th>
                  <th className="px-3 py-2 text-right">Est. Value</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {bundle.dateWise.length === 0
                  ? renderEmptyRow(15, 'Selected filter par koi Date-Wise dispatch record nahi hai.')
                  : bundle.dateWise.map((d) => (
                      <tr key={d.dateIso} className="hover:bg-slate-50">
                        <td className="px-3 py-2 font-mono-num font-semibold text-slate-900">
                          {formatDisplayDate(d.dateIso)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{d.demandsCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{d.vehiclesCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{d.partiesCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-700">{d.punchedDemandsCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-amber-700">{d.pendingPunchDemandsCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-indigo-700">{d.holdDemandsCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-slate-900">
                          {d.plannedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-slate-700">
                          {d.plannedMt.toFixed(2)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-emerald-700">
                          {d.billedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-700">
                          {d.billedMt.toFixed(2)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-rose-700">
                          {d.cutOrGapBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-indigo-700">
                          {d.carryForwardBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold">
                          {d.efficiencyPct.toFixed(1)}%
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-slate-700">
                          {formatInr(d.estimatedValueInr)}
                        </td>
                      </tr>
                    ))}
              </tbody>
              {bundle.dateWise.length > 0 && (
                <tfoot>
                  <tr className="bg-slate-100 font-bold text-slate-900 border-t-2 border-slate-300">
                    <td className="px-3 py-2">TOTAL ({bundle.dateWise.length} days)</td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">{bundle.totals.demandsCount}</td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">{bundle.totals.vehiclesCount}</td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">{bundle.totals.partiesCount}</td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">—</td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">—</td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">—</td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.plannedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.plannedMt.toFixed(2)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-800">
                      {bundle.totals.billedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-800">
                      {bundle.totals.billedMt.toFixed(2)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-rose-800">
                      {bundle.totals.cutOrGapBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">—</td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.efficiencyPct.toFixed(1)}%
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {formatInr(bundle.totals.estimatedValueInr)}
                    </td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        </div>
      )}

      {/* =========================================================
          VIEW 3: PARTY-WISE × DATE-WISE LEDGER
          ========================================================= */}
      {activeView === 'party_date' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="overflow-x-auto max-h-[640px]">
            <table className="w-full border-collapse text-xs">
              <thead className="sticky top-0 z-10">
                <tr className="bg-slate-900 text-white">
                  <th className="px-3 py-2 text-left">Date</th>
                  <th className="px-3 py-2 text-left">Party / DR / AG</th>
                  <th className="px-3 py-2 text-left">Route</th>
                  <th className="px-3 py-2 text-left">Salesman / Manager</th>
                  <th className="px-3 py-2 text-left">Plant / Dist Ch</th>
                  <th className="px-3 py-2 text-left">Gaadi &amp; OBD</th>
                  <th className="px-3 py-2 text-right">Planned</th>
                  <th className="px-3 py-2 text-right">Plan MT</th>
                  <th className="px-3 py-2 text-right">Billed</th>
                  <th className="px-3 py-2 text-right">Cut/Gap</th>
                  <th className="px-3 py-2 text-right">Open Bal</th>
                  <th className="px-3 py-2 text-right">Fill %</th>
                  <th className="px-3 py-2 text-left">Status</th>
                  <th className="px-3 py-2 text-right no-print">Demand</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {bundle.partyDate.length === 0
                  ? renderEmptyRow(14, 'Selected filter par koi Party × Date dispatch row nahi hai.')
                  : bundle.partyDate.map((r) => (
                      <tr key={r.key} className="hover:bg-slate-50">
                        <td className="px-3 py-2 font-mono-num font-semibold text-slate-900 whitespace-nowrap">
                          {formatDisplayDate(r.dateIso)}
                        </td>
                        <td className="px-3 py-2">
                          <div className="font-semibold text-slate-900">{r.partyName}</div>
                          <div className="text-[11px] font-mono-num text-slate-500">
                            {r.drCode || '—'} {r.agNo ? `· AG ${r.agNo}` : ''}
                          </div>
                        </td>
                        <td className="px-3 py-2 font-mono-num text-slate-700">{r.route}</td>
                        <td className="px-3 py-2">
                          <div className="font-medium text-slate-900">{r.salesman}</div>
                          <div className="text-[11px] text-slate-500">Mgr: {r.salesManager}</div>
                        </td>
                        <td className="px-3 py-2">
                          <div className="font-mono-num font-semibold text-slate-800">{r.plantCode}</div>
                          <div className="text-[11px] text-slate-500">{r.distributionChannelLabel}</div>
                        </td>
                        <td className="px-3 py-2 font-mono-num text-[11px]">
                          <div className="text-slate-900">{r.vehicleNos.join(', ') || '—'}</div>
                          <div className="text-slate-500">{r.obdNos.join(', ') || 'Pending OBD'}</div>
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-slate-900">
                          {r.plannedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-slate-600">
                          {r.plannedMt.toFixed(2)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-emerald-700">
                          {r.billedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-rose-700">
                          {r.cutOrGapBags > 0 ? r.cutOrGapBags.toLocaleString() : '—'}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-blue-700">
                          {r.pendingUnplannedBags > 0 ? r.pendingUnplannedBags.toLocaleString() : '—'}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                          {r.fillRatePct.toFixed(1)}%
                        </td>
                        <td className="px-3 py-2 whitespace-nowrap font-semibold text-[11px]">
                          <span
                            className={
                              r.statusLabel === 'BILLED'
                                ? 'text-emerald-700'
                                : r.statusLabel === 'PENDING OBD'
                                ? 'text-amber-700'
                                : r.statusLabel === 'HOLD / CF'
                                ? 'text-indigo-700'
                                : 'text-rose-700'
                            }
                          >
                            {r.statusLabel}
                          </span>
                        </td>
                        <td className="px-3 py-2 text-right no-print">
                          {r.demandIds[0] ? (
                            <button
                              type="button"
                              onClick={() => onLoadDemand(r.demandIds[0])}
                              className="inline-flex items-center gap-0.5 text-[11px] font-semibold text-blue-700 hover:underline whitespace-nowrap"
                            >
                              Open
                              <ArrowUpRight className="w-3 h-3" />
                            </button>
                          ) : (
                            '—'
                          )}
                        </td>
                      </tr>
                    ))}
              </tbody>
              {bundle.partyDate.length > 0 && (
                <tfoot>
                  <tr className="bg-slate-100 font-bold text-slate-900 border-t-2 border-slate-300">
                    <td colSpan={6} className="px-3 py-2">
                      TOTAL ({bundle.partyDate.length} party-date rows)
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.plannedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.plannedMt.toFixed(2)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-800">
                      {bundle.totals.billedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-rose-800">
                      {bundle.totals.cutOrGapBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-blue-800">
                      {bundle.totals.remainingOpenBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.efficiencyPct.toFixed(1)}%
                    </td>
                    <td colSpan={2} className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {formatInr(bundle.totals.estimatedValueInr)}
                    </td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        </div>
      )}

      {/* =========================================================
          VIEW 4: SALESMAN-WISE PERFORMANCE MIS
          ========================================================= */}
      {activeView === 'salesman_wise' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-slate-900 text-white">
                  <th className="px-3 py-2 text-left">Salesman</th>
                  <th className="px-3 py-2 text-left">Sales Manager(s)</th>
                  <th className="px-3 py-2 text-right">Parties</th>
                  <th className="px-3 py-2 text-right">Routes</th>
                  <th className="px-3 py-2 text-right">Demands</th>
                  <th className="px-3 py-2 text-right">Trucks</th>
                  <th className="px-3 py-2 text-right">Open Pool</th>
                  <th className="px-3 py-2 text-right">Planned Bags</th>
                  <th className="px-3 py-2 text-right">Planned MT</th>
                  <th className="px-3 py-2 text-right">Billed Bags</th>
                  <th className="px-3 py-2 text-right">Billed MT</th>
                  <th className="px-3 py-2 text-right">Rem Open</th>
                  <th className="px-3 py-2 text-right">Cut / Gap</th>
                  <th className="px-3 py-2 text-right">Fill %</th>
                  <th className="px-3 py-2 text-right">Share %</th>
                  <th className="px-3 py-2 text-right">Est. Value</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {bundle.salesmanWise.length === 0
                  ? renderEmptyRow(16, 'Selected filter par koi Salesman summary row nahi hai.')
                  : bundle.salesmanWise.map((s) => (
                      <tr key={s.salesman} className="hover:bg-slate-50">
                        <td className="px-3 py-2 font-semibold text-slate-900">{s.salesman}</td>
                        <td className="px-3 py-2 text-slate-600">
                          {s.salesManagers.join(', ') || 'Unassigned'}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{s.partiesCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{s.routesCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{s.demandsCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{s.vehiclesCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-slate-700">
                          {s.openPendingPoolBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-slate-900">
                          {s.plannedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                          {s.plannedMt.toFixed(2)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-emerald-700">
                          {s.billedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-700">
                          {s.billedMt.toFixed(2)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-blue-700">
                          {s.remainingOpenBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-rose-700">
                          {s.cutOrGapBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{s.fillRatePct.toFixed(1)}%</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{s.sharePct.toFixed(1)}%</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                          {formatInr(s.estimatedValueInr)}
                        </td>
                      </tr>
                    ))}
              </tbody>
              {bundle.salesmanWise.length > 0 && (
                <tfoot>
                  <tr className="bg-slate-100 font-bold text-slate-900 border-t-2 border-slate-300">
                    <td colSpan={6} className="px-3 py-2">
                      TOTAL ({bundle.salesmanWise.length} salesmen)
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.openPendingPoolBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.plannedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.plannedMt.toFixed(2)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-800">
                      {bundle.totals.billedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-800">
                      {bundle.totals.billedMt.toFixed(2)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-blue-800">
                      {bundle.totals.remainingOpenBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-rose-800">
                      {bundle.totals.cutOrGapBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.efficiencyPct.toFixed(1)}%
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">100.0%</td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {formatInr(bundle.totals.estimatedValueInr)}
                    </td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        </div>
      )}

      {/* =========================================================
          VIEW 5: SALES MANAGER-WISE SUMMARY MIS
          ========================================================= */}
      {activeView === 'sales_manager_wise' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-slate-900 text-white">
                  <th className="px-3 py-2 text-left">Sales Manager</th>
                  <th className="px-3 py-2 text-right">Team</th>
                  <th className="px-3 py-2 text-left">Salesmen</th>
                  <th className="px-3 py-2 text-right">Parties</th>
                  <th className="px-3 py-2 text-right">Demands</th>
                  <th className="px-3 py-2 text-right">Trucks</th>
                  <th className="px-3 py-2 text-right">Open Pool</th>
                  <th className="px-3 py-2 text-right">Planned Bags</th>
                  <th className="px-3 py-2 text-right">Planned MT</th>
                  <th className="px-3 py-2 text-right">Billed Bags</th>
                  <th className="px-3 py-2 text-right">Billed MT</th>
                  <th className="px-3 py-2 text-right">Rem Open</th>
                  <th className="px-3 py-2 text-right">Cut / Gap</th>
                  <th className="px-3 py-2 text-right">Fill %</th>
                  <th className="px-3 py-2 text-right">Share %</th>
                  <th className="px-3 py-2 text-right">Est. Value</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {bundle.salesManagerWise.length === 0
                  ? renderEmptyRow(16, 'Selected filter par koi Sales Manager summary row nahi hai.')
                  : bundle.salesManagerWise.map((m) => (
                      <tr key={m.salesManager} className="hover:bg-slate-50">
                        <td className="px-3 py-2 font-semibold text-slate-900">{m.salesManager}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{m.salesmenCount}</td>
                        <td className="px-3 py-2 text-slate-600 max-w-xs truncate" title={m.salesmenList.join(', ')}>
                          {m.salesmenList.join(', ') || '—'}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{m.partiesCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{m.demandsCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{m.vehiclesCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                          {m.openPendingPoolBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-slate-900">
                          {m.plannedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                          {m.plannedMt.toFixed(2)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-emerald-700">
                          {m.billedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-700">
                          {m.billedMt.toFixed(2)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-blue-700">
                          {m.remainingOpenBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-rose-700">
                          {m.cutOrGapBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{m.fillRatePct.toFixed(1)}%</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{m.sharePct.toFixed(1)}%</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                          {formatInr(m.estimatedValueInr)}
                        </td>
                      </tr>
                    ))}
              </tbody>
              {bundle.salesManagerWise.length > 0 && (
                <tfoot>
                  <tr className="bg-slate-100 font-bold text-slate-900 border-t-2 border-slate-300">
                    <td colSpan={6} className="px-3 py-2">
                      TOTAL ({bundle.salesManagerWise.length} managers)
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.openPendingPoolBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.plannedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.plannedMt.toFixed(2)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-800">
                      {bundle.totals.billedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-800">
                      {bundle.totals.billedMt.toFixed(2)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-blue-800">
                      {bundle.totals.remainingOpenBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-rose-800">
                      {bundle.totals.cutOrGapBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.efficiencyPct.toFixed(1)}%
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">100.0%</td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {formatInr(bundle.totals.estimatedValueInr)}
                    </td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        </div>
      )}

      {/* =========================================================
          VIEW 6: DISTRIBUTION CHANNEL × PLANT-WISE MATRIX
          ========================================================= */}
      {activeView === 'channel_plant' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-slate-900 text-white">
                  <th className="px-3 py-2 text-left">Plant Code</th>
                  <th className="px-3 py-2 text-left">Dist Channel</th>
                  <th className="px-3 py-2 text-right">Demands</th>
                  <th className="px-3 py-2 text-right">Trucks</th>
                  <th className="px-3 py-2 text-right">Parties</th>
                  <th className="px-3 py-2 text-right">Open Pool</th>
                  <th className="px-3 py-2 text-right">Planned Bags</th>
                  <th className="px-3 py-2 text-right">Planned MT</th>
                  <th className="px-3 py-2 text-right">Billed Bags</th>
                  <th className="px-3 py-2 text-right">Billed MT</th>
                  <th className="px-3 py-2 text-right">Rem Open</th>
                  <th className="px-3 py-2 text-right">Cut / Gap</th>
                  <th className="px-3 py-2 text-right">Fill %</th>
                  <th className="px-3 py-2 text-right">Share %</th>
                  <th className="px-3 py-2 text-right">Est. Value</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {bundle.channelPlantWise.length === 0
                  ? renderEmptyRow(15, 'Selected filter par koi Plant × Dist Channel row nahi hai.')
                  : bundle.channelPlantWise.map((c) => (
                      <tr key={c.key} className="hover:bg-slate-50">
                        <td className="px-3 py-2 font-mono-num font-bold text-slate-900">{c.plantCode}</td>
                        <td className="px-3 py-2 font-medium text-slate-800">{c.distributionChannelLabel}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{c.demandsCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{c.vehiclesCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{c.partiesCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                          {c.openPendingPoolBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-slate-900">
                          {c.plannedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                          {c.plannedMt.toFixed(2)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-emerald-700">
                          {c.billedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-700">
                          {c.billedMt.toFixed(2)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-blue-700">
                          {c.remainingOpenBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-rose-700">
                          {c.cutOrGapBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{c.fillRatePct.toFixed(1)}%</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{c.sharePct.toFixed(1)}%</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                          {formatInr(c.estimatedValueInr)}
                        </td>
                      </tr>
                    ))}
              </tbody>
              {bundle.channelPlantWise.length > 0 && (
                <tfoot>
                  <tr className="bg-slate-100 font-bold text-slate-900 border-t-2 border-slate-300">
                    <td colSpan={5} className="px-3 py-2">
                      TOTAL ({bundle.channelPlantWise.length} plant-channel pairs)
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.openPendingPoolBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.plannedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.plannedMt.toFixed(2)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-800">
                      {bundle.totals.billedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-800">
                      {bundle.totals.billedMt.toFixed(2)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-blue-800">
                      {bundle.totals.remainingOpenBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-rose-800">
                      {bundle.totals.cutOrGapBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.efficiencyPct.toFixed(1)}%
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">100.0%</td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {formatInr(bundle.totals.estimatedValueInr)}
                    </td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        </div>
      )}

      {/* =========================================================
          VIEW 7: PRODUCT / SKU-WISE MIS
          ========================================================= */}
      {activeView === 'product_wise' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="overflow-x-auto max-h-[640px]">
            <table className="w-full border-collapse text-xs">
              <thead className="sticky top-0 z-10">
                <tr className="bg-slate-900 text-white">
                  <th className="px-3 py-2 text-left">Product / Material SKU</th>
                  <th className="px-3 py-2 text-left">Plant</th>
                  <th className="px-3 py-2 text-left">Dist Channel</th>
                  <th className="px-3 py-2 text-right">Parties</th>
                  <th className="px-3 py-2 text-right">Trucks</th>
                  <th className="px-3 py-2 text-right">Open Pool</th>
                  <th className="px-3 py-2 text-right">Planned Bags</th>
                  <th className="px-3 py-2 text-right">Planned MT</th>
                  <th className="px-3 py-2 text-right">Billed Bags</th>
                  <th className="px-3 py-2 text-right">Billed MT</th>
                  <th className="px-3 py-2 text-right">Rem Open</th>
                  <th className="px-3 py-2 text-right">Cut / Gap</th>
                  <th className="px-3 py-2 text-right">Share %</th>
                  <th className="px-3 py-2 text-right">Est. Value</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {bundle.productWise.length === 0
                  ? renderEmptyRow(14, 'Selected filter par koi Product / SKU MIS row nahi hai.')
                  : bundle.productWise.map((p) => (
                      <tr key={p.key} className="hover:bg-slate-50">
                        <td className="px-3 py-2">
                          <div className="font-semibold text-slate-900">{p.productDescription}</div>
                          <div className="text-[11px] font-mono-num text-slate-500">{p.materialCode}</div>
                        </td>
                        <td className="px-3 py-2 font-mono-num text-slate-800">{p.plantCode}</td>
                        <td className="px-3 py-2 text-slate-700">{p.distributionChannelLabel}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{p.partiesCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{p.vehiclesCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                          {p.openPendingPoolBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-slate-900">
                          {p.plannedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                          {p.plannedMt.toFixed(2)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-emerald-700">
                          {p.billedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-700">
                          {p.billedMt.toFixed(2)}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-blue-700">
                          {p.remainingOpenBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums text-rose-700">
                          {p.cutOrGapBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">{p.sharePct.toFixed(1)}%</td>
                        <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                          {formatInr(p.estimatedValueInr)}
                        </td>
                      </tr>
                    ))}
              </tbody>
              {bundle.productWise.length > 0 && (
                <tfoot>
                  <tr className="bg-slate-100 font-bold text-slate-900 border-t-2 border-slate-300">
                    <td colSpan={5} className="px-3 py-2">
                      TOTAL ({bundle.productWise.length} SKU-plant-channel rows)
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.openPendingPoolBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.plannedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {bundle.totals.plannedMt.toFixed(2)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-800">
                      {bundle.totals.billedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-emerald-800">
                      {bundle.totals.billedMt.toFixed(2)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-blue-800">
                      {bundle.totals.remainingOpenBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums text-rose-800">
                      {bundle.totals.cutOrGapBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">100.0%</td>
                    <td className="px-3 py-2 text-right font-mono-num tabular-nums">
                      {formatInr(bundle.totals.estimatedValueInr)}
                    </td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        </div>
      )}
    </div>
  );
};
