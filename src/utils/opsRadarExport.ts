import * as XLSX from 'xlsx';
import {
  BossEveningScorecard,
  DeadFreightAuditReport,
  PartyFillRateReport,
  StaleOrderRiskReport,
  TruckTatDetentionReport,
} from './opsRadarEngine';

export function exportPartyFillRateExcel(report: PartyFillRateReport): void {
  const wb = XLSX.utils.book_new();
  const data = report.rows.map((r, idx) => ({
    'Sr': idx + 1,
    'DR Code': r.drCode,
    'AG No': r.agNo,
    'Party Name': r.partyName,
    'Routes': r.routes.join(', '),
    'Ordered / Total Pool (Bags)': r.orderedBags,
    'Planned / Dispatched (Bags)': r.plannedDispatchedBags,
    'VL06O Billed (Bags)': r.billedObdBags,
    'Reduced / Cut (Bags)': r.reducedCutBags,
    'Open Unplanned (Bags)': r.pendingOpenBags,
    'Fill Rate (%)': r.fillRatePct,
    'Service Tier': r.serviceTier,
    'Main Cut / Hold Reason': r.topCutReason,
    'Agency Rule': r.ruleStatus,
    'Block Note': r.creditBlockNote,
    'Latest Demand': r.latestDemandId,
  }));
  const ws = XLSX.utils.json_to_sheet(data);
  XLSX.utils.book_append_sheet(wb, ws, 'Party_Fill_Rate');
  XLSX.writeFile(wb, `Party_Fill_Rate_Scoreboard_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

export function exportDeadFreightAuditExcel(report: DeadFreightAuditReport): void {
  const wb = XLSX.utils.book_new();
  const data = report.rows.map((r, idx) => ({
    'Sr': idx + 1,
    'Demand ID': r.demandId,
    'Date': r.dateIso,
    'Vehicle No': r.vehicleNo,
    'Route': r.route,
    'Transporter': r.transporterName,
    'Bags': r.bags,
    'Actual Load (MT)': Number(r.actualMt.toFixed(2)),
    'Truck Capacity (MT)': r.capacityMt,
    'Unused Space (MT)': Number(r.unusedMt.toFixed(2)),
    'Utilization (%)': r.utilizationPct,
    'Freight Mode': r.freightMode,
    'Freight Amount (Rs.)': r.freightAmount,
    'Actual Cost/MT (Rs.)': r.actualPerMt,
    'Full-Load Cost/MT (Rs.)': r.idealPerMt,
    'Est. Dead-Freight Waste (Rs.)': r.estimatedWasteRupees,
    'Leak Status': r.leakLevel,
  }));
  const ws = XLSX.utils.json_to_sheet(data);
  XLSX.utils.book_append_sheet(wb, ws, 'Dead_Freight_Audit');

  if (report.mergeSuggestions.length > 0) {
    const mData = report.mergeSuggestions.map((m, idx) => ({
      'Sr': idx + 1,
      'Demand A': `${m.demandIdA} (${m.vehicleA})`,
      'Route A': m.routeA,
      'MT A': Number(m.mtA.toFixed(2)),
      'Demand B': `${m.demandIdB} (${m.vehicleB})`,
      'Route B': m.routeB,
      'MT B': Number(m.mtB.toFixed(2)),
      'Combined MT': Number(m.combinedMt.toFixed(2)),
      'Target Cap MT': m.targetCapacityMt,
      'Combined Util (%)': m.combinedUtilPct,
      'Match': m.relationLabel,
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(mData), 'Merge_Suggestions');
  }

  XLSX.writeFile(wb, `Dead_Freight_Route_Audit_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

export function exportTruckTatExcel(report: TruckTatDetentionReport): void {
  const wb = XLSX.utils.book_new();
  const data = report.rows.map((r, idx) => ({
    'Sr': idx + 1,
    'Demand ID': r.demandId,
    'Date': r.dateIso,
    'Vehicle No': r.vehicleNo,
    'Route': r.route,
    'Transporter': r.transporterName,
    'Driver': r.driverName,
    'Bags': r.bags,
    'MT': Number(r.mt.toFixed(2)),
    'Dock Stage': r.dockStage,
    'Elapsed Mins': r.elapsedMins,
    'Elapsed Time': r.elapsedLabel,
    'TAT Band': r.tatBand,
    'Detention Hours': r.detentionHours,
    'Detention Charge (Rs.)': r.detentionCharge,
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data), 'Truck_TAT_Detention');

  const pData = report.plantBottlenecks.map((p, idx) => ({
    'Sr': idx + 1,
    'Plant / SLOC': p.plantOrSloc,
    'Total Trucks': p.trucksCount,
    'Slow Trucks (>3h)': p.slowTrucksCount,
    'Avg Turnaround (Mins)': p.avgElapsedMins,
    'Total Bags': p.totalBags,
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(pData), 'Plant_Bottlenecks');

  XLSX.writeFile(wb, `Truck_TAT_Detention_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

export function exportStaleOrderRiskExcel(report: StaleOrderRiskReport): void {
  const wb = XLSX.utils.book_new();
  const data = report.rows.map((r, idx) => ({
    'Sr': idx + 1,
    'Age (Days)': r.ageDays,
    'Order Date': r.orderDate,
    'Sales Order': r.salesOrder,
    'Route': r.route,
    'DR Code': r.drCode,
    'AG No': r.agNo,
    'POS Code': r.posCode,
    'Party Name': r.partyName,
    'Material Code': r.materialCode,
    'Material Description': r.productDescription,
    'Unplanned Bags': r.unplannedBags,
    'Est. MT': Number(r.estimatedMt.toFixed(2)),
    'FG Ready Bags': r.fgReadyBags ?? 'N/A',
    'FG Status': r.fgStatus,
    'Credit / Delivery Block': r.creditBlock,
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data), 'Stale_Orders_Radar');
  XLSX.writeFile(wb, `Stale_Order_Risk_Radar_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

export function exportBossScorecardExcel(card: BossEveningScorecard): void {
  const wb = XLSX.utils.book_new();
  const summaryRows = [
    { Metric: 'Report Date', Value: card.dateIso },
    { Metric: 'Total Trucks Planned', Value: card.totalDemands },
    { Metric: 'VL06O Billed Demands', Value: card.billedObdDemands },
    { Metric: 'Pending OBD Demands', Value: card.pendingObdDemands },
    { Metric: 'Hold / Postponed Demands', Value: card.holdPostponedDemands },
    { Metric: 'Planned Bags', Value: card.plannedBags },
    { Metric: 'Planned MT', Value: Number(card.plannedMt.toFixed(2)) },
    { Metric: 'Billed Bags', Value: card.billedBags },
    { Metric: 'Billed MT', Value: Number(card.billedMt.toFixed(2)) },
    { Metric: 'Total Freight Spend (Rs.)', Value: card.totalFreightSpend },
    { Metric: 'Avg Freight / MT (Rs.)', Value: card.avgFreightPerMt },
    { Metric: 'Under-Load Trucks', Value: card.deadFreightTruckCount },
    { Metric: 'Est. Dead-Freight Waste (Rs.)', Value: card.deadFreightLeakRupees },
    { Metric: 'Slow / Detention Trucks (>3h)', Value: card.criticalDetentionCount },
    { Metric: 'Stale Pending Lines (3+ Days)', Value: card.staleOrderLinesCount },
    { Metric: 'Stale Pending Bags', Value: card.staleBagsCount },
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summaryRows), 'Evening_Summary');
  if (card.routeBreakdown.length > 0) {
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(card.routeBreakdown), 'Route_Split');
  }
  if (card.topShortFgSkus.length > 0) {
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(card.topShortFgSkus), 'Short_FG_Priority');
  }
  XLSX.writeFile(wb, `Boss_Evening_Scorecard_${card.dateIso}.xlsx`);
}
