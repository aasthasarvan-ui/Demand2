import ExcelJS from 'exceljs';
import { DetailedMisBundle } from '../types/demand';
import { formatDisplayDate, localDateIso } from './demandEngine';

const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
  left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
  bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
  right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
};

const NAVY_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FF0F172A' },
};

function solidFill(argb: string): ExcelJS.Fill {
  return { type: 'pattern', pattern: 'solid', fgColor: { argb } };
}

function addStyledSheet(
  wb: ExcelJS.Workbook,
  sheetName: string,
  title: string,
  bannerColor: string,
  headers: string[],
  rows: Array<Array<string | number>>,
  numericCols: Set<number>,
  mtCols: Set<number> = new Set(),
  highlightRowFn?: (rowIdx: number) => string | null
) {
  const ws = wb.addWorksheet(sheetName);
  const colCount = headers.length;
  const lastColLetter = ws.getColumn(colCount).letter || 'Z';
  ws.mergeCells(`A1:${lastColLetter}1`);
  const titleCell = ws.getCell('A1');
  titleCell.value = title;
  titleCell.fill = solidFill(bannerColor);
  titleCell.font = { name: 'Calibri', size: 12.5, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
  ws.getRow(1).height = 26;

  const hdrRow = ws.getRow(2);
  headers.forEach((h, idx) => {
    const cell = hdrRow.getCell(idx + 1);
    cell.value = h;
    cell.fill = NAVY_FILL;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = {
      horizontal: numericCols.has(idx + 1) ? 'right' : 'left',
      vertical: 'middle',
      wrapText: true,
    };
    cell.border = THIN_BORDER;
  });
  hdrRow.height = 22;
  ws.views = [{ state: 'frozen', ySplit: 2 }];

  const widths = headers.map((h) => Math.max(12, h.length + 3));

  rows.forEach((vals, rIdx) => {
    const excelRow = ws.getRow(rIdx + 3);
    const fillHex = highlightRowFn ? highlightRowFn(rIdx) : null;
    vals.forEach((v, cIdx) => {
      const colNum = cIdx + 1;
      const cell = excelRow.getCell(colNum);
      cell.value = v;
      cell.border = THIN_BORDER;
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      if (fillHex) cell.fill = solidFill(fillHex);

      if (mtCols.has(colNum) && typeof v === 'number') {
        cell.numFmt = '0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (numericCols.has(colNum) && typeof v === 'number') {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }

      const len = String(v ?? '').length;
      if (len + 3 > widths[cIdx]) {
        widths[cIdx] = Math.min(44, len + 3);
      }
    });
  });

  widths.forEach((w, idx) => {
    ws.getColumn(idx + 1).width = w;
  });
}

export async function exportDetailedMisWorkbook(
  bundle: DetailedMisBundle,
  filterLabel: string
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch MIS';
  wb.created = new Date();
  const suffix = filterLabel ? ` — ${filterLabel}` : '';

  // 1. 360 Full Reconciliation
  const r360Headers = [
    'SR',
    'Status / Bucket',
    'Error Flag',
    'Date',
    'Demand ID',
    'Colour',
    'Demand Gaadi',
    'SAP Gaadi',
    'SAP OBD',
    'Sales Order',
    'Item',
    'DR Code',
    'AG No',
    'Party Name',
    'Route',
    'Plant',
    'Dist Channel',
    'Salesman',
    'Sales Manager',
    'Material Code',
    'Product Description',
    'SAP Open Qty',
    'Planned Qty',
    'Actual Billed Qty',
    'Pending Balance',
    'Diff Qty',
    'Diagnosis',
    'Suggested Action',
  ];
  const r360Rows = bundle.full360Reco.items.map((it, idx) => [
    idx + 1,
    it.category,
    it.isDiscrepancy ? 'ACTION NEEDED' : 'OK',
    it.dateIso ? formatDisplayDate(it.dateIso) : '-',
    it.demandId || '-',
    it.colorCode || '-',
    it.vehicleNo || '-',
    it.sapVehicleNo || '-',
    it.obdNo || '-',
    it.salesOrder || '-',
    it.lineItemNo || '-',
    it.drCode || '-',
    it.agNo || '-',
    it.partyName || '-',
    it.route || '-',
    it.plantCode || '-',
    it.distributionChannelLabel || '-',
    it.salesman || 'Unassigned',
    it.salesManager || 'Unassigned',
    it.materialCode || '-',
    it.productDescription || '-',
    it.sapOpenQty,
    it.plannedQty,
    it.actualBilledQty,
    it.remainingBalanceQty,
    it.varianceQty,
    it.diagnosis,
    it.suggestedAction,
  ]);
  addStyledSheet(
    wb,
    '360_Full_Reconciliation',
    `360° END-TO-END RECONCILIATION (${bundle.full360Reco.discrepancyCount} GAPS)${suffix}`,
    bundle.full360Reco.isZeroError ? 'FF065F46' : 'FF991B1B',
    r360Headers,
    r360Rows,
    new Set([1, 22, 23, 24, 25, 26]),
    new Set(),
    (idx) => (bundle.full360Reco.items[idx]?.isDiscrepancy ? 'FFFFF1F2' : null)
  );

  // 2. Date-Wise MIS
  addStyledSheet(
    wb,
    'Date_Wise_MIS',
    `DATE-WISE DISPATCH & BILLING MIS${suffix}`,
    'FF1E3A8A',
    [
      'SR',
      'Date',
      'Demands',
      'Trucks',
      'Parties',
      'Punched Demands',
      'Pending Punch',
      'Hold / CF',
      'Planned Bags',
      'Planned MT',
      'Billed Bags',
      'Billed MT',
      'Cut / Gap Bags',
      'Carry-Fwd Bags',
      'Billing Eff %',
      'Est. Value (INR)',
    ],
    bundle.dateWise.map((d, idx) => [
      idx + 1,
      formatDisplayDate(d.dateIso),
      d.demandsCount,
      d.vehiclesCount,
      d.partiesCount,
      d.punchedDemandsCount,
      d.pendingPunchDemandsCount,
      d.holdDemandsCount,
      d.plannedBags,
      d.plannedMt,
      d.billedBags,
      d.billedMt,
      d.cutOrGapBags,
      d.carryForwardBags,
      d.efficiencyPct,
      d.estimatedValueInr,
    ]),
    new Set([1, 3, 4, 5, 6, 7, 8, 9, 11, 13, 14, 16]),
    new Set([10, 12, 15])
  );

  // 3. Party x Date MIS
  addStyledSheet(
    wb,
    'Party_Date_MIS',
    `PARTY-WISE × DATE-WISE DISPATCH LEDGER${suffix}`,
    'FF312E81',
    [
      'SR',
      'Date',
      'DR Code',
      'AG No',
      'Party Name',
      'Route',
      'Salesman',
      'Sales Manager',
      'Plant',
      'Dist Channel',
      'Demands',
      'Gaadi No(s)',
      'OBD No(s)',
      'Planned Bags',
      'Planned MT',
      'Billed Bags',
      'Billed MT',
      'Cut / Gap Bags',
      'Open Pending Bags',
      'Fill Rate %',
      'Est. Value (INR)',
      'Status',
    ],
    bundle.partyDate.map((r, idx) => [
      idx + 1,
      formatDisplayDate(r.dateIso),
      r.drCode || '-',
      r.agNo || '-',
      r.partyName,
      r.route,
      r.salesman,
      r.salesManager,
      r.plantCode,
      r.distributionChannelLabel,
      r.demandsCount,
      r.vehicleNos.join(', ') || '-',
      r.obdNos.join(', ') || '-',
      r.plannedBags,
      r.plannedMt,
      r.billedBags,
      r.billedMt,
      r.cutOrGapBags,
      r.pendingUnplannedBags,
      r.fillRatePct,
      r.estimatedValueInr,
      r.statusLabel,
    ]),
    new Set([1, 11, 14, 16, 18, 19, 21]),
    new Set([15, 17, 20])
  );

  // 4. Salesman-Wise MIS
  addStyledSheet(
    wb,
    'Salesman_Wise_MIS',
    `SALESMAN-WISE PERFORMANCE MIS${suffix}`,
    'FF0F766E',
    [
      'SR',
      'Salesman',
      'Sales Manager(s)',
      'Parties',
      'Routes',
      'Demands',
      'Trucks',
      'Open Pool Bags',
      'Planned Bags',
      'Planned MT',
      'Billed Bags',
      'Billed MT',
      'Remaining Open',
      'Cut / Gap Bags',
      'Fill Rate %',
      'Share %',
      'Est. Value (INR)',
    ],
    bundle.salesmanWise.map((s, idx) => [
      idx + 1,
      s.salesman,
      s.salesManagers.join(', ') || 'Unassigned',
      s.partiesCount,
      s.routesCount,
      s.demandsCount,
      s.vehiclesCount,
      s.openPendingPoolBags,
      s.plannedBags,
      s.plannedMt,
      s.billedBags,
      s.billedMt,
      s.remainingOpenBags,
      s.cutOrGapBags,
      s.fillRatePct,
      s.sharePct,
      s.estimatedValueInr,
    ]),
    new Set([1, 4, 5, 6, 7, 8, 9, 11, 13, 14, 17]),
    new Set([10, 12, 15, 16])
  );

  // 5. Sales Manager-Wise MIS
  addStyledSheet(
    wb,
    'Sales_Manager_MIS',
    `SALES MANAGER-WISE SUMMARY MIS${suffix}`,
    'FF4338CA',
    [
      'SR',
      'Sales Manager',
      'Salesmen Count',
      'Salesmen Team',
      'Parties',
      'Demands',
      'Trucks',
      'Open Pool Bags',
      'Planned Bags',
      'Planned MT',
      'Billed Bags',
      'Billed MT',
      'Remaining Open',
      'Cut / Gap Bags',
      'Fill Rate %',
      'Share %',
      'Est. Value (INR)',
    ],
    bundle.salesManagerWise.map((m, idx) => [
      idx + 1,
      m.salesManager,
      m.salesmenCount,
      m.salesmenList.join(', ') || '-',
      m.partiesCount,
      m.demandsCount,
      m.vehiclesCount,
      m.openPendingPoolBags,
      m.plannedBags,
      m.plannedMt,
      m.billedBags,
      m.billedMt,
      m.remainingOpenBags,
      m.cutOrGapBags,
      m.fillRatePct,
      m.sharePct,
      m.estimatedValueInr,
    ]),
    new Set([1, 3, 5, 6, 7, 8, 9, 11, 13, 14, 17]),
    new Set([10, 12, 15, 16])
  );

  // 6. Dist Channel x Plant MIS
  addStyledSheet(
    wb,
    'DistChannel_Plant_MIS',
    `DISTRIBUTION CHANNEL × PLANT-WISE MIS${suffix}`,
    'FF0369A1',
    [
      'SR',
      'Plant Code',
      'Dist Channel Code',
      'Dist Channel Label',
      'Demands',
      'Trucks',
      'Parties',
      'Open Pool Bags',
      'Planned Bags',
      'Planned MT',
      'Billed Bags',
      'Billed MT',
      'Remaining Open',
      'Cut / Gap Bags',
      'Fill Rate %',
      'Share %',
      'Est. Value (INR)',
    ],
    bundle.channelPlantWise.map((c, idx) => [
      idx + 1,
      c.plantCode,
      c.distributionChannel,
      c.distributionChannelLabel,
      c.demandsCount,
      c.vehiclesCount,
      c.partiesCount,
      c.openPendingPoolBags,
      c.plannedBags,
      c.plannedMt,
      c.billedBags,
      c.billedMt,
      c.remainingOpenBags,
      c.cutOrGapBags,
      c.fillRatePct,
      c.sharePct,
      c.estimatedValueInr,
    ]),
    new Set([1, 5, 6, 7, 8, 9, 11, 13, 14, 17]),
    new Set([10, 12, 15, 16])
  );

  // 7. Product-Wise MIS
  addStyledSheet(
    wb,
    'Product_Wise_MIS',
    `PRODUCT / SKU-WISE DISPATCH MIS${suffix}`,
    'FF1D4ED8',
    [
      'SR',
      'Material Code',
      'Product Description',
      'Plant',
      'Dist Channel',
      'Parties',
      'Trucks',
      'Open Pool Bags',
      'Planned Bags',
      'Planned MT',
      'Billed Bags',
      'Billed MT',
      'Remaining Open',
      'Cut / Gap Bags',
      'Share %',
      'Est. Value (INR)',
    ],
    bundle.productWise.map((pr, idx) => [
      idx + 1,
      pr.materialCode,
      pr.productDescription,
      pr.plantCode,
      pr.distributionChannelLabel,
      pr.partiesCount,
      pr.vehiclesCount,
      pr.openPendingPoolBags,
      pr.plannedBags,
      pr.plannedMt,
      pr.billedBags,
      pr.billedMt,
      pr.remainingOpenBags,
      pr.cutOrGapBags,
      pr.sharePct,
      pr.estimatedValueInr,
    ]),
    new Set([1, 6, 7, 8, 9, 11, 13, 14, 16]),
    new Set([10, 12, 15])
  );

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `Detailed_MIS_360_Reco_${localDateIso()}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
