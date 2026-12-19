import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import {
  AgencyRuleStatus,
  ArchiveRecord,
  CleanedOrderRow,
  DailyPlanVsBillingReport,
  DemandLogisticsMeta,
  DemandMatrixData,
  DispatchChannel,
  DispatchRegisterDetailRow,
  DispatchRegisterResult,
  DispatchRegisterSummaryRow,
  FgDeductionMode,
  FgStockItem,
  FreightSettlementRow,
  ManualExcelParsedRow,
  ManualExcelProductCol,
  ManualExcelSheetParseResult,
  ManualExcelWorkbookParseResult,
  MonthlyMisReport,
  PartialMaterialRow,
  PartialMaterialSummary,
  PartyRouteMasterEntry,
  PersistedSapBillingRecoSnapshot,
  ProductTallyRow,
  RemainingBalanceRow,
  RouteMaterialSummary,
  RouteOverviewSummary,
  RoutePlanLine,
  RowWiseDemandLine,
  SapBillingDateBucket,
  SapBillingDateDemandRow,
  SapBillingExcelLine,
  SapBillingReconcileResult,
  SapPunchLine,
  SheetTabId,
  VehicleDirectoryEntry,
  VehicleSummaryRow,
  WorkspaceOpsConfig,
} from '../types/demand';
import { getDemandColorHexTheme, SHEET_TAB_ARGB } from './colorEngine';
import { generateDemandDownloadQr } from './demandQr';
import {
  assignSalesOrderLineItems,
  buildAllIndividualMatrices,
  buildAllMergedMatrix,
  buildDailyDispatchRegister,
  buildDailyVehicleSummary,
  buildOrderPlanKey,
  buildPartialReducedMaterialRows,
  buildPlannedQtyMap,
  buildProductTally,
  buildRemainingOpenBalance,
  buildRowWiseLinesFromArchive,
  buildRowWiseLinesFromMatrix,
  buildSapPunchList,
  buildSampleFgStockFromPending,
  computeAllRoutesOverview,
  computeMatrixWeightSummary,
  computeOverOpenQtyMap,
  computeRoutePlanAllocation,
  ComputeRoutePlanResult,
  enrichMatrixOrderMetadata,
  extractAgency,
  formatDispatchChannelLabel,
  formatDisplayDate,
  formatDisplayDateTime,
  getDemandMetaEntry,
  localDateIso,
  lookupPartyMeta,
  lookupProductDescription,
  normalizeDateIso,
  normalizeLineItemNo,
  normalizePlantCode,
  normalizeSkuKey,
  parseFlexibleDateTimeMs,
  parseUnitWeightKg,
  summarizeRowPlants,
} from './demandEngine';
import {
  buildMonthlyMisSummary,
  buildTransporterFreightLedger,
  computeOrderAgingDays,
} from './opsEngine';
import {
  buildDefaultDetailedMisFilter,
  buildDetailedMisAndFullReco,
} from './detailedMisEngine';
import {
  buildSyncedPartyMasterEntries,
  buildSyncedVehicleDirectoryEntries,
} from './partyVehicleCatalog';

const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FFD4D4D4' } },
  left: { style: 'thin', color: { argb: 'FFD4D4D4' } },
  bottom: { style: 'thin', color: { argb: 'FFD4D4D4' } },
  right: { style: 'thin', color: { argb: 'FFD4D4D4' } },
};

const EXCEL_EMERALD_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FF217346' },
};

const EXCEL_DARK_EMERALD_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FF145331' },
};

const EXCEL_MINT_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFD9EADF' },
};

const EXCEL_SOFT_MINT_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFEAF4EE' },
};

const EXCEL_RIBBON_BG_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFF3F2F1' },
};

const NAVY_HEADER_FILL: ExcelJS.Fill = EXCEL_DARK_EMERALD_FILL;

const AMBER_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFFFF2CC' },
};

const CRIMSON_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFFFC7CE' },
};

function solidFill(argb: string): ExcelJS.Fill {
  return {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb },
  };
}

function colIndexToLetter(col: number): string {
  let letter = '';
  let temp = col;
  while (temp > 0) {
    const rem = (temp - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    temp = Math.floor((temp - 1) / 26);
  }
  return letter;
}

function triggerWorkbookDownload(workbook: ExcelJS.Workbook, fileName: string): Promise<void> {
  return workbook.xlsx.writeBuffer().then((buffer) => {
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = fileName;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(url), 1500);
  });
}

function getCellDisplayText(cell: ExcelJS.Cell): string {
  const val = cell.value;
  if (val && typeof val === 'object' && 'result' in val) {
    return String((val as ExcelJS.CellFormulaValue).result ?? '');
  }
  if (val instanceof Date) {
    return 'dd.mm.yyyy hh:mm';
  }
  if (val !== null && val !== undefined) {
    return String(val);
  }
  return '';
}

function applySheetLayoutAndPrint(
  ws: ExcelJS.Worksheet,
  sheetKey: SheetTabId,
  vehCol: number,
  minRowHeight: number,
  tallHeaderRows: number[] = []
) {
  // Unique Sheet Tab Colour matching VBA ApplyUniqueSheetTabColorV16
  ws.properties.tabColor = { argb: SHEET_TAB_ARGB[sheetKey] };

  // A4 Landscape Black & White Print Fit: Single Demand (Demand_View) fits 1x1 page; multi-row sheets fit 1 page wide
  ws.pageSetup = {
    orientation: 'landscape',
    blackAndWhite: true,
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: sheetKey === 'demand_view' ? 1 : 0,
    horizontalCentered: true,
    paperSize: 9, // A4
    margins: {
      left: 0.25,
      right: 0.25,
      top: 0.25,
      bottom: 0.25,
      header: 0.15,
      footer: 0.15,
    },
  };

  // Auto-fit column widths in a single pass across all rows
  const colCount = ws.columnCount;
  const maxLens = new Array<number>(colCount + 1).fill(9);
  ws.eachRow({ includeEmpty: false }, (row) => {
    for (let c = 1; c <= colCount; c++) {
      const cell = row.getCell(c);
      if (cell.isMerged && cell.master !== cell) continue;
      const text = getCellDisplayText(cell);
      if (!text) continue;
      const isBold = Boolean(cell.font?.bold);
      const isDate = cell.value instanceof Date;
      let weightedLen = 18;
      if (!isDate) {
        let longestLine = 0;
        const parts = text.split(/\r?\n/);
        for (let i = 0; i < parts.length; i++) {
          if (parts[i].length > longestLine) longestLine = parts[i].length;
        }
        weightedLen = Math.ceil(longestLine * (isBold ? 1.16 : 1.04));
      }
      if (weightedLen > maxLens[c]) maxLens[c] = weightedLen;
    }
  });
  const computedWidths: number[] = [];
  for (let c = 1; c <= colCount; c++) {
    const width = Math.min(72, Math.max(11, maxLens[c] + 4));
    ws.getColumn(c).width = width;
    computedWidths[c] = width;
  }

  // Vehicle column needs generous minimum width (16) so full truck numbers never clip
  if (vehCol > 0) {
    const vehWidth = Math.max(16, computedWidths[vehCol] || 16);
    ws.getColumn(vehCol).width = vehWidth;
    computedWidths[vehCol] = vehWidth;
  }

  // Enable wrapText for long text cells & dynamically compute row heights so wrapped text never clips vertically
  const tallSet = new Set(tallHeaderRows);
  ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    let maxLines = 1;
    for (let c = 1; c <= colCount; c++) {
      const cell = row.getCell(c);
      if (cell.isMerged && cell.master !== cell) continue;
      const text = getCellDisplayText(cell);
      if (!text) continue;
      const colW = Math.max(8, (computedWidths[c] || 14) - 2);
      const hasNewline = text.includes('\n');
      const isBold = Boolean(cell.font?.bold);
      const effectiveLen = Math.ceil(text.length * (isBold ? 1.12 : 1.0));
      if (hasNewline || effectiveLen > colW || tallSet.has(rowNumber)) {
        cell.alignment = {
          ...(cell.alignment || { vertical: 'middle' }),
          wrapText: true,
        };
      }
      const lineCount = text.split(/\r?\n/).reduce((sum, seg) => {
        const segLen = Math.max(1, Math.ceil(seg.length * (isBold ? 1.1 : 1.0)));
        return sum + Math.max(1, Math.ceil(segLen / colW));
      }, 0);
      if (lineCount > maxLines) maxLines = lineCount;
    }

    const dynamicHeight = maxLines * 15 + 6;
    if (tallSet.has(rowNumber)) {
      row.height = Math.max(row.height || 0, 34, dynamicHeight);
    } else {
      row.height = Math.max(row.height || 0, minRowHeight, dynamicHeight);
    }
  });
}

function renderMatrixBlockOnWorksheet(
  ws: ExcelJS.Worksheet,
  startRow: number,
  rawMatrix: DemandMatrixData,
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[] = [],
  logisticsMeta?: DemandLogisticsMeta,
  defaultBagWeightKg = 50
): { endRow: number; headerProdRow: number } {
  const matrix = enrichMatrixOrderMetadata(rawMatrix, cleanedData, archive);
  const theme = getDemandColorHexTheme(matrix.colorCode);
  const overMap = computeOverOpenQtyMap(matrix, cleanedData, archive);
  const weightStats = computeMatrixWeightSummary(
    matrix,
    defaultBagWeightKg,
    logisticsMeta?.truckCapacityMt || 0
  );

  const pCount = matrix.products.length;
  const totalCol = 11 + pCount;
  const alertCol = totalCol + 1;

  // Row startRow: VEHICLE NO, ROUTE, DATE, WEIGHT (MT)
  const rMeta1 = ws.getRow(startRow);
  rMeta1.getCell(1).value = 'VEHICLE NO:';
  rMeta1.getCell(2).value = matrix.vehicleNo;
  rMeta1.getCell(4).value = 'ROUTE:';
  rMeta1.getCell(5).value = matrix.route || 'ALL';
  rMeta1.getCell(7).value = 'DATE:';
  const dtObj = new Date(matrix.dateTime);
  if (!Number.isNaN(dtObj.getTime())) {
    rMeta1.getCell(8).value = dtObj;
    rMeta1.getCell(8).numFmt = 'dd.mm.yyyy';
  } else {
    rMeta1.getCell(8).value = formatDisplayDate(matrix.dateTime);
  }
  if (alertCol >= 11) {
    rMeta1.getCell(10).value = 'EST. WEIGHT:';
    rMeta1.getCell(11).value = `${weightStats.totalMt.toFixed(2)} MT${
      weightStats.capacityMt > 0 ? ` / ${weightStats.capacityMt} MT` : ''
    }`;
  }
  for (let c = 1; c <= Math.max(8, Math.min(alertCol, 11)); c++) {
    rMeta1.getCell(c).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
  }

  // Row startRow + 1: COLOUR CODE, DEMAND ID, AND GATE PASS / DRIVER INFO
  const rMeta2 = ws.getRow(startRow + 1);
  rMeta2.getCell(1).value = 'COLOUR CODE';
  rMeta2.getCell(2).value = matrix.colorCode;
  rMeta2.getCell(6).value = 'DEMAND ID';
  rMeta2.getCell(7).value = matrix.demandId;
  for (const c of [1, 2, 6, 7]) {
    const cell = rMeta2.getCell(c);
    cell.fill = solidFill(theme.rowFillArgb);
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: theme.rowFontArgb } };
    cell.border = THIN_BORDER;
  }

  const gateParts: string[] = [];
  if (matrix.planChannel && (matrix.planChannel !== 'STANDARD' || matrix.posCode)) {
    gateParts.push(`Plan: ${formatDispatchChannelLabel(matrix.planChannel, matrix.posCode)}`);
  }
  if (logisticsMeta?.driverName) gateParts.push(`Driver: ${logisticsMeta.driverName}`);
  if (logisticsMeta?.driverMobile) gateParts.push(`Mob: ${logisticsMeta.driverMobile}`);
  if (logisticsMeta?.transporterName) gateParts.push(`Transporter: ${logisticsMeta.transporterName}`);
  if (logisticsMeta?.lrChallanNo) gateParts.push(`LR/GP: ${logisticsMeta.lrChallanNo}`);
  if (gateParts.length > 0) {
    const gpCell = rMeta2.getCell(9);
    gpCell.value = gateParts.join(' | ');
    gpCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E293B' } };
  }

  // Row startRow + 2: Material Codes
  const hdrMatRow = startRow + 2;
  const rMat = ws.getRow(hdrMatRow);
  rMat.getCell(10).value = 'MATERIAL CODE ->';
  matrix.products.forEach((p, idx) => {
    rMat.getCell(11 + idx).value = p.materialCode;
  });
  for (let c = 1; c <= alertCol; c++) {
    const cell = rMat.getCell(c);
    cell.fill = solidFill(theme.rowFillArgb);
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: theme.rowFontArgb } };
    cell.alignment = { horizontal: c === 10 ? 'right' : 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  }

  // Row startRow + 3: Column Headers & Product Descriptions
  const hdrProdRow = startRow + 3;
  const rHdr = ws.getRow(hdrProdRow);
  const fixedHeaders = [
    'SR',
    'Vehicle No',
    'Route',
    'AG No',
    'DR Code',
    'Sales Order',
    'SO Date',
    'Dist. Chl',
    'Plant',
    'Farmer / Party Name',
  ];
  fixedHeaders.forEach((h, idx) => {
    rHdr.getCell(1 + idx).value = h;
  });
  matrix.products.forEach((p, idx) => {
    rHdr.getCell(11 + idx).value = p.productDescription;
  });
  rHdr.getCell(totalCol).value = 'TOTAL';
  rHdr.getCell(alertCol).value = 'SO Alert / Remark';

  for (let c = 1; c <= alertCol; c++) {
    const cell = rHdr.getCell(c);
    cell.fill = solidFill(theme.headerFillArgb);
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = THIN_BORDER;
  }

  // Data Rows
  const firstDataRow = startRow + 4;
  const colSums = matrix.products.map(() => 0);
  let grandTotal = 0;

  matrix.rows.forEach((row, rIdx) => {
    const excelRowIdx = firstDataRow + rIdx;
    const xRow = ws.getRow(excelRowIdx);

    // For All_Demands_Merged, color each row by its own demand colour code!
    const effectiveTheme =
      matrix.isMultiDemand && row.colorCode
        ? getDemandColorHexTheme(row.colorCode)
        : theme;

    const isMultiSo = row.multiSoCount >= 2;
    const rowFillArgb = isMultiSo ? 'FFFFF2CC' : effectiveTheme.rowFillArgb;
    const rowFontArgb = isMultiSo ? 'FF78350F' : effectiveTheme.rowFontArgb;

    xRow.getCell(1).value = rIdx + 1;
    xRow.getCell(2).value = row.vehicleNo;
    xRow.getCell(3).value = row.route;
    xRow.getCell(4).value = row.agNo;
    xRow.getCell(5).value = row.drCode;
    xRow.getCell(6).value = row.salesOrder;
    xRow.getCell(7).value = row.orderDate ? formatDisplayDate(row.orderDate) : '';
    xRow.getCell(8).value =
      row.distributionChannel || formatDispatchChannelLabel(row.channel, row.posCode);
    xRow.getCell(9).value =
      summarizeRowPlants(row.plantCodes, row.quantities, row.plantCode) || '';
    xRow.getCell(10).value = row.partyName;

    let rowSum = 0;
    matrix.products.forEach((prod, pIdx) => {
      const q = Number(row.quantities[prod.key]) || 0;
      rowSum += q;
      colSums[pIdx] += q;
      const cell = xRow.getCell(11 + pIdx);
      if (q > 0) {
        cell.value = q;
      }
      cell.numFmt = '0';
      const itemNo = row.lineItemNos?.[prod.key];
      const itemPlant = normalizePlantCode(row.plantCodes?.[prod.key] || row.plantCode);
      if (q > 0 && (itemNo || itemPlant)) {
        const parts = [
          `SO ${row.salesOrder}`,
          `Material ${prod.materialCode}`,
          itemNo ? `Line Item #${itemNo}` : '',
          itemPlant ? `Plant ${itemPlant}` : '',
        ].filter(Boolean);
        cell.note = parts.join(' · ');
      }
    });
    grandTotal += rowSum;

    // Live Excel =SUM(...) formula for row TOTAL (guarded when pCount === 0)
    const totalCell = xRow.getCell(totalCol);
    if (pCount > 0) {
      const firstProdLetter = colIndexToLetter(11);
      const lastProdLetter = colIndexToLetter(11 + pCount - 1);
      totalCell.value = {
        formula: `SUM(${firstProdLetter}${excelRowIdx}:${lastProdLetter}${excelRowIdx})`,
        result: rowSum,
      };
    } else {
      totalCell.value = 0;
    }
    totalCell.numFmt = '0';

    const remarkParts: string[] = [];
    if (row.channel && (row.channel !== 'STANDARD' || row.posCode)) {
      remarkParts.push(formatDispatchChannelLabel(row.channel, row.posCode));
    }
    if (row.isManual) {
      remarkParts.push('MANUAL');
    }
    if (isMultiSo) {
      remarkParts.push(`${row.multiSoCount} SALES ORDERS (Check SO!)`);
      xRow.getCell(6).note = `Is Party/Agency ke ${row.multiSoCount} Sales Orders hain: ${row.multiSoList.join(', ')}`;
    }
    if (remarkParts.length > 0) {
      xRow.getCell(alertCol).value = remarkParts.join(' · ');
    }

    // Apply row styles
    for (let c = 1; c <= alertCol; c++) {
      const cell = xRow.getCell(c);
      cell.fill = solidFill(rowFillArgb);
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: c === totalCol || (c === alertCol && isMultiSo),
        color: { argb: rowFontArgb },
      };
      cell.border = THIN_BORDER;
      if (c === 1 || c === 3 || c === 4 || c === 7 || c === 8 || c === 9) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (c >= 11 && c <= totalCol) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    }

    // Over Open Qty Crimson Cell Highlight + Excel Comment
    matrix.products.forEach((prod, pIdx) => {
      const overInfo = overMap.get(`${rIdx}::${prod.key}`);
      if (overInfo) {
        const cell = xRow.getCell(11 + pIdx);
        cell.fill = CRIMSON_FILL;
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF9C0006' } };
        const itemTag = row.lineItemNos?.[prod.key]
          ? ` | Item #${row.lineItemNos[prod.key]}`
          : '';
        const itemPlant = normalizePlantCode(row.plantCodes?.[prod.key] || row.plantCode);
        const plantTag = itemPlant ? ` | Plant ${itemPlant}` : '';
        cell.note = `OVER OPEN QTY! Demand: ${overInfo.demandQty} | Cleaned_Data Open Qty: ${overInfo.openAvail}${itemTag}${plantTag}`;
      }
    });
  });

  // Bottom TOTAL Row with Live =SUM(...) Formulas + Merged A..J
  const hasDataRows = matrix.rows.length > 0;
  const lastDataRow = firstDataRow + matrix.rows.length - 1;
  const sumRowIdx = hasDataRows ? lastDataRow + 1 : firstDataRow;
  const rSum = ws.getRow(sumRowIdx);
  rSum.getCell(1).value = 'TOTAL';
  ws.mergeCells(sumRowIdx, 1, sumRowIdx, 10);
  rSum.getCell(1).alignment = { horizontal: 'right', vertical: 'middle' };

  matrix.products.forEach((_, pIdx) => {
    const colIdx = 11 + pIdx;
    const colLetter = colIndexToLetter(colIdx);
    const cell = rSum.getCell(colIdx);
    cell.value = hasDataRows
      ? {
          formula: `SUM(${colLetter}${firstDataRow}:${colLetter}${lastDataRow})`,
          result: colSums[pIdx],
        }
      : 0;
    cell.numFmt = '0';
    cell.alignment = { horizontal: 'right', vertical: 'middle' };
  });

  const totalColLetter = colIndexToLetter(totalCol);
  const grandCell = rSum.getCell(totalCol);
  grandCell.value = hasDataRows
    ? {
        formula: `SUM(${totalColLetter}${firstDataRow}:${totalColLetter}${lastDataRow})`,
        result: grandTotal,
      }
    : 0;
  grandCell.numFmt = '0';
  grandCell.alignment = { horizontal: 'right', vertical: 'middle' };

  for (let c = 1; c <= alertCol; c++) {
    const cell = rSum.getCell(c);
    cell.fill = solidFill(theme.rowFillArgb);
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: theme.rowFontArgb } };
    cell.border = THIN_BORDER;
  }

  return { endRow: sumRowIdx, headerProdRow: hdrProdRow };
}

function addArchiveSheet(wb: ExcelJS.Workbook, archive: ArchiveRecord[]) {
  const ws = wb.addWorksheet('Demand_Archive');
  const headers = [
    'Demand ID',
    'Date Time',
    'Vehicle No',
    'Route',
    'AG No',
    'DR Code',
    'Sales Order',
    'Farmer / Party Name',
    'Material Code',
    'Product Description',
    'Qty',
    'Status',
    'SAP OBD / Billing No',
    'Colour Code',
    'Channel / Market',
    'POS Code',
    'Order Date',
    'Original Pending Qty',
    'Distribution Channel',
    'Line Item No',
    'Plant',
    'Rate',
    'Rate Unit',
  ];
  const hdrRow = ws.addRow(headers);
  hdrRow.eachCell((cell) => {
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });

  archive.forEach((rec) => {
    const dtObj = new Date(rec.dateTime);
    const channelTxt = formatDispatchChannelLabel(rec.channel, rec.posCode);
    const rateVal = Number(rec.unitRate) || 0;
    const row = ws.addRow([
      rec.demandId,
      !Number.isNaN(dtObj.getTime()) ? dtObj : formatDisplayDateTime(rec.dateTime),
      rec.vehicleNo,
      rec.route,
      rec.agNo,
      rec.drCode,
      rec.salesOrder,
      rec.partyName,
      rec.materialCode,
      rec.productDescription,
      rec.qty,
      rec.status,
      rec.sapObdNo,
      rec.colorCode,
      rec.isManual ? `${channelTxt} (Manual)` : channelTxt,
      rec.posCode || '',
      rec.orderDate ? normalizeDateIso(rec.orderDate) : '',
      rec.originalPendingQty !== undefined ? rec.originalPendingQty : rec.qty,
      rec.distributionChannel || '',
      rec.lineItemNo || '',
      rec.plantCode || '',
      rateVal > 0 ? rateVal : '',
      rateVal > 0 ? rec.rateUnit || 'BAG' : '',
    ]);
    const colorTheme = getDemandColorHexTheme(rec.colorCode || 'CLR-001');

    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
      if (colNum === 2 && cell.value instanceof Date) {
        cell.numFmt = 'dd.mm.yyyy hh:mm';
      }
      if (colNum === 11) {
        cell.numFmt = '0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
      if (colNum === 22) {
        cell.numFmt = '#,##0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
      if (colNum === 14) {
        cell.fill = solidFill(colorTheme.rowFillArgb);
        cell.font = {
          name: 'Calibri',
          size: 10,
          bold: true,
          color: { argb: colorTheme.rowFontArgb },
        };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      }
    });
  });

  applySheetLayoutAndPrint(ws, 'demand_archive', 3, 20);
}

function addSapPunchSheet(wb: ExcelJS.Workbook, lines: SapPunchLine[]) {
  const ws = wb.addWorksheet('OBD_Punch_Sheet');
  const headers = [
    'SR',
    'Vehicle No',
    'Route',
    'AG No',
    'DR Code',
    'Sales Order',
    'Item No',
    'Dist. Chl',
    'Plant',
    'Material Code',
    'Product Description',
    'Dispatch Qty',
    'Channel / Market',
    'POS Code',
  ];
  const qtyCol = 12;
  const qtyColLetter = colIndexToLetter(qtyCol);
  const hdrRow = ws.addRow(headers);
  hdrRow.eachCell((cell) => {
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });

  let totalQty = 0;
  lines.forEach((l) => {
    totalQty += l.dispatchQty;
    const row = ws.addRow([
      l.sr,
      l.vehicleNo,
      l.route,
      l.agNo,
      l.drCode,
      l.salesOrder,
      l.lineItemNo || '',
      l.distributionChannel || formatDispatchChannelLabel(l.channel, l.posCode),
      l.plantCode || '',
      l.materialCode,
      l.productDescription,
      l.dispatchQty,
      formatDispatchChannelLabel(l.channel, l.posCode),
      l.posCode || '',
    ]);
    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
      if (colNum === qtyCol) {
        cell.numFmt = '0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });
  });

  if (lines.length > 0) {
    const sumRowIdx = lines.length + 2;
    const sumRow = ws.getRow(sumRowIdx);
    sumRow.getCell(qtyCol - 1).value = 'TOTAL QTY';
    sumRow.getCell(qtyCol).value = {
      formula: `SUM(${qtyColLetter}2:${qtyColLetter}${sumRowIdx - 1})`,
      result: totalQty,
    };
    sumRow.getCell(qtyCol).numFmt = '0';
    for (let c = 1; c <= headers.length; c++) {
      const cell = sumRow.getCell(c);
      cell.fill = solidFill('FFF1F5F9');
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
      if (c === qtyCol - 1 || c === qtyCol) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    }
  }

  applySheetLayoutAndPrint(ws, 'sap_punch', 2, 20);
}

function addRowWiseSheet(wb: ExcelJS.Workbook, lines: RowWiseDemandLine[]) {
  const ws = wb.addWorksheet('Demand_Row_Wise');
  const headers = [
    'SR',
    'Colour Code',
    'Demand ID',
    'Date Time',
    'Vehicle No',
    'Route',
    'AG No',
    'DR Code',
    'Sales Order',
    'SO Date',
    'Item No',
    'Dist. Chl',
    'Plant',
    'Farmer / Party Name',
    'Material Code',
    'Product Description',
    'Dispatch Qty',
    'Status',
    'SAP OBD / Billing No',
    'Channel / Market',
    'POS Code',
  ];
  const qtyCol = 17;
  const qtyColLetter = colIndexToLetter(qtyCol);
  const hdrRow = ws.addRow(headers);
  hdrRow.eachCell((cell) => {
    cell.fill = solidFill('FF0F766E');
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });

  let totalQty = 0;
  lines.forEach((line, idx) => {
    totalQty += line.qty;
    const theme = getDemandColorHexTheme(line.colorCode || 'CLR-001');
    const row = ws.addRow([
      idx + 1,
      line.colorCode,
      line.demandId,
      formatDisplayDateTime(line.dateTime),
      line.vehicleNo,
      line.route,
      line.agNo,
      line.drCode,
      line.salesOrder,
      line.orderDate ? formatDisplayDate(line.orderDate) : '',
      line.lineItemNo || '',
      line.distributionChannel || formatDispatchChannelLabel(line.channel, line.posCode),
      line.plantCode || '',
      line.partyName,
      line.materialCode,
      line.productDescription,
      line.qty,
      line.status,
      line.sapObdNo,
      formatDispatchChannelLabel(line.channel, line.posCode),
      line.posCode || '',
    ]);
    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.fill = solidFill(theme.rowFillArgb);
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: colNum === 2 || colNum === 5 || colNum === qtyCol,
        color: { argb: theme.rowFontArgb },
      };
      cell.border = THIN_BORDER;
      if (colNum === 1 || colNum === 6 || colNum === 7 || colNum === 10 || colNum === 11 || colNum === 12 || colNum === 13) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (colNum === qtyCol) {
        cell.numFmt = '0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    });
  });

  if (lines.length > 0) {
    const sumRowIdx = lines.length + 2;
    const sumRow = ws.getRow(sumRowIdx);
    sumRow.getCell(qtyCol - 1).value = 'TOTAL QTY';
    sumRow.getCell(qtyCol).value = {
      formula: `SUM(${qtyColLetter}2:${qtyColLetter}${sumRowIdx - 1})`,
      result: totalQty,
    };
    sumRow.getCell(qtyCol).numFmt = '0';
    for (let c = 1; c <= headers.length; c++) {
      const cell = sumRow.getCell(c);
      cell.fill = solidFill('FFE6F4F1');
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
      if (c === qtyCol - 1 || c === qtyCol) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    }
  }

  applySheetLayoutAndPrint(ws, 'row_wise', 5, 20);
}

function addProductTallySheet(wb: ExcelJS.Workbook, rows: ProductTallyRow[]) {
  const ws = wb.addWorksheet('Product_Tally');
  const headers = [
    'SR',
    'Material Code',
    'Product Description',
    'Pack Wt (Kg)',
    'Total Qty',
    'Est. Weight (MT)',
    'Vehicles',
    'Vehicle-Wise Breakup',
  ];
  const hdrRow = ws.addRow(headers);
  hdrRow.eachCell((cell) => {
    cell.fill = solidFill('FFBE185D');
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });

  let grandQty = 0;
  let grandMt = 0;
  rows.forEach((r) => {
    grandQty += r.totalQty;
    grandMt += r.totalMt;
    const breakup = r.vehicleBreakdown.map((v) => `${v.vehicleNo}: ${v.qty}`).join(', ');
    const row = ws.addRow([
      r.sr,
      r.materialCode,
      r.productDescription,
      r.unitWeightKg,
      r.totalQty,
      r.totalMt,
      r.vehicleCount,
      breakup,
    ]);
    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: colNum === 5 || colNum === 6,
        color: { argb: 'FF0F172A' },
      };
      cell.border = THIN_BORDER;
      if (colNum === 1 || colNum === 7) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (colNum === 4 || colNum === 6) {
        cell.numFmt = '0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 5) {
        cell.numFmt = '0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    });
  });

  if (rows.length > 0) {
    const sumRowIdx = rows.length + 2;
    const sumRow = ws.getRow(sumRowIdx);
    sumRow.getCell(4).value = 'GRAND TOTAL';
    sumRow.getCell(5).value = {
      formula: `SUM(E2:E${sumRowIdx - 1})`,
      result: grandQty,
    };
    sumRow.getCell(5).numFmt = '0';
    sumRow.getCell(6).value = {
      formula: `SUM(F2:F${sumRowIdx - 1})`,
      result: Math.round(grandMt * 1000) / 1000,
    };
    sumRow.getCell(6).numFmt = '0.00';
    for (let c = 1; c <= 8; c++) {
      const cell = sumRow.getCell(c);
      cell.fill = solidFill('FFFDF2F8');
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
      if (c >= 4 && c <= 6) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    }
  }

  applySheetLayoutAndPrint(ws, 'product_tally', 0, 18);
}

function addDailySummarySheet(wb: ExcelJS.Workbook, rows: VehicleSummaryRow[]) {
  const ws = wb.addWorksheet('Daily_Vehicle_Summary');
  const headers = [
    'SR',
    'Vehicle No',
    'Colour Codes',
    'Demands Count',
    'Routes',
    'Total Qty',
    'Est. Weight (MT)',
    'Status',
    'SAP OBD / Billing No',
  ];
  const hdrRow = ws.addRow(headers);
  hdrRow.eachCell((cell) => {
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });

  let grandTotal = 0;
  let grandMt = 0;
  rows.forEach((r) => {
    grandTotal += r.totalQty;
    grandMt += r.totalMt || 0;
    const row = ws.addRow([
      r.sr,
      r.vehicleNo,
      r.colorCodes.join(', '),
      r.demandsCount,
      r.routes.join(', '),
      r.totalQty,
      r.totalMt || 0,
      r.status,
      r.sapObdNo,
    ]);
    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
      if (colNum === 4 || colNum === 6) {
        cell.numFmt = '0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 7) {
        cell.numFmt = '0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });
  });

  if (rows.length > 0) {
    const sumRowIdx = rows.length + 2;
    const sumRow = ws.getRow(sumRowIdx);
    sumRow.getCell(5).value = 'GRAND TOTAL';
    sumRow.getCell(6).value = {
      formula: `SUM(F2:F${sumRowIdx - 1})`,
      result: grandTotal,
    };
    sumRow.getCell(6).numFmt = '0';
    sumRow.getCell(7).value = {
      formula: `SUM(G2:G${sumRowIdx - 1})`,
      result: Math.round(grandMt * 1000) / 1000,
    };
    sumRow.getCell(7).numFmt = '0.00';
    for (let c = 1; c <= 9; c++) {
      const cell = sumRow.getCell(c);
      cell.fill = solidFill('FFF1F5F9');
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
      if (c >= 5 && c <= 7) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    }
  }

  applySheetLayoutAndPrint(ws, 'daily_summary', 2, 18);
}

function addRemainingBalanceSheet(wb: ExcelJS.Workbook, rows: RemainingBalanceRow[]) {
  const ws = wb.addWorksheet('Remaining_Open_Balance');
  const headers = [
    'SR',
    'Route',
    'DR Code',
    'Sales Order',
    'Party Name',
    'Material Code',
    'Product Description',
    'SAP Open Qty',
    'Archived Planned Qty',
    'Remaining Balance',
    'Alert',
  ];
  const hdrRow = ws.addRow(headers);
  hdrRow.eachCell((cell) => {
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });

  rows.forEach((r, idx) => {
    const excelRowIdx = idx + 2;
    const row = ws.addRow([
      r.sr,
      r.route,
      r.drCode,
      r.salesOrder,
      r.partyName,
      r.materialCode,
      r.productDescription,
      r.sapOpenQty,
      r.archivedPlannedQty,
      { formula: `H${excelRowIdx}-I${excelRowIdx}`, result: r.remainingBalance },
      {
        formula: `IF(J${excelRowIdx}<0,"OVER PLANNED!",IF(AND(J${excelRowIdx}=0,I${excelRowIdx}>0),"FULLY PLANNED","BALANCE AVAILABLE"))`,
        result: r.alert,
      },
    ]);

    const isOver = r.alert === 'OVER PLANNED!';
    const isFull = r.alert === 'FULLY PLANNED';

    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: colNum === 10 || (colNum === 11 && isOver),
        color: { argb: isOver ? 'FF9C0006' : isFull && colNum === 11 ? 'FF166534' : 'FF0F172A' },
      };
      if (isOver) {
        cell.fill = CRIMSON_FILL;
      } else if (isFull && colNum === 11) {
        cell.fill = solidFill('FFDCFCE7');
      }
      cell.border = THIN_BORDER;
      if (colNum >= 8 && colNum <= 10) {
        cell.numFmt = '0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });
  });

  applySheetLayoutAndPrint(ws, 'remaining_balance', 0, 18);
}

function addCleanedDataSheet(wb: ExcelJS.Workbook, rows: CleanedOrderRow[]) {
  const ws = wb.addWorksheet('Cleaned_Data');
  const headers = [
    'Sales Order',
    'Sold-to Party',
    'Sold to Party Name',
    'Route',
    'Agency',
    'Product',
    'Product Description',
    'Open Quantity',
    'Channel / Market',
    'POS Code',
    'Order Date',
    'Distribution Channel',
    'Credit Block',
    'Overdue Days',
    'Overdue Amount',
    'Line Item No',
    'Plant',
    'Rate',
    'Rate Unit',
  ];
  const hdrRow = ws.addRow(headers);
  hdrRow.eachCell((cell) => {
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });

  rows.forEach((r) => {
    const channelLabel =
      r.channel === 'POS'
        ? 'POS'
        : r.channel === 'OPEN_MARKET'
        ? 'Open Market'
        : r.channel === 'SELF_PICKUP'
        ? 'Self Pickup'
        : r.channel === 'STANDARD'
        ? 'Standard'
        : '';
    const rateVal = Number(r.unitRate) || 0;
    const row = ws.addRow([
      r.salesOrder,
      r.drCode,
      r.partyName,
      r.route,
      r.agency,
      r.productCode,
      r.productDescription,
      r.openQuantity,
      channelLabel,
      r.posCode || '',
      r.orderDate ? normalizeDateIso(r.orderDate) : '',
      r.distributionChannel || '',
      r.creditBlock || '',
      r.overdueDays && r.overdueDays > 0 ? r.overdueDays : '',
      r.overdueAmount && r.overdueAmount > 0 ? r.overdueAmount : '',
      r.lineItemNo || '',
      r.plantCode || '',
      rateVal > 0 ? rateVal : '',
      rateVal > 0 ? r.rateUnit || 'BAG' : '',
    ]);
    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: colNum === 13 && Boolean(r.creditBlock),
        color: { argb: colNum === 13 && r.creditBlock ? 'FFB91C1C' : 'FF0F172A' },
      };
      cell.border = THIN_BORDER;
      if (colNum === 8 || colNum === 14 || colNum === 15) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
      if (colNum === 18) {
        cell.numFmt = '#,##0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });
  });

  applySheetLayoutAndPrint(ws, 'cleaned_data', 0, 18);
}

function addQuickInputSheet(
  wb: ExcelJS.Workbook,
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[],
  quickInput?: {
    vehicleNo: string;
    rawParties: string;
    routeFilter: string;
    freightRate?: number;
    freightMode?: string;
    transporter?: string;
    channel?: string;
    posCode?: string;
  },
  extraStats?: {
    totalReadyFg: number;
    totalProdGap: number;
    totalFreightPayable: number;
    currentMatrix?: DemandMatrixData | null;
    bagWeightKg?: number;
  }
) {
  const ws = wb.addWorksheet('Quick_Input');
  const bagKg = extraStats?.bagWeightKg || 50;

  const totalSapOpen = cleanedData.reduce((sum, r) => sum + (Number(r.openQuantity) || 0), 0);
  const totalArchivedQty = archive.reduce((sum, r) => sum + (Number(r.qty) || 0), 0);
  const remainingUnplanned = Math.max(0, totalSapOpen - totalArchivedQty);

  const CANVAS_BG = solidFill('FFF8FAFC');
  const SIDEBAR_BG = solidFill('FF0F172A');
  const SIDEBAR_ITEM_BG = solidFill('FF1E293B');
  const CARD_BORDER_ARG = 'FFCBD5E1';

  // Paint workspace canvas (#F8FAFC) + Dark Navy Sidebar (A1:B40) so sheet never looks like a raw grid
  for (let r = 1; r <= 42; r++) {
    for (let c = 1; c <= 20; c++) {
      ws.getCell(r, c).fill = c <= 2 ? SIDEBAR_BG : CANVAS_BG;
    }
  }

  // Build preview lines for Right Card (L5:R...) ahead so Row 3 & Row 6 totals match cleanly
  const previewLines: Array<{
    drCode: string;
    partyName: string;
    route: string;
    materialCode: string;
    productDescription: string;
    qty: number;
  }> = [];

  if (extraStats?.currentMatrix && extraStats.currentMatrix.rows.length > 0) {
    extraStats.currentMatrix.rows.forEach((row) => {
      extraStats.currentMatrix!.products.forEach((prod) => {
        const q = Number(row.quantities[prod.key]) || 0;
        if (q > 0) {
          previewLines.push({
            drCode: row.drCode,
            partyName: row.partyName,
            route: row.route,
            materialCode: prod.materialCode || prod.key,
            productDescription: prod.productDescription || prod.key,
            qty: q,
          });
        }
      });
    });
  } else {
    const rtFilter = (quickInput?.routeFilter || '').trim().toUpperCase();
    const rawTokens = (quickInput?.rawParties || '')
      .toUpperCase()
      .split(/[\s,;/]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    cleanedData
      .filter((r) => {
        if ((Number(r.openQuantity) || 0) <= 0) return false;
        if (rawTokens.length > 0) {
          const hay = `${r.drCode} ${r.salesOrder} ${r.partyName} ${r.posCode || ''}`.toUpperCase();
          return rawTokens.some((t) => hay.includes(t));
        }
        if (rtFilter && rtFilter !== 'ALL') {
          return (r.route || '').toUpperCase().includes(rtFilter);
        }
        return true;
      })
      .slice(0, 40)
      .forEach((r) => {
        previewLines.push({
          drCode: r.drCode,
          partyName: r.partyName,
          route: r.route || '-',
          materialCode: r.productCode,
          productDescription: r.productDescription || r.productCode,
          qty: Number(r.openQuantity) || 0,
        });
      });
  }

  // ---------------------------------------------------------------------------
  // LEFT DARK NAVY SIDEBAR (A1:B30) — Standard App View Navigation Rail
  // ---------------------------------------------------------------------------
  ws.mergeCells('A1:B1');
  const brandCell = ws.getCell('A1');
  brandCell.value = 'PNPL   |   DISPATCH OS';
  brandCell.fill = SIDEBAR_BG;
  brandCell.font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  brandCell.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

  const sidebarItems: Array<{ row: number; label: string; bg?: string; fg?: string }> = [
    { row: 3, label: 'Quick Search / Run' },
    { row: 5, label: 'VL06O Reco & Audit', bg: 'FF3B0764', fg: 'FFE9D5FF' },
    { row: 6, label: 'Apply All & Sync Live', bg: 'FF064E3B', fg: 'FF6EE7B7' },
    { row: 7, label: 'Archive Backups' },
    { row: 8, label: 'Pending & Prod Plan' },
    { row: 9, label: 'Route & FG Plan' },
    { row: 10, label: 'Freight & MIS Ledger' },
    { row: 11, label: 'Row-Wise Demand Sheet' },
    { row: 12, label: 'Demand View Matrix' },
    { row: 13, label: 'SAP Punch Sheet' },
    { row: 14, label: 'EOD Daily Summary' },
    { row: 15, label: 'Excel View Mode', bg: 'FF065F46', fg: 'FFA7F3D0' },
    { row: 16, label: 'Start New Day', bg: 'FF450A0A', fg: 'FFFCA5A5' },
  ];
  sidebarItems.forEach((item) => {
    ws.mergeCells(item.row, 1, item.row, 2);
    const cell = ws.getCell(item.row, 1);
    cell.value = `  ${item.label}`;
    cell.fill = item.bg ? solidFill(item.bg) : SIDEBAR_ITEM_BG;
    cell.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: item.fg || 'FFCBD5E1' } };
    cell.alignment = { horizontal: 'left', vertical: 'middle' };
  });

  // Hidden View Mode State Cell (A30: "STANDARD" vs "EXCEL")
  const modeCell = ws.getCell('A30');
  modeCell.value = 'STANDARD';
  modeCell.fill = SIDEBAR_BG;
  modeCell.font = { name: 'Calibri', size: 8, color: { argb: 'FF0F172A' } };

  // ---------------------------------------------------------------------------
  // ROW 1 & ROW 2 (D1:R2): STANDARD APP HEADER BAR + HORIZONTAL TAB STRIP
  // (Macro Setup_Demand_System overlays interactive shapes; [Excel View] switches to full 7-tab Emerald Ribbon)
  // ---------------------------------------------------------------------------
  ws.getRow(1).height = 25;
  for (let c = 4; c <= 18; c++) {
    const cell = ws.getRow(1).getCell(c);
    cell.fill = solidFill('FFFFFFFF');
    cell.border = {
      bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    };
  }
  ws.mergeCells('D1:F1');
  const breadcrumb = ws.getCell('D1');
  breadcrumb.value = 'Operations  /  Quick Input';
  breadcrumb.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
  breadcrumb.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

  const headerPills: Array<{ col: number; label: string; bg: string; fg: string }> = [
    { col: 8, label: 'Excel View', bg: 'FFECFDF5', fg: 'FF065F46' },
    { col: 10, label: 'Table Flex', bg: 'FFF8FAFC', fg: 'FF334155' },
    { col: 12, label: 'VL06O Audit', bg: 'FFFEF3C7', fg: 'FF92400E' },
    { col: 14, label: 'Freight & MIS', bg: 'FFEEF2FF', fg: 'FF3730A3' },
    { col: 16, label: 'Apply & Sync', bg: 'FFECFDF5', fg: 'FF065F46' },
    { col: 18, label: 'Import Pending', bg: 'FF2563EB', fg: 'FFFFFFFF' },
  ];
  headerPills.forEach((p) => {
    const c = ws.getRow(1).getCell(p.col);
    c.value = p.label;
    c.fill = solidFill(p.bg);
    c.font = { name: 'Calibri', size: 9, bold: true, color: { argb: p.fg } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
  });

  ws.getRow(2).height = 26;
  for (let c = 4; c <= 18; c++) {
    const cell = ws.getRow(2).getCell(c);
    cell.fill = solidFill('FFFFFFFF');
    cell.border = {
      bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    };
  }
  const appTabs: Array<{ col: number; label: string; active?: boolean }> = [
    { col: 4, label: 'ALL TABS' },
    { col: 5, label: 'Quick Input', active: true },
    { col: 6, label: 'Route Plan' },
    { col: 7, label: 'FG & Ops' },
    { col: 8, label: 'Demand View' },
    { col: 10, label: '360 Reco' },
    { col: 12, label: 'Row-Wise' },
    { col: 14, label: 'Prod Plan' },
    { col: 16, label: 'SAP Punch' },
    { col: 17, label: 'Freight Ledger' },
    { col: 18, label: 'Pending Data' },
  ];
  appTabs.forEach((t) => {
    const c = ws.getRow(2).getCell(t.col);
    c.value = t.label;
    c.fill = t.active ? solidFill('FFEFF6FF') : solidFill('FFFFFFFF');
    c.font = {
      name: 'Calibri',
      size: 9.5,
      bold: Boolean(t.active),
      color: { argb: t.active ? 'FF2563EB' : 'FF475569' },
    };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
  });

  // ---------------------------------------------------------------------------
  // ROW 3 (D3:R3): LIVE WORKBOOK KPI & VIEW INDICATOR STRIP
  // ---------------------------------------------------------------------------
  ws.getRow(3).height = 22;
  ws.mergeCells('D3:E3');
  const r3Title = ws.getCell('D3');
  r3Title.value = 'Quick Input  |  Live Workbook';
  r3Title.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF3730A3' } };
  r3Title.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

  const ribbonCells: Array<[number, ExcelJS.CellValue, string | null, string]> = [
    [6, 'SAP Open:', null, 'FF475563'],
    [
      7,
      {
        formula: 'IFERROR(SUM(INDEX(Cleaned_Data!$A:$CZ,0,MATCH("Open Quantity",Cleaned_Data!$1:$1,0))),0)',
        result: totalSapOpen,
      },
      '#,##0',
      'FF0F172A',
    ],
    [8, 'Planned:', null, 'FF475563'],
    [9, { formula: 'IFERROR(SUM(Demand_Archive!K:K),0)', result: totalArchivedQty }, '#,##0', 'FF065F46'],
    [10, { formula: 'MAX(0,G3-I3)', result: remainingUnplanned }, '"Rem: "#,##0', 'FF0F766E'],
    [12, 'FG:', null, 'FF475563'],
    [13, { formula: 'IFERROR(SUM(FG_Stock_Master!C2:C500),0)', result: extraStats?.totalReadyFg ?? 0 }, '#,##0', 'FF065F46'],
    [14, 'Prod Gap:', null, 'FF475563'],
    [
      15,
      {
        formula:
          'IFERROR(SUMIFS(Order_Production_Plan!J3:J500,Order_Production_Plan!A3:A500,"<>TOTAL",Order_Production_Plan!C3:C500,"<>TOTAL PRODUCTION PLAN"),0)',
        result: extraStats?.totalProdGap ?? 0,
      },
      '#,##0',
      'FFB45309',
    ],
    [16, 'Freight (Rs):', null, 'FF475563'],
    [
      17,
      {
        formula:
          'IFERROR(SUMIF(Freight_Settlement_Ledger!A3:A1000,">0",INDEX(Freight_Settlement_Ledger!A3:AA1000,0,MATCH("Net Payable (Rs)",Freight_Settlement_Ledger!$2:$2,0))),0)',
        result: extraStats?.totalFreightPayable ?? 0,
      },
      '#,##0',
      'FF3730A3',
    ],
    [18, 'Standard App | Ctrl+Shift+E', null, 'FF2563EB'],
  ];

  for (let c = 4; c <= 18; c++) {
    const cell = ws.getRow(3).getCell(c);
    cell.fill = CANVAS_BG;
    cell.border = {
      bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    };
  }
  ribbonCells.forEach(([colIdx, val, fmt, colorArgb]) => {
    const c = ws.getRow(3).getCell(colIdx);
    c.value = val;
    c.font = {
      name: 'Calibri',
      size: 9.5,
      bold: colIdx === 7 || colIdx === 9 || colIdx === 10 || colIdx === 13 || colIdx === 15 || colIdx === 17 || colIdx === 18,
      color: { argb: colorArgb },
    };
    c.alignment = {
      horizontal: colIdx === 18 ? 'center' : colIdx === 6 || colIdx === 8 || colIdx === 12 || colIdx === 14 || colIdx === 16 ? 'right' : 'left',
      vertical: 'middle',
    };
    if (fmt) c.numFmt = fmt;
  });

  // Row 4: Crisp breathing gap
  ws.getRow(4).height = 8;

  // ---------------------------------------------------------------------------
  // LEFT WHITE CARD (D5:J24): QUICK INPUT — TYPED SEQUENCE DEMAND
  // ---------------------------------------------------------------------------
  ws.mergeCells('D5:J5');
  const leftBanner = ws.getCell('D5');
  leftBanner.value = 'Quick Input - Typed Sequence Demand';
  leftBanner.fill = solidFill('FFFFFFFF');
  leftBanner.font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FF0F172A' } };
  leftBanner.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
  for (let c = 4; c <= 10; c++) {
    ws.getCell(5, c).border = {
      top: { style: 'thin', color: { argb: CARD_BORDER_ARG } },
      left: c === 4 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : undefined,
      right: c === 10 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : undefined,
    };
  }

  // Rows 6..10: White Action Deck Area (VBA Setup_Demand_System overlays 25 colorful app-style Shape pills here!)
  for (let r = 6; r <= 10; r++) {
    ws.getRow(r).height = 25;
    for (let c = 4; c <= 10; c++) {
      const cell = ws.getCell(r, c);
      cell.fill = solidFill('FFFFFFFF');
      cell.border = {
        left: c === 4 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : undefined,
        right: c === 10 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : undefined,
      };
    }
  }
  ws.mergeCells('D7:J8');
  const deckNote = ws.getCell('D7');
  deckNote.value =
    'APP ACTION BUTTONS (D6:J10) — .xlsm mein kholne ya LAUNCH_EXCEL_SOFTWARE.bat / Alt+F8 -> Setup_Demand_System chalane par yahan 25 App Buttons + Standard/Excel View Switcher live ho jayenge.';
  deckNote.fill = solidFill('FFEEF2FF');
  deckNote.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF3730A3' } };
  deckNote.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

  // Row 11: Live Demand Summary Bar inside card
  ws.mergeCells('D11:E11');
  ws.getCell('D11').value = 'Live Demand Total:';
  ws.getCell('D11').font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
  ws.getCell('D11').alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

  ws.mergeCells('F11:G11');
  ws.getCell('F11').value = { formula: 'IFERROR(SUM(Demand_Archive!K:K),0)', result: totalArchivedQty };
  ws.getCell('F11').numFmt = '"Planned: "#,##0" Bags"';
  ws.getCell('F11').font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
  ws.getCell('F11').alignment = { horizontal: 'left', vertical: 'middle' };

  ws.mergeCells('H11:I11');
  ws.getCell('H11').value = {
    formula: `IFERROR(ROUND(SUM(Demand_Archive!K:K)*${bagKg}/1000,2),0)`,
    result: Number(((totalArchivedQty * bagKg) / 1000).toFixed(2)),
  };
  ws.getCell('H11').numFmt = '"Load: "0.00" MT"';
  ws.getCell('H11').font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
  ws.getCell('H11').alignment = { horizontal: 'left', vertical: 'middle' };

  ws.getCell('J11').value = {
    formula: 'IFERROR(MAX(0,COUNTA(Cleaned_Data!A:A)-1),0)',
    result: cleanedData.length,
  };
  ws.getCell('J11').numFmt = '#,##0" Open"';
  ws.getCell('J11').font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF059669' } };
  ws.getCell('J11').alignment = { horizontal: 'right', vertical: 'middle' };
  for (let c = 4; c <= 10; c++) {
    const cell = ws.getCell(11, c);
    cell.fill = CANVAS_BG;
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
      left: c === 4 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : undefined,
      right: c === 10 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : undefined,
    };
  }

  // Row 12: Form Table Header (# | Sheet Field | Active Entry Cell & Smart Helpers | Cell / Key)
  ws.getCell('D12').value = '#';
  ws.getCell('E12').value = 'Sheet Field';
  ws.mergeCells('F12:I12');
  ws.getCell('F12').value = 'Active Entry Cell & Smart Helpers';
  ws.getCell('J12').value = 'Cell / Key';
  for (let c = 4; c <= 10; c++) {
    const cell = ws.getCell(12, c);
    cell.fill = solidFill('FFF1F5F9');
    cell.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF334155' } };
    cell.alignment = { horizontal: c === 4 || c === 10 ? 'center' : 'left', vertical: 'middle' };
    cell.border = {
      top: { style: 'thin', color: { argb: CARD_BORDER_ARG } },
      bottom: { style: 'thin', color: { argb: CARD_BORDER_ARG } },
      left: c === 4 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : { style: 'thin', color: { argb: 'FFE2E8F0' } },
      right: c === 10 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : { style: 'thin', color: { argb: 'FFE2E8F0' } },
    };
  }

  // Rows 13..18: Active Entry Grid (F13 = Gaadi No, F14 = Parties/DR Order, F15 = Route Filter)
  const formRows: Array<{
    rowIdx: number;
    sr: number;
    field: string;
    value: ExcelJS.CellValue;
    keyHint: string;
    height: number;
    highlight?: boolean;
    readOnly?: boolean;
  }> = [
    {
      rowIdx: 13,
      sr: 1,
      field: 'GAADI NO',
      value: quickInput?.vehicleNo || '',
      keyHint: 'F13 · Enter',
      height: 27,
      highlight: true,
    },
    {
      rowIdx: 14,
      sr: 2,
      field: 'PARTIES / DR ORDER',
      value: quickInput?.rawParties || '',
      keyHint: 'F14 · Space/Comma',
      height: 44,
      highlight: true,
    },
    {
      rowIdx: 15,
      sr: 3,
      field: 'ROUTE FILTER',
      value: quickInput?.routeFilter || '',
      keyHint: 'F15 · Optional',
      height: 23,
    },
    {
      rowIdx: 16,
      sr: 4,
      field: 'DISPATCH CHANNEL',
      value: quickInput?.channel || 'STANDARD',
      keyHint: 'F16 · Std/POS/OM',
      height: 22,
    },
    {
      rowIdx: 17,
      sr: 5,
      field: 'POS CODE / FREIGHT',
      value: quickInput?.posCode || (quickInput?.freightRate ? String(quickInput.freightRate) : ''),
      keyHint: 'F17 · POS / Rs',
      height: 22,
    },
    {
      rowIdx: 18,
      sr: 6,
      field: 'TRANSPORTER (AUTO)',
      value: {
        formula: 'IFERROR(INDEX(Vehicle_Master!C:C,MATCH(F13,Vehicle_Master!B:B,0)),"")',
        result: quickInput?.transporter || '',
      },
      keyHint: 'F18 · Auto',
      height: 22,
      readOnly: true,
    },
  ];

  formRows.forEach((item) => {
    const r = item.rowIdx;
    ws.getRow(r).height = item.height;

    const cSr = ws.getCell(r, 4);
    cSr.value = item.sr;
    cSr.fill = CANVAS_BG;
    cSr.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF64748B' } };
    cSr.alignment = { horizontal: 'center', vertical: 'middle' };

    const cLbl = ws.getCell(r, 5);
    cLbl.value = item.field;
    cLbl.fill = item.highlight ? solidFill('FFEEF2FF') : CANVAS_BG;
    cLbl.font = {
      name: 'Calibri',
      size: 10,
      bold: true,
      color: { argb: item.highlight ? 'FF3730A3' : 'FF1E293B' },
    };
    cLbl.alignment = { horizontal: 'left', vertical: 'middle' };

    ws.mergeCells(r, 6, r, 9);
    const cInp = ws.getCell(r, 6);
    cInp.value = item.value;
    cInp.numFmt = '@';
    cInp.fill = item.readOnly ? solidFill('FFF1F5F9') : solidFill('FFFFFFFF');
    cInp.font = {
      name: 'Calibri',
      size: 10.5,
      bold: Boolean(item.highlight),
      color: { argb: 'FF0F172A' },
    };
    cInp.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };

    const cKey = ws.getCell(r, 10);
    cKey.value = item.keyHint;
    cKey.fill = CANVAS_BG;
    cKey.font = { name: 'Consolas', size: 8.5, color: { argb: 'FF475569' } };
    cKey.alignment = { horizontal: 'center', vertical: 'middle' };

    for (let c = 4; c <= 10; c++) {
      const cell = ws.getCell(r, c);
      const isInpBox = c >= 6 && c <= 9 && item.highlight;
      cell.border = {
        top: isInpBox ? { style: 'medium', color: { argb: 'FF6366F1' } } : { style: 'thin', color: { argb: 'FFE2E8F0' } },
        bottom: isInpBox
          ? { style: 'medium', color: { argb: 'FF6366F1' } }
          : r === 18
          ? { style: 'thin', color: { argb: CARD_BORDER_ARG } }
          : { style: 'thin', color: { argb: 'FFE2E8F0' } },
        left:
          c === 4
            ? { style: 'thin', color: { argb: CARD_BORDER_ARG } }
            : isInpBox && c === 6
            ? { style: 'medium', color: { argb: 'FF6366F1' } }
            : { style: 'thin', color: { argb: 'FFE2E8F0' } },
        right:
          c === 10
            ? { style: 'thin', color: { argb: CARD_BORDER_ARG } }
            : isInpBox && c === 9
            ? { style: 'medium', color: { argb: 'FF6366F1' } }
            : { style: 'thin', color: { argb: 'FFE2E8F0' } },
      };
    }
  });

  // Row 19: Breathing space
  ws.getRow(19).height = 8;

  // Rows 20..24: Compact 2-Column Live KPI Formula Dashboard Card (D20:J24)
  ws.mergeCells('D20:J20');
  const kpiHdr = ws.getCell('D20');
  kpiHdr.value = 'LIVE DISPATCH & PRODUCTION FORMULA DASHBOARD';
  kpiHdr.fill = solidFill('FF1E293B');
  kpiHdr.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  kpiHdr.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
  ws.getRow(20).height = 22;

  const kpiPairs: Array<{
    rowIdx: number;
    leftLbl: string;
    leftFormula: string;
    leftRes: number;
    rightLbl: string;
    rightFormula: string;
    rightRes: number;
  }> = [
    {
      rowIdx: 21,
      leftLbl: 'SAP Open Qty',
      leftFormula: 'IFERROR(SUM(INDEX(Cleaned_Data!$A:$CZ,0,MATCH("Open Quantity",Cleaned_Data!$1:$1,0))),0)',
      leftRes: totalSapOpen,
      rightLbl: 'Ready FG Stock',
      rightFormula: 'IFERROR(SUM(FG_Stock_Master!C2:C500),0)',
      rightRes: extraStats?.totalReadyFg ?? 0,
    },
    {
      rowIdx: 22,
      leftLbl: 'Archived Planned',
      leftFormula: 'IFERROR(SUM(Demand_Archive!K:K),0)',
      leftRes: totalArchivedQty,
      rightLbl: 'Net Prod Gap',
      rightFormula:
        'IFERROR(SUMIFS(Order_Production_Plan!J3:J500,Order_Production_Plan!A3:A500,"<>TOTAL",Order_Production_Plan!C3:C500,"<>TOTAL PRODUCTION PLAN"),0)',
      rightRes: extraStats?.totalProdGap ?? 0,
    },
    {
      rowIdx: 23,
      leftLbl: 'Unplanned Balance',
      leftFormula: 'MAX(0,F21-F22)',
      leftRes: remainingUnplanned,
      rightLbl: 'Net Freight (Rs)',
      rightFormula:
        'IFERROR(SUMIF(Freight_Settlement_Ledger!A3:A1000,">0",INDEX(Freight_Settlement_Ledger!A3:AA1000,0,MATCH("Net Payable (Rs)",Freight_Settlement_Ledger!$2:$2,0))),0)',
      rightRes: extraStats?.totalFreightPayable ?? 0,
    },
    {
      rowIdx: 24,
      leftLbl: 'Pending Order Lines',
      leftFormula: 'IFERROR(MAX(0,COUNTA(Cleaned_Data!A:A)-1),0)',
      leftRes: cleanedData.length,
      rightLbl: 'Archived Lines',
      rightFormula: 'IFERROR(MAX(0,COUNTA(Demand_Archive!A:A)-1),0)',
      rightRes: archive.length,
    },
  ];

  kpiPairs.forEach((kp) => {
    const r = kp.rowIdx;
    ws.getRow(r).height = 22;
    ws.mergeCells(r, 4, r, 5);
    ws.getCell(r, 4).value = kp.leftLbl;
    ws.getCell(r, 4).fill = solidFill('FFF1F5F9');
    ws.getCell(r, 4).font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF334155' } };
    ws.getCell(r, 4).alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

    ws.mergeCells(r, 6, r, 7);
    ws.getCell(r, 6).value = { formula: kp.leftFormula, result: kp.leftRes };
    ws.getCell(r, 6).fill = solidFill('FFFFFFFF');
    ws.getCell(r, 6).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    ws.getCell(r, 6).numFmt = '#,##0';
    ws.getCell(r, 6).alignment = { horizontal: 'right', vertical: 'middle' };

    ws.mergeCells(r, 8, r, 9);
    ws.getCell(r, 8).value = kp.rightLbl;
    ws.getCell(r, 8).fill = solidFill('FFF1F5F9');
    ws.getCell(r, 8).font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF334155' } };
    ws.getCell(r, 8).alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

    ws.getCell(r, 10).value = { formula: kp.rightFormula, result: kp.rightRes };
    ws.getCell(r, 10).fill = solidFill('FFFFFFFF');
    ws.getCell(r, 10).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    ws.getCell(r, 10).numFmt = '#,##0';
    ws.getCell(r, 10).alignment = { horizontal: 'right', vertical: 'middle' };

    for (let c = 4; c <= 10; c++) {
      ws.getCell(r, c).border = {
        top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        bottom: r === 24 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : { style: 'thin', color: { argb: 'FFE2E8F0' } },
        left: c === 4 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : { style: 'thin', color: { argb: 'FFE2E8F0' } },
        right: c === 10 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : { style: 'thin', color: { argb: 'FFE2E8F0' } },
      };
    }
  });

  // ---------------------------------------------------------------------------
  // RIGHT WHITE CARD (L5:R...): PRE-DEMAND AGENCY & SKU TABLE
  // ---------------------------------------------------------------------------
  ws.mergeCells('L5:R5');
  const preHdr = ws.getCell('L5');
  preHdr.value = 'Pre-Demand Agency & SKU Table — Live Workbook Preview';
  preHdr.fill = solidFill('FFFFFFFF');
  preHdr.font = { name: 'Calibri', size: 11.5, bold: true, color: { argb: 'FF0F172A' } };
  preHdr.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
  for (let c = 12; c <= 18; c++) {
    ws.getCell(5, c).border = {
      top: { style: 'thin', color: { argb: CARD_BORDER_ARG } },
      left: c === 12 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : undefined,
      right: c === 18 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : undefined,
    };
  }

  const lastPreRow = Math.max(8, 7 + previewLines.length);
  const r6 = ws.getRow(6);
  r6.getCell(12).value = 'Gaadi:';
  r6.getCell(13).value = { formula: 'IF(F13="","UNASSIGNED",F13)', result: quickInput?.vehicleNo || 'UNASSIGNED' };
  r6.getCell(14).value = 'Preview Bags:';
  r6.getCell(15).value = {
    formula: `IFERROR(SUM(R8:R${lastPreRow}),0)`,
    result: previewLines.reduce((s, x) => s + x.qty, 0),
  };
  r6.getCell(16).value = 'Load MT:';
  r6.getCell(17).value = {
    formula: `IFERROR(ROUND(O6*${bagKg}/1000,2),0)`,
    result: Number(((previewLines.reduce((s, x) => s + x.qty, 0) * bagKg) / 1000).toFixed(2)),
  };
  r6.getCell(18).value = `${previewLines.length} lines`;
  for (let c = 12; c <= 18; c++) {
    const cell = r6.getCell(c);
    cell.fill = CANVAS_BG;
    cell.font = {
      name: 'Calibri',
      size: 9.5,
      bold: c === 13 || c === 15 || c === 17 || c === 18,
      color: { argb: c % 2 === 1 ? 'FF0F172A' : 'FF475569' },
    };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      left: c === 12 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : { style: 'thin', color: { argb: 'FFE2E8F0' } },
      right: c === 18 ? { style: 'thin', color: { argb: CARD_BORDER_ARG } } : { style: 'thin', color: { argb: 'FFE2E8F0' } },
    };
    if (c === 15) cell.numFmt = '#,##0';
    if (c === 17) cell.numFmt = '0.00';
  }

  ['SR', 'DR Code', 'Party Name', 'Route', 'Material Code', 'Product Description', 'Qty (Bags)'].forEach(
    (h, idx) => {
      const c = ws.getRow(7).getCell(12 + idx);
      c.value = h;
      c.fill = solidFill('FFF1F5F9');
      c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E293B' } };
      c.border = THIN_BORDER;
      c.alignment = { horizontal: idx === 0 || idx === 6 ? 'right' : 'left', vertical: 'middle' };
    }
  );

  const DR_EXCEL_PALETTE = [
    { fill: 'FFEFF6FF', header: 'FFDBEAFE', text: 'FF1E3A8A' }, // #1 Blue
    { fill: 'FFECFDF5', header: 'FFD1FAE5', text: 'FF065F46' }, // #2 Emerald
    { fill: 'FFEEF2FF', header: 'FFE0E7FF', text: 'FF3730A3' }, // #3 Indigo
    { fill: 'FFFFFBEB', header: 'FFFEF3C7', text: 'FF92400E' }, // #4 Amber
    { fill: 'FFFFF1F2', header: 'FFFFE4E6', text: 'FF9F1239' }, // #5 Rose
    { fill: 'FFF0FDFA', header: 'FFCCFBF1', text: 'FF115E59' }, // #6 Teal
    { fill: 'FFFFF7ED', header: 'FFFFEDD5', text: 'FF9A3412' }, // #7 Orange
    { fill: 'FFF1F5F9', header: 'FFE2E8F0', text: 'FF1E293B' }, // #8 Slate
  ];
  const drGroupSeqMap = new Map<string, number>();
  const drGroupMeta: Array<{ seqIdx: number; drCode: string; partyName: string }> = [];
  previewLines.forEach((ln) => {
    const k = (ln.drCode || ln.partyName || 'PARTY').trim().toUpperCase();
    if (!drGroupSeqMap.has(k)) {
      const seqIdx = drGroupMeta.length + 1;
      drGroupSeqMap.set(k, seqIdx);
      drGroupMeta.push({ seqIdx, drCode: ln.drCode, partyName: ln.partyName });
    }
  });

  previewLines.forEach((ln, idx) => {
    const r = 8 + idx;
    const row = ws.getRow(r);
    if (row.height < 21) row.height = 21;
    const grpKey = (ln.drCode || ln.partyName || 'PARTY').trim().toUpperCase();
    const seqIdx = drGroupSeqMap.get(grpKey) || 1;
    const pal = DR_EXCEL_PALETTE[(seqIdx - 1) % DR_EXCEL_PALETTE.length];
    const drDisplay = `#${seqIdx} ${ln.drCode}`;
    [idx + 1, drDisplay, ln.partyName, ln.route, ln.materialCode, ln.productDescription, ln.qty].forEach(
      (v, ci) => {
        const cell = row.getCell(12 + ci);
        cell.value = v;
        cell.fill = solidFill(ci === 1 ? pal.header : pal.fill);
        cell.font = {
          name: 'Calibri',
          size: 9.5,
          bold: ci === 1 || ci === 6,
          color: { argb: ci === 1 ? pal.text : 'FF0F172A' },
        };
        cell.border = THIN_BORDER;
        cell.alignment = { horizontal: ci === 0 || ci === 6 ? 'right' : 'left', vertical: 'middle' };
        if (ci === 6) cell.numFmt = '#,##0';
      }
    );
  });

  if (previewLines.length > 0) {
    const totR = 8 + previewLines.length;
    const totRow = ws.getRow(totR);
    totRow.height = 23;
    totRow.getCell(12).value = '';
    totRow.getCell(14).value = 'PREVIEW TOTAL';
    totRow.getCell(18).value = {
      formula: `SUM(R8:R${totR - 1})`,
      result: previewLines.reduce((s, x) => s + x.qty, 0),
    };
    totRow.getCell(18).numFmt = '#,##0';
    for (let c = 12; c <= 18; c++) {
      const cell = totRow.getCell(c);
      cell.fill = solidFill('FFEEF2FF');
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF3730A3' } };
      cell.border = THIN_BORDER;
      if (c === 18) cell.alignment = { horizontal: 'right', vertical: 'middle' };
    }

    // Color-coded Agency x SKU Matrix Preview directly below PREVIEW TOTAL
    if (drGroupMeta.length > 0) {
      const skuMap = new Map<
        string,
        { label: string; byGrp: Map<string, number> }
      >();
      previewLines.forEach((ln) => {
        const skuKey = (ln.materialCode || ln.productDescription || 'SKU').trim().toUpperCase();
        const grpKey = (ln.drCode || ln.partyName || 'PARTY').trim().toUpperCase();
        if (!skuMap.has(skuKey)) {
          skuMap.set(skuKey, {
            label: ln.productDescription || ln.materialCode,
            byGrp: new Map<string, number>(),
          });
        }
        const entry = skuMap.get(skuKey)!;
        entry.byGrp.set(grpKey, (entry.byGrp.get(grpKey) || 0) + ln.qty);
      });

      const matrixTitleRow = totR + 2;
      const matrixEndCol = 12 + drGroupMeta.length + 1;
      ws.mergeCells(matrixTitleRow, 12, matrixTitleRow, matrixEndCol);
      const mtxBanner = ws.getCell(matrixTitleRow, 12);
      mtxBanner.value = `Pre-Demand Agency x SKU Matrix (${skuMap.size} SKUs x ${drGroupMeta.length} Agencies)`;
      mtxBanner.fill = solidFill('FF0F172A');
      mtxBanner.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      mtxBanner.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
      ws.getRow(matrixTitleRow).height = 22;

      const mtxHdrRow = matrixTitleRow + 1;
      ws.getRow(mtxHdrRow).height = 24;
      const skuHdrCell = ws.getCell(mtxHdrRow, 12);
      skuHdrCell.value = 'SKU / Product';
      skuHdrCell.fill = solidFill('FFF1F5F9');
      skuHdrCell.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
      skuHdrCell.border = THIN_BORDER;
      skuHdrCell.alignment = { horizontal: 'left', vertical: 'middle' };

      drGroupMeta.forEach((grp, gi) => {
        const pal = DR_EXCEL_PALETTE[(grp.seqIdx - 1) % DR_EXCEL_PALETTE.length];
        const cell = ws.getCell(mtxHdrRow, 13 + gi);
        cell.value = `#${grp.seqIdx} ${grp.drCode}`;
        cell.fill = solidFill(pal.header);
        cell.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: pal.text } };
        cell.border = THIN_BORDER;
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        if (13 + gi > 18) {
          ws.getColumn(13 + gi).width = 13.5;
        }
      });

      const totHdrCell = ws.getCell(mtxHdrRow, matrixEndCol);
      totHdrCell.value = 'SKU Total';
      totHdrCell.fill = solidFill('FFF1F5F9');
      totHdrCell.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF1E3A8A' } };
      totHdrCell.border = THIN_BORDER;
      totHdrCell.alignment = { horizontal: 'right', vertical: 'middle' };
      if (matrixEndCol > 18) {
        ws.getColumn(matrixEndCol).width = 12.5;
      }

      const firstDataRow = mtxHdrRow + 1;
      let curRowIdx = firstDataRow;
      skuMap.forEach((sku) => {
        const r = ws.getRow(curRowIdx);
        r.height = 20;
        const lblCell = r.getCell(12);
        lblCell.value = sku.label;
        lblCell.fill = solidFill('FFFFFFFF');
        lblCell.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
        lblCell.border = THIN_BORDER;
        lblCell.alignment = { horizontal: 'left', vertical: 'middle' };

        let rowSum = 0;
        drGroupMeta.forEach((grp, gi) => {
          const grpKey = (grp.drCode || grp.partyName || 'PARTY').trim().toUpperCase();
          const val = sku.byGrp.get(grpKey) || 0;
          rowSum += val;
          const pal = DR_EXCEL_PALETTE[(grp.seqIdx - 1) % DR_EXCEL_PALETTE.length];
          const c = r.getCell(13 + gi);
          c.value = val > 0 ? val : 0;
          c.fill = solidFill(val > 0 ? pal.fill : 'FFFFFFFF');
          c.font = {
            name: 'Calibri',
            size: 9.5,
            bold: val > 0,
            color: { argb: val > 0 ? 'FF0F172A' : 'FF94A3B8' },
          };
          c.border = THIN_BORDER;
          c.alignment = { horizontal: 'right', vertical: 'middle' };
          c.numFmt = '#,##0';
        });

        const firstColLetter = ws.getColumn(13).letter;
        const lastAgLetter = ws.getColumn(12 + drGroupMeta.length).letter;
        const rowTotCell = r.getCell(matrixEndCol);
        rowTotCell.value = {
          formula: `SUM(${firstColLetter}${curRowIdx}:${lastAgLetter}${curRowIdx})`,
          result: rowSum,
        };
        rowTotCell.fill = solidFill('FFF8FAFC');
        rowTotCell.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF1E3A8A' } };
        rowTotCell.border = THIN_BORDER;
        rowTotCell.alignment = { horizontal: 'right', vertical: 'middle' };
        rowTotCell.numFmt = '#,##0';
        curRowIdx += 1;
      });

      const lastDataRow = curRowIdx - 1;
      const mtxFootRow = ws.getRow(curRowIdx);
      mtxFootRow.height = 22;
      const footLbl = mtxFootRow.getCell(12);
      footLbl.value = 'Agency Total';
      footLbl.fill = solidFill('FFF1F5F9');
      footLbl.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
      footLbl.border = THIN_BORDER;

      let grandSum = 0;
      drGroupMeta.forEach((grp, gi) => {
        const grpKey = (grp.drCode || grp.partyName || 'PARTY').trim().toUpperCase();
        let colSum = 0;
        skuMap.forEach((s) => {
          colSum += s.byGrp.get(grpKey) || 0;
        });
        grandSum += colSum;
        const colLetter = ws.getColumn(13 + gi).letter;
        const c = mtxFootRow.getCell(13 + gi);
        c.value = {
          formula: `SUM(${colLetter}${firstDataRow}:${colLetter}${lastDataRow})`,
          result: colSum,
        };
        c.fill = solidFill('FFF1F5F9');
        c.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
        c.border = THIN_BORDER;
        c.alignment = { horizontal: 'right', vertical: 'middle' };
        c.numFmt = '#,##0';
      });
      const grandLetter = ws.getColumn(matrixEndCol).letter;
      const grandCell = mtxFootRow.getCell(matrixEndCol);
      grandCell.value = {
        formula: `SUM(${grandLetter}${firstDataRow}:${grandLetter}${lastDataRow})`,
        result: grandSum,
      };
      grandCell.fill = solidFill('FFEEF2FF');
      grandCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF3730A3' } };
      grandCell.border = THIN_BORDER;
      grandCell.alignment = { horizontal: 'right', vertical: 'middle' };
      grandCell.numFmt = '#,##0';
    }
  } else {
    ws.mergeCells('L8:R10');
    const emptyPre = ws.getCell('L8');
    emptyPre.value =
      'Left side me Gaadi No (F13) aur DR Code / Agency No (F14) dalen — ya Demand Generate (Button 1) chalayein.';
    emptyPre.fill = solidFill('FFFFFFFF');
    emptyPre.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF64748B' } };
    emptyPre.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    emptyPre.border = THIN_BORDER;
  }

  applySheetLayoutAndPrint(ws, 'quick_input', 5, 21);
  ws.properties.tabColor = { argb: 'FF0F172A' };
  // Default open looks like Standard Web App (gridlines OFF, headings hidden in XLSM Standard Mode)
  ws.views = [{ state: 'frozen', ySplit: 2, showGridLines: false, zoomScale: 90 }];

  // Exact 18-column widths: A:B Dark Navy Sidebar | C Spacer | D:J Left Card | K Gutter | L:R Right Card
  ws.getColumn(1).width = 3.2;
  ws.getColumn(2).width = 23.5;
  ws.getColumn(3).width = 1.8;
  ws.getColumn(4).width = 5.5;
  ws.getColumn(5).width = 21.5;
  ws.getColumn(6).width = 14.5;
  ws.getColumn(7).width = 14.5;
  ws.getColumn(8).width = 14.5;
  ws.getColumn(9).width = 14.5;
  ws.getColumn(10).width = 16;
  ws.getColumn(11).width = 2.2;
  ws.getColumn(12).width = 22;
  ws.getColumn(13).width = 12.5;
  ws.getColumn(14).width = 24;
  ws.getColumn(15).width = 12.5;
  ws.getColumn(16).width = 12.5;
  ws.getColumn(17).width = 26;
  ws.getColumn(18).width = 12.5;

  ws.getRow(1).height = 25;
  ws.getRow(2).height = 26;
  ws.getRow(3).height = 22;
  ws.getRow(4).height = 8;
  ws.getRow(5).height = 28;
  for (let r = 6; r <= 10; r++) ws.getRow(r).height = 25;
  ws.getRow(11).height = 22;
  ws.getRow(12).height = 22;
  ws.getRow(13).height = 27;
  ws.getRow(14).height = 44;
  ws.getRow(15).height = 23;
  ws.getRow(16).height = 22;
  ws.getRow(17).height = 22;
  ws.getRow(18).height = 22;
  ws.getRow(19).height = 8;
  ws.getRow(20).height = 22;
}

function addVbaSetupGuideSheet(wb: ExcelJS.Workbook) {
  const ws = wb.addWorksheet('VBA_Macro_Setup');
  ws.properties.tabColor = { argb: 'FF334155' };

  ws.mergeCells('A1:D1');
  const title = ws.getCell('A1');
  title.value = 'GAADIDISPATCH V18 — DUAL-VIEW OFFLINE APP (STANDARD VIEW + EXCEL VIEW + 25 MACROS)';
  title.fill = NAVY_HEADER_FILL;
  title.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  title.alignment = { horizontal: 'left', vertical: 'middle' };
  ws.getRow(1).height = 28;

  const steps: Array<[string, string, string]> = [
    [
      'STEP 1',
      '1-Click Offline App (.xlsm) Launch',
      'ZIP extract karke LAUNCH_EXCEL_SOFTWARE.bat double-click karein — bina Excel jaisa dikhe seedha Standard App View (Dark Sidebar + Clean Top Tabs + Hidden Excel Chrome) mein open hoga!',
    ],
    [
      'STEP 2',
      '1-Click Standard View <-> Excel View Toggle',
      'App header ya Sidebar mein [Excel View] button (ya Ctrl+Shift+E) dabane par 1 click mein poori 7-Tab Excel Ribbon + Gridlines + Formula Bar aa jayegi; [Standard View] se wapas pure App look mein!',
    ],
    [
      'STEP 3',
      'Manual Alt+F11 Option (8 .bas + ThisWorkbook)',
      'Agar manually banani ho: Alt+F11 -> 8 .bas files (Mod1..Mod8) import karein, ThisWorkbook mein ThisWorkbook_AppMode_Event.txt aur Demand_View mein Demand_View_AutoSave_Event.txt paste karein, phir Alt+F8 -> Setup_Demand_System chalayein.',
    ],
    [
      'STEP 4',
      'Save As Macro-Enabled (.xlsm)',
      'File -> Save As -> "Excel Macro-Enabled Workbook (*.xlsm)" save karein. Har close/switch par Excel Ribbon safely restore rehti hai; Ctrl+Q se turant Quick_Input App Screen par laut sakte hain.',
    ],
  ];

  steps.forEach(([step, heading, desc], idx) => {
    const r = 3 + idx;
    const row = ws.getRow(r);
    row.getCell(1).value = step;
    row.getCell(2).value = heading;
    ws.mergeCells(r, 3, r, 4);
    row.getCell(3).value = desc;

    row.getCell(1).fill = solidFill('FFDBEAFE');
    row.getCell(1).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E3A8A' } };
    row.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };

    row.getCell(2).fill = solidFill('FFF8FAFC');
    row.getCell(2).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    row.getCell(2).alignment = { horizontal: 'left', vertical: 'middle' };

    row.getCell(3).fill = solidFill('FFFFFFFF');
    row.getCell(3).font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
    row.getCell(3).alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };

    for (let c = 1; c <= 4; c++) {
      row.getCell(c).border = THIN_BORDER;
    }
    row.height = 36;
  });

  const hdrRow = ws.getRow(9);
  ['#', 'Button Label (Quick_Input)', 'VBA Macro Name', 'Function / Parity with Web App'].forEach(
    (h, idx) => {
      const cell = hdrRow.getCell(idx + 1);
      cell.value = h;
      cell.fill = solidFill('FF0F766E');
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { horizontal: idx === 0 ? 'center' : 'left', vertical: 'middle' };
      cell.border = THIN_BORDER;
    }
  );
  hdrRow.height = 24;

  const macroIndex: Array<[number, string, string, string]> = [
    [1, '1. Generate Demand', 'Run_Demand_In_Typed_Sequence', 'Creates colour-coded truck matrix in exact typed order without double dispatch'],
    [2, '2. Save Edited Demand', 'Save_Current_Demand_Record', 'Saves Demand_View edits into Archive & syncs Merged, Individual, Row-Wise'],
    [3, '3. Preview Saved Demand', 'Preview_Saved_Demand', 'Search & load by CLR-xxx, Gaadi No, Demand ID, or ALL'],
    [4, '4. SAP Punch List', 'Export_SAP_Punch_List', 'Generates row-wise OBD_Punch_Sheet for SAP punching'],
    [5, '5. Backup Archive', 'Backup_Demand_Archive', 'Saves timestamped backup copy of Demand_Archive'],
    [6, '6. Deduct Archived Qty', 'Deduct_Archived_From_Cleaned', 'Subtracts planned qty from Cleaned_Data without double-deduction'],
    [7, '7. Delete Demand & Sync', 'Delete_Demand_And_Sync', 'Deletes wrong Demand ID and refreshes all synced sheets'],
    [8, '8. Daily Summary & Clear', 'Daily_Summary_And_Clear', 'Builds Daily_Vehicle_Summary and optionally clears Quick_Input'],
    [9, '9. Mark SAP OBD / Punched', 'Mark_SAP_OBD_Punched', 'Records SAP OBD / Billing No and updates status to SAP Punched'],
    [10, '10. Remaining Balance', 'Check_Remaining_Open_Balance', 'Compares SAP Open Qty vs Planned Qty with over-plan alerts'],
    [11, '11. Import Pending File', 'Import_Pending_Order_File', 'Imports fresh .xlsx/.xls/.csv pending SAP orders'],
    [12, '12. Apply All & Sync Everything', 'Apply_All_Logic_And_Sync_Everything', 'Normalizes unique Colour Codes & syncs all sheets + B&W print'],
    [13, '13. Row-Wise Demand Sheet', 'Build_Row_Wise_Demand_Sheet', 'Builds colour-coded Demand_Row_Wise sheet with live =SUM()'],
    [14, '14. Add Party to Active Truck', 'Add_Party_To_Current_Demand', 'Appends unplanned party/agency directly into active Demand_View'],
    [15, '15. Change Gaadi No & Sync', 'Change_Vehicle_No_Current_Demand', 'Renames Vehicle No across Demand_View, Archive & all sheets'],
    [16, '16. Delete Selected Row / Col', 'Delete_Selected_Row_Or_Column_And_Sync', 'Deletes selected party row or material column in Demand_View & syncs'],
    [17, '17. Split Selected Rows to Truck', 'Split_Selected_Rows_To_New_Truck', 'Moves selected rows onto a brand-new Gaadi with a unique CLR-xxx colour'],
    [18, '18. Start New Day (Backup & Clear)', 'Start_New_Day_With_Auto_Backup', 'Auto-backs up today Archive first, then clears for next day dispatch'],
    [19, '19. Manual / POS / Open Market Add', 'Add_Manual_Demand_Line', 'Adds manual order (DR Code, AG, SO, Product Code auto-desc from Cleaned_Data, Qty, POS/Open Market) to active or new demand'],
    [20, '20. Route-Wise FG Plan & Sheets', 'Build_Route_Wise_FG_Plans', 'Builds Route_Summary & creates a dedicated Route_<Route> sheet per route based on FG_Stock_Master'],
    [21, '21. Pending Summary & Prod Plan', 'Build_Pending_Summary_And_Prod_Plan', 'Rebuilds Pending_Plant_Summary, Pending_Route_Summary & Order_Production_Plan with live =SUMIF() formulas'],
    [22, '22. Freight Ledger & MIS Report', 'Build_Freight_And_MIS_Report', 'Rebuilds Freight_Settlement_Ledger + MIS_Executive_Summary offline using Vehicle_Master rates & Archive'],
    [23, '23. SAP VL06O 0-Error Reco', 'Run_SAP_VL06O_Reconciliation', 'Imports SAP VL06O/Billing report, flags Plant/Vehicle/Qty gaps, and builds 360_Full_Reconciliation'],
    [24, '24. Grid Auto-Fit & Row Flex', 'Quick_Grid_AutoFit_And_Flex', 'Adjusts Row Height & Auto-Fits all columns with breathing room on the active sheet'],
    [25, '25. Sync Master Lookup -> Pending', 'Sync_Master_Lookup_To_Cleaned', 'Enriches Cleaned_Data Route, Salesman, Sales Manager & Credit Alert from DR_Agency_Route_Master'],
  ];

  macroIndex.forEach(([num, label, macro, desc], idx) => {
    const r = 10 + idx;
    const row = ws.getRow(r);
    row.getCell(1).value = num;
    row.getCell(2).value = label;
    row.getCell(3).value = macro;
    row.getCell(4).value = desc;

    const bg = num >= 21 ? 'FFECFDF5' : num >= 13 ? 'FFF0FDFA' : idx % 2 === 0 ? 'FFFFFFFF' : 'FFF8FAFC';
    for (let c = 1; c <= 4; c++) {
      const cell = row.getCell(c);
      cell.fill = solidFill(bg);
      cell.font = {
        name: c === 3 ? 'Consolas' : 'Calibri',
        size: c === 3 ? 9.5 : 10,
        bold: c <= 2,
        color: { argb: c === 3 ? 'FF1D4ED8' : 'FF0F172A' },
      };
      cell.alignment = { horizontal: c === 1 ? 'center' : 'left', vertical: 'middle', wrapText: c === 4 };
      cell.border = THIN_BORDER;
    }
    row.height = 24;
  });

  ws.getColumn(1).width = 10;
  ws.getColumn(2).width = 36;
  ws.getColumn(3).width = 40;
  ws.getColumn(4).width = 76;

  ws.pageSetup = {
    orientation: 'landscape',
    blackAndWhite: true,
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    paperSize: 9,
  };
}

/* =========================================================
   PUBLIC IMPORT FUNCTIONS (SheetJS for .xlsx/.xls/.xlsm/.csv)
   ========================================================= */
function normalizeExcelHeaderText(h: string): string {
  return String(h || '')
    .replace(/[\uFEFF\u200B-\u200D]/g, '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .replace(/[.:#]+$/g, '')
    .trim()
    .toLowerCase();
}

function normalizeCompactHeaderText(h: string): string {
  return normalizeExcelHeaderText(h).replace(/[^a-z0-9]+/g, '');
}

function isNonQtyMetricHeader(normalizedHeader: string): boolean {
  return (
    normalizedHeader.includes('amount') ||
    /\bamt\b/.test(normalizedHeader) ||
    normalizedHeader.includes('value') ||
    normalizedHeader.includes('net val') ||
    normalizedHeader.includes('gross val') ||
    normalizedHeader.includes('total val') ||
    normalizedHeader.includes('stock val') ||
    normalizedHeader.includes('price') ||
    normalizedHeader.includes('rate') ||
    normalizedHeader.includes('tax') ||
    normalizedHeader.includes('gst') ||
    normalizedHeader.includes('weight') ||
    normalizedHeader.includes('gross wt') ||
    normalizedHeader.includes('net wt')
  );
}

function findHeaderIndex(
  headers: string[],
  candidates: string[],
  fallback: number,
  overrideHeader?: string
): number {
  const normalizedHeaders = headers.map((h) => normalizeExcelHeaderText(h));
  const compactHeaders = headers.map((h) => normalizeCompactHeaderText(h));

  if (overrideHeader && overrideHeader.trim()) {
    const oNorm = normalizeExcelHeaderText(overrideHeader);
    const oCompact = normalizeCompactHeaderText(overrideHeader);
    const exactOv = normalizedHeaders.indexOf(oNorm);
    if (exactOv !== -1) return exactOv;
    if (oCompact) {
      const compactOv = compactHeaders.indexOf(oCompact);
      if (compactOv !== -1) return compactOv;
    }
  }

  for (const cand of candidates) {
    const cNorm = normalizeExcelHeaderText(cand);
    const idx = normalizedHeaders.indexOf(cNorm);
    if (idx !== -1) return idx;
  }
  for (const cand of candidates) {
    const cCompact = normalizeCompactHeaderText(cand);
    if (!cCompact) continue;
    const idx = compactHeaders.indexOf(cCompact);
    if (idx !== -1) return idx;
  }
  for (const cand of candidates) {
    const cNorm = normalizeExcelHeaderText(cand);
    if (cNorm.length < 3) continue;
    const idx = normalizedHeaders.findIndex((h) => h.includes(cNorm));
    if (idx !== -1) return idx;
  }
  return fallback < headers.length ? fallback : -1;
}

function findQuantityHeaderIndex(
  headers: string[],
  candidates: string[],
  fallback: number,
  overrideHeader?: string
): number {
  const normalizedHeaders = headers.map((h) => normalizeExcelHeaderText(h));
  const compactHeaders = headers.map((h) => normalizeCompactHeaderText(h));

  if (overrideHeader && overrideHeader.trim()) {
    const oNorm = normalizeExcelHeaderText(overrideHeader);
    const oCompact = normalizeCompactHeaderText(overrideHeader);
    const exactOv = normalizedHeaders.indexOf(oNorm);
    if (exactOv !== -1) return exactOv;
    if (oCompact) {
      const compactOv = compactHeaders.indexOf(oCompact);
      if (compactOv !== -1) return compactOv;
    }
  }

  for (const cand of candidates) {
    const cNorm = normalizeExcelHeaderText(cand);
    const idx = normalizedHeaders.findIndex((h) => h === cNorm && !isNonQtyMetricHeader(h));
    if (idx !== -1) return idx;
  }
  for (const cand of candidates) {
    const cCompact = normalizeCompactHeaderText(cand);
    if (!cCompact) continue;
    const idx = compactHeaders.findIndex(
      (h, i) => h === cCompact && !isNonQtyMetricHeader(normalizedHeaders[i] || '')
    );
    if (idx !== -1) return idx;
  }
  for (const cand of candidates) {
    const cNorm = normalizeExcelHeaderText(cand);
    if (cNorm.length < 3) continue;
    const idx = normalizedHeaders.findIndex(
      (h) =>
        h.includes(cNorm) &&
        !isNonQtyMetricHeader(h) &&
        !h.includes('billed') &&
        !h.includes('invoiced') &&
        !h.includes('delivered qty') &&
        !h.includes('delivered quantity')
    );
    if (idx !== -1) return idx;
  }
  return fallback < headers.length ? fallback : -1;
}

function isDisallowedRateHeader(normalizedHeader: string): boolean {
  return (
    normalizedHeader.includes('tax') ||
    normalizedHeader.includes('gst') ||
    normalizedHeader.includes('cgst') ||
    normalizedHeader.includes('sgst') ||
    normalizedHeader.includes('igst') ||
    normalizedHeader.includes('cess') ||
    /\btds\b|\btcs\b/.test(normalizedHeader) ||
    normalizedHeader.includes('freight') ||
    normalizedHeader.includes('transport') ||
    normalizedHeader.includes('exchange') ||
    normalizedHeader.includes('exch') ||
    normalizedHeader.includes('discount') ||
    normalizedHeader.includes('disc') ||
    normalizedHeader.includes('commission') ||
    normalizedHeader.includes('rebate') ||
    normalizedHeader.includes('brokerage') ||
    normalizedHeader.includes('interest') ||
    normalizedHeader.includes('qty') ||
    normalizedHeader.includes('quantity') ||
    normalizedHeader.includes('weight') ||
    normalizedHeader.includes('overdue') ||
    normalizedHeader.includes('ageing') ||
    normalizedHeader.includes('%') ||
    normalizedHeader.includes('pct')
  );
}

function findRateHeaderIndex(headers: string[], overrideHeader?: string): number {
  const normalizedHeaders = headers.map((h) => normalizeExcelHeaderText(h));
  const compactHeaders = headers.map((h) => normalizeCompactHeaderText(h));

  if (overrideHeader && overrideHeader.trim()) {
    const oNorm = normalizeExcelHeaderText(overrideHeader);
    const oCompact = normalizeCompactHeaderText(overrideHeader);
    const exactOv = normalizedHeaders.indexOf(oNorm);
    if (exactOv !== -1) return exactOv;
    if (oCompact) {
      const compactOv = compactHeaders.indexOf(oCompact);
      if (compactOv !== -1) return compactOv;
    }
  }

  const rateCandidates = [
    'rate',
    'net rate',
    'unit rate',
    'basic rate',
    'bag rate',
    'rate per bag',
    'rate/bag',
    'billing rate',
    'sale rate',
    'sales rate',
    'so rate',
    'order rate',
    'rate per mt',
    'rate/mt',
    'mt rate',
    'price',
    'net price',
    'unit price',
    'basic price',
    'kbetr',
    'netpr',
    'mrp',
  ];

  for (const cand of rateCandidates) {
    const cNorm = normalizeExcelHeaderText(cand);
    const idx = normalizedHeaders.findIndex((h) => h === cNorm && !isDisallowedRateHeader(h));
    if (idx !== -1) return idx;
  }
  for (const cand of rateCandidates) {
    const cCompact = normalizeCompactHeaderText(cand);
    if (!cCompact) continue;
    const idx = compactHeaders.findIndex(
      (h, i) => h === cCompact && !isDisallowedRateHeader(normalizedHeaders[i] || '')
    );
    if (idx !== -1) return idx;
  }
  const partialIdx = normalizedHeaders.findIndex(
    (h) => (h.includes('rate') || h.includes('price')) && !isDisallowedRateHeader(h)
  );
  return partialIdx;
}

function parseRateCellValue(rawVal: unknown): number {
  if (typeof rawVal === 'number') {
    return Number.isFinite(rawVal) && rawVal > 0 ? Number(rawVal.toFixed(2)) : 0;
  }
  const cleaned = String(rawVal ?? '')
    .replace(/[₹$,]/g, '')
    .replace(/\b(?:rs\.?|inr)\b/gi, '')
    .replace(/\/\s*(?:bag|bags|mt|to|qtl|pc|pcs)\b/gi, '')
    .trim();
  if (!cleaned) return 0;
  const n = Number(cleaned);
  return Number.isFinite(n) && n > 0 ? Number(n.toFixed(2)) : 0;
}

export type SapColumnMapField =
  | 'salesOrder'
  | 'drCode'
  | 'partyName'
  | 'shipToCode'
  | 'shipToName'
  | 'route'
  | 'zoneCode'
  | 'city'
  | 'agency'
  | 'productCode'
  | 'productDescription'
  | 'uom'
  | 'unitRate'
  | 'openQuantity'
  | 'distributionChannel'
  | 'distChanDesc'
  | 'orderDate'
  | 'plant'
  | 'lineItemNo'
  | 'billingObd'
  | 'billingSo'
  | 'billingDr'
  | 'billingParty'
  | 'billingMat'
  | 'billingQty'
  | 'billingVeh'
  | 'billingDate'
  | 'billingRoute'
  | 'billingAg'
  | 'billingPos'
  | 'billingPlant'
  | 'salesman'
  | 'salesManager';

export type SapColumnMappingProfile = Partial<Record<SapColumnMapField, string>>;

export const SAP_COLUMN_MAP_STORAGE_KEY = 'gaadidispatch_sap_col_map_v1';
export const SAP_DEDUPE_PARTIAL_STORAGE_KEY = 'gaadidispatch_dedupe_partial_so_v1';

export function loadSapColumnMapping(): SapColumnMappingProfile {
  try {
    if (typeof localStorage === 'undefined') return {};
    const raw = localStorage.getItem(SAP_COLUMN_MAP_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as SapColumnMappingProfile;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

export function saveSapColumnMapping(profile: SapColumnMappingProfile): void {
  try {
    if (typeof localStorage === 'undefined') return;
    const cleaned: SapColumnMappingProfile = {};
    (Object.keys(profile) as SapColumnMapField[]).forEach((k) => {
      const val = (profile[k] || '').trim();
      if (val) cleaned[k] = val;
    });
    localStorage.setItem(SAP_COLUMN_MAP_STORAGE_KEY, JSON.stringify(cleaned));
  } catch {
    // ignore storage quota errors
  }
}

export function loadDedupePartialSoEnabled(): boolean {
  try {
    if (typeof localStorage === 'undefined') return true;
    const raw = localStorage.getItem(SAP_DEDUPE_PARTIAL_STORAGE_KEY);
    if (raw === null) return true;
    return raw !== '0' && raw !== 'false';
  } catch {
    return true;
  }
}

export function saveDedupePartialSoEnabled(enabled: boolean): void {
  try {
    if (typeof localStorage === 'undefined') return;
    localStorage.setItem(SAP_DEDUPE_PARTIAL_STORAGE_KEY, enabled ? '1' : '0');
  } catch {
    // ignore
  }
}

export type SapExportPresetId = 'standard_fiori' | 'va05' | 'vl10a' | 'depot_sto';

export interface SapFormatPresetDefinition {
  id: SapExportPresetId;
  label: string;
  description: string;
  dedupePartialSo: boolean;
  mapping: SapColumnMappingProfile;
}

export const SAP_FORMAT_PRESETS: SapFormatPresetDefinition[] = [
  {
    id: 'standard_fiori',
    label: 'Standard Fiori (Auto)',
    description: 'Default Nestle/SAP Fiori Open Sales Order export auto-detection',
    dedupePartialSo: true,
    mapping: {},
  },
  {
    id: 'va05',
    label: 'SAP VA05 (List of Sales Orders)',
    description: 'Sales Document, Sold-To Party, Material, Order Quantity & Delivery Date layout',
    dedupePartialSo: true,
    mapping: {
      salesOrder: 'Sales Document',
      drCode: 'Sold-To Party',
      partyName: 'Name 1',
      shipToCode: 'Ship-To Party',
      shipToName: 'Name of Ship-To Party',
      route: 'Route',
      productCode: 'Material',
      productDescription: 'Material Description',
      uom: 'Sales Unit',
      openQuantity: 'Open Quantity',
      orderDate: 'Document Date',
      distributionChannel: 'Distribution Channel',
      plant: 'Plant',
      lineItemNo: 'Item',
    },
  },
  {
    id: 'vl10a',
    label: 'SAP VL10A (Sales Orders Due for Delivery)',
    description: 'Delivery due-list export with Document, Receiving Point, Open Qty & Shipping Point',
    dedupePartialSo: true,
    mapping: {
      salesOrder: 'Sales Document',
      drCode: 'Sold-To Party',
      partyName: 'Name of Sold-to Party',
      route: 'Route',
      productCode: 'Material',
      productDescription: 'Description',
      uom: 'Base Unit of Measure',
      openQuantity: 'Open Qty',
      orderDate: 'Delivery Creation Date',
      plant: 'Shipping Point/Receiving Pt',
      lineItemNo: 'Item',
    },
  },
  {
    id: 'depot_sto',
    label: 'Depot / Stock Transfer (ME2N / STO)',
    description: 'Purchasing/STO document, Receiving Plant, Supplying Plant & Open Transfer Qty',
    dedupePartialSo: false,
    mapping: {
      salesOrder: 'Purchasing Document',
      drCode: 'Receiving Plant',
      partyName: 'Receiving Plant Name',
      route: 'Route',
      productCode: 'Material',
      productDescription: 'Short Text',
      uom: 'Order Unit',
      openQuantity: 'Still to be delivered (qty)',
      orderDate: 'Document Date',
      plant: 'Supplying Plant',
      lineItemNo: 'Item',
    },
  },
];

export interface SapCustomMappingPreset {
  id: string;
  name: string;
  dedupePartialSo: boolean;
  mapping: SapColumnMappingProfile;
  createdAt: string;
}

export const SAP_CUSTOM_PRESETS_STORAGE_KEY = 'gaadidispatch_sap_custom_presets_v1';

export function loadCustomSapPresets(): SapCustomMappingPreset[] {
  try {
    if (typeof localStorage === 'undefined') return [];
    const raw = localStorage.getItem(SAP_CUSTOM_PRESETS_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export function saveCustomSapPresets(presets: SapCustomMappingPreset[]): void {
  try {
    if (typeof localStorage === 'undefined') return;
    localStorage.setItem(SAP_CUSTOM_PRESETS_STORAGE_KEY, JSON.stringify(presets.slice(0, 12)));
  } catch {
    // ignore storage errors
  }
}

export class SapHeaderMappingError extends Error {
  headers: string[];
  sampleRow: string[];
  constructor(message: string, headers: string[], sampleRow: string[]) {
    super(message);
    this.name = 'SapHeaderMappingError';
    this.headers = headers;
    this.sampleRow = sampleRow;
  }
}

function parseDispatchChannelText(raw: string): DispatchChannel | undefined {
  const txt = (raw || '').trim().toUpperCase();
  if (!txt) return undefined;
  if (txt.includes('OPEN') || txt.includes('MARKET')) return 'OPEN_MARKET';
  if (txt.includes('POS')) return 'POS';
  if (txt.includes('STANDARD') || txt.includes('STD')) return 'STANDARD';
  return undefined;
}

function cleanImportTokenCell(val: unknown): string {
  const s = String(val ?? '').trim();
  if (!s) return '';
  const up = s.toUpperCase();
  if (
    up === '#' ||
    up === '-' ||
    up === '--' ||
    up === 'NA' ||
    up === 'N/A' ||
    up === 'NONE' ||
    up === 'NULL' ||
    up === 'NOT ASSIGNED'
  ) {
    return '';
  }
  return s;
}

function parseImportedDateCell(val: unknown): string {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return localDateIso(val);
  }
  if (typeof val === 'number' && val > 25000 && val < 90000) {
    // Excel serial date number (1900 epoch)
    const utcMs = Math.round((val - 25569) * 86400 * 1000);
    const d = new Date(utcMs);
    if (!Number.isNaN(d.getTime())) return d.toISOString().slice(0, 10);
  }
  return normalizeDateIso(String(val));
}

export interface UnresolvedNestleRouteItem {
  rowId: string;
  salesOrder: string;
  drCode: string;
  partyName: string;
  channelDesc: string;
  zoneCode: string;
  city: string;
  openQuantity: number;
}

export interface PendingCleanStats {
  vbaCleaningApplied: boolean;
  sourceSheetName: string;
  rawRowCount: number;
  deletedRowCount: number;
  rejectedRowCount?: number;
  blockedExcludedCount?: number;
  creditBlockedAlertCount?: number;
  uomConvertedCount?: number;
  excludedPlantRowCount?: number;
  detectedPlants?: string[];
  partialDispatchDedupedCount: number;
  keptRowCount: number;
  autoExtractedRoutesCount: number;
  openMarketAssignedCount: number;
  unresolvedNestleRoutes: UnresolvedNestleRouteItem[];
  rawHeaders: string[];
  rawSampleRow: string[];
}

export interface SapCleanSummaryReport {
  nestleRoutes: Array<{ route: string; totalQty: number }>;
  nestleGrandTotal: number;
  openMarketPlants: string[];
  openMarketRows: Array<{
    orderDate: string;
    plantQty: Record<string, number>;
    rowTotal: number;
  }>;
  openMarketColTotals: Record<string, number>;
  openMarketGrandTotal: number;
  unresolvedCount: number;
}

function removeAllTextDigits(strVal: string): string {
  return String(strVal || '').replace(/\D+/g, '');
}

function extractRouteFromZone(zoneStr: string): string {
  const up = String(zoneStr || '').toUpperCase();
  const pos = up.indexOf('-R');
  if (pos === -1) return '';
  return removeAllTextDigits(zoneStr.slice(pos + 2));
}

function extractRouteFromParty(partyStr: string): string {
  const s = String(partyStr || '').trim().toUpperCase();
  let lastMatch = '';
  for (let i = 0; i < s.length; i += 1) {
    if (s[i] !== 'R') continue;
    const prevCh = i === 0 ? ' ' : s[i - 1];
    if (prevCh >= 'A' && prevCh <= 'Z') continue;
    let j = i + 1;
    while (j < s.length && (s[j] === ' ' || s[j] === '-')) {
      j += 1;
    }
    let digits = '';
    while (j < s.length && s[j] >= '0' && s[j] <= '9') {
      digits += s[j];
      j += 1;
    }
    if (digits !== '') {
      if (j >= s.length || !(s[j] >= 'A' && s[j] <= 'Z')) {
        lastMatch = digits;
      }
    }
  }
  return lastMatch;
}

function compareSummaryKey(a: string, b: string): number {
  const na = Number(a);
  const nb = Number(b);
  const aNum = a !== '' && !Number.isNaN(na);
  const bNum = b !== '' && !Number.isNaN(nb);
  if (aNum && bNum) return na - nb;
  if (aNum && !bNum) return -1;
  if (!aNum && bNum) return 1;
  return a.localeCompare(b);
}

export function buildSapCleanSummaryReport(rows: CleanedOrderRow[]): SapCleanSummaryReport {
  const nestleMap = new Map<string, number>();
  const dateSet = new Set<string>();
  const plantSet = new Set<string>();
  const omGrid = new Map<string, number>();
  let unresolvedCount = 0;

  for (const row of rows) {
    const qty = Number(row.openQuantity) || 0;
    if (qty <= 0) continue;
    const routeTrim = (row.route || '').trim();
    const routeUp = routeTrim.toUpperCase();
    const distTrim = (row.distributionChannel || '').trim();
    const distNorm = distTrim.replace(/^0+/, '') || distTrim;
    const isOpenMarketRoute = routeUp === 'OPENMARKET' || routeUp === 'OPEN MARKET';
    const isNestleRow =
      !isOpenMarketRoute &&
      (distNorm === '10' ||
        distNorm === '16' ||
        (distNorm !== '3' && row.channel !== 'OPEN_MARKET'));

    if (isNestleRow) {
      const rKey = routeTrim || '#';
      if (rKey === '#') unresolvedCount += 1;
      nestleMap.set(rKey, (nestleMap.get(rKey) || 0) + qty);
    } else if (distNorm === '3' || isOpenMarketRoute || row.channel === 'OPEN_MARKET') {
      const dateKey = (row.orderDate || '').trim() || 'No Date';
      const plantKey = (row.plantCode || '').trim() || 'Unknown';
      dateSet.add(dateKey);
      plantSet.add(plantKey);
      const gk = `${dateKey}|${plantKey}`;
      omGrid.set(gk, (omGrid.get(gk) || 0) + qty);
    }
  }

  const nestleRoutes = Array.from(nestleMap.entries())
    .sort((a, b) => compareSummaryKey(a[0], b[0]))
    .map(([route, totalQty]) => ({ route, totalQty }));
  const nestleGrandTotal = nestleRoutes.reduce((s, x) => s + x.totalQty, 0);

  const openMarketPlants = Array.from(plantSet).sort(compareSummaryKey);
  const sortedDates = Array.from(dateSet).sort((a, b) => a.localeCompare(b));
  const openMarketColTotals: Record<string, number> = {};
  openMarketPlants.forEach((p) => {
    openMarketColTotals[p] = 0;
  });

  const openMarketRows = sortedDates.map((orderDate) => {
    const plantQty: Record<string, number> = {};
    let rowTotal = 0;
    for (const p of openMarketPlants) {
      const val = omGrid.get(`${orderDate}|${p}`) || 0;
      plantQty[p] = val;
      rowTotal += val;
      openMarketColTotals[p] = (openMarketColTotals[p] || 0) + val;
    }
    return { orderDate, plantQty, rowTotal };
  });

  const openMarketGrandTotal = openMarketRows.reduce((s, r) => s + r.rowTotal, 0);

  return {
    nestleRoutes,
    nestleGrandTotal,
    openMarketPlants,
    openMarketRows,
    openMarketColTotals,
    openMarketGrandTotal,
    unresolvedCount,
  };
}

export interface PendingImportAccuracyOptions {
  allowedPlants?: string[];
  excludeBlockedOrders?: boolean;
  autoConvertMtToBags?: boolean;
}

export const LAST_VA05_HEADERS_STORAGE_KEY = 'gaadidispatch_last_va05_headers_v1';

export interface SavedSapHeadersSnapshot {
  headers: string[];
  fileName: string;
  updatedAt: string;
}

export function loadLastImportedSapHeaders(): SavedSapHeadersSnapshot | null {
  try {
    if (typeof localStorage === 'undefined') return null;
    const raw = localStorage.getItem(LAST_VA05_HEADERS_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as SavedSapHeadersSnapshot;
    if (!parsed || !Array.isArray(parsed.headers) || parsed.headers.length < 3) return null;
    return parsed;
  } catch {
    return null;
  }
}

export function saveLastImportedSapHeaders(headers: string[], fileName: string): void {
  try {
    if (typeof localStorage === 'undefined') return;
    const clean = headers.map((h) => String(h ?? '').trim());
    if (clean.filter(Boolean).length < 3) return;
    const payload: SavedSapHeadersSnapshot = {
      headers: clean,
      fileName,
      updatedAt: new Date().toISOString(),
    };
    localStorage.setItem(LAST_VA05_HEADERS_STORAGE_KEY, JSON.stringify(payload));
  } catch {
    // ignore storage errors
  }
}

export async function parsePendingOrderFile(
  file: File,
  options?: PendingImportAccuracyOptions
): Promise<{
  rows: CleanedOrderRow[];
  fileName: string;
  detectedColumns: string[];
  posRowCount: number;
  cleanStats: PendingCleanStats;
}> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
  const cleanedSheetName = workbook.SheetNames.find(
    (n) => normalizeExcelHeaderText(n) === 'cleaned_data' || normalizeExcelHeaderText(n) === 'cleaned data'
  );
  const firstSheetName = cleanedSheetName || workbook.SheetNames[0];
  if (!firstSheetName) {
    throw new Error('Selected file has no worksheets.');
  }

  const sheet = workbook.Sheets[firstSheetName];
  const rawGrid = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
  if (rawGrid.length < 2) {
    throw new Error('No pending order rows found in the selected file.');
  }

  const colMap = loadSapColumnMapping();
  const dedupePartialEnabled = loadDedupePartialSoEnabled();

  const drCandidates = [
    ...(colMap.drCode ? [colMap.drCode] : []),
    'Sold-to Party',
    'Sold to Party',
    'Sold-to Pt',
    'Sold to Pt',
    'Sold-To',
    'DR Code',
    'Sold-to',
    'Sold to',
    'Party Code',
    'Party ID',
    'Customer Code',
    'Customer ID',
    'Customer No',
    'Customer Number',
    'Customer',
    'Dealer Code',
    'Dealer',
    'Distributor Code',
    'Distributor',
    'Receiving Plant',
    'Ship-to Party',
    'Ship to Party',
    'POS Code',
    'DR No',
    'DR',
    'KUNAG',
    'KUNNR',
  ];
  const qtyCandidates = [
    ...(colMap.openQuantity ? [colMap.openQuantity] : []),
    'Open Quantity',
    'Open Qty',
    'Open Delivery Qty',
    'Open Deliv. Qty',
    'Pending Qty',
    'Pending Quantity',
    'Pending Order Qty',
    'Pending Order Quantity',
    'Still to be delivered (qty)',
    'Still to be delivered qty',
    'Balance Qty',
    'Balance Quantity',
    'Bal Qty',
    'Bal. Qty',
    'Order Quantity',
    'Order Qty',
    'Open Order Qty',
    'Confirmed Qty',
    'Confirmed Quantity',
    'Remaining Qty',
    'Remaining Quantity',
    'Open Bags',
    'Pending Bags',
    'Total Bags',
    'Bags',
    'OMENG',
    'KWMENG',
    'Quantity',
    'Qty',
  ];

  const prioritizedPendingSheets = [
    ...(cleanedSheetName ? [cleanedSheetName] : []),
    ...workbook.SheetNames.filter((n) => n !== cleanedSheetName),
  ];

  // Scan top 40 rows (and fallback across other tabs if Sheet 0 is a cover/summary tab)
  let headerRowIdx = 0;
  let matchedSheetName = firstSheetName;
  let foundPendingHeader = false;
  for (const sName of prioritizedPendingSheets) {
    const candidateSheet = workbook.Sheets[sName];
    if (!candidateSheet) continue;
    const candidateGrid = XLSX.utils.sheet_to_json<unknown[]>(candidateSheet, {
      header: 1,
      defval: '',
    });
    if (candidateGrid.length < 2) continue;
    for (let r = 0; r < Math.min(40, candidateGrid.length); r++) {
      const rowHdrs = (candidateGrid[r] as unknown[]).map((h) => String(h || '').trim());
      const nonEmptyCount = rowHdrs.filter(Boolean).length;
      if (nonEmptyCount < 2) continue;
      const hasDr = findHeaderIndex(rowHdrs, drCandidates, 9999, colMap.drCode) !== -1;
      const hasQty = findQuantityHeaderIndex(rowHdrs, qtyCandidates, 9999, colMap.openQuantity) !== -1;
      if (hasDr && hasQty) {
        matchedSheetName = sName;
        rawGrid.splice(0, rawGrid.length, ...candidateGrid);
        headerRowIdx = r;
        foundPendingHeader = true;
        break;
      }
    }
    if (foundPendingHeader) break;
  }

  const parsed = parsePendingGridToRows(rawGrid, file.name, headerRowIdx, matchedSheetName, options);
  const rawHeaderRow = (rawGrid[headerRowIdx] as unknown[] | undefined) || [];
  saveLastImportedSapHeaders(
    rawHeaderRow.map((h) => String(h ?? '').trim()),
    file.name
  );
  return parsed;
}

export function parsePendingGridToRows(
  rawGrid: unknown[][],
  fileName: string,
  headerRowIdx: number,
  sourceSheetName: string,
  options?: PendingImportAccuracyOptions
): {
  rows: CleanedOrderRow[];
  fileName: string;
  detectedColumns: string[];
  posRowCount: number;
  cleanStats: PendingCleanStats;
} {
  const colMap = loadSapColumnMapping();
  const dedupePartialEnabled = loadDedupePartialSoEnabled();

  const drCandidates = [
    ...(colMap.drCode ? [colMap.drCode] : []),
    'Sold-to Party',
    'Sold to Party',
    'Sold-to Pt',
    'Sold to Pt',
    'Sold-To',
    'DR Code',
    'Sold-to',
    'Sold to',
    'Party Code',
    'Party ID',
    'Customer Code',
    'Customer ID',
    'Customer No',
    'Customer Number',
    'Customer',
    'Dealer Code',
    'Dealer',
    'Distributor Code',
    'Distributor',
    'Receiving Plant',
    'Ship-to Party',
    'Ship to Party',
    'POS Code',
    'DR No',
    'DR',
    'KUNAG',
    'KUNNR',
  ];
  const qtyCandidates = [
    ...(colMap.openQuantity ? [colMap.openQuantity] : []),
    'Open Quantity',
    'Open Qty',
    'Open Delivery Qty',
    'Open Deliv. Qty',
    'Pending Qty',
    'Pending Quantity',
    'Pending Order Qty',
    'Pending Order Quantity',
    'Still to be delivered (qty)',
    'Still to be delivered qty',
    'Balance Qty',
    'Balance Quantity',
    'Bal Qty',
    'Bal. Qty',
    'Order Quantity',
    'Order Qty',
    'Open Order Qty',
    'Confirmed Qty',
    'Confirmed Quantity',
    'Remaining Qty',
    'Remaining Quantity',
    'Open Bags',
    'Pending Bags',
    'Total Bags',
    'Bags',
    'OMENG',
    'KWMENG',
    'Quantity',
    'Qty',
  ];

  const headers = (rawGrid[headerRowIdx] as unknown[]).map((h) => String(h || '').trim());
  const sampleRowArr = (rawGrid[headerRowIdx + 1] as unknown[] | undefined) || [];
  const sampleRowStrings = headers.map((_, idx) => String(sampleRowArr[idx] ?? '').trim());
  const isClassicSapPositionalLayout = headers.length >= 52;

  const colSO = findHeaderIndex(
    headers,
    [
      'Sales Order',
      'Sales Document',
      'Purchasing Document',
      'SO',
      'SO No',
      'SO Number',
      'Order No',
      'Order Number',
      'Document No',
      'VBELN',
    ],
    isClassicSapPositionalLayout ? 3 : 9999,
    colMap.salesOrder
  );
  const colDR = findHeaderIndex(
    headers,
    drCandidates,
    isClassicSapPositionalLayout ? 17 : 9999,
    colMap.drCode
  );
  const colParty = findHeaderIndex(
    headers,
    [
      'Sold to Party Name',
      'Sold-to Party Name',
      'Name of Sold-to Party',
      'Party Name',
      'Farmer / Party Name',
      'Customer Name',
      'Dealer Name',
      'Receiving Plant Name',
      'Name 1',
    ],
    isClassicSapPositionalLayout ? 18 : 9999,
    colMap.partyName
  );
  const colRoute = findHeaderIndex(
    headers,
    ['Route', 'Route Code', 'Route No', 'ROUTE'],
    isClassicSapPositionalLayout ? 19 : 9999,
    colMap.route
  );
  const colAgency = findHeaderIndex(
    headers,
    ['Agency', 'AG No', 'Agency No', 'Agency Code', 'Sales Agent', 'Broker'],
    isClassicSapPositionalLayout ? 20 : 9999,
    colMap.agency
  );
  const colZoneCode = findHeaderIndex(
    headers,
    ['Zone / Route Code', 'Zone/Route Code', 'Zone Code', 'Transportation Zone', 'Transp. Zone', 'LZONE', 'Zone'],
    isClassicSapPositionalLayout ? 21 : 9999,
    colMap.zoneCode
  );
  const colCity = findHeaderIndex(
    headers,
    ['City', 'Location', 'Town', 'Destination', 'ORT01'],
    isClassicSapPositionalLayout ? 23 : 9999,
    colMap.city
  );
  const colProdCode = findHeaderIndex(
    headers,
    ['Product', 'Material Code', 'Material', 'Material Number', 'Material No', 'SKU Code', 'SKU', 'Item Code', 'MATNR'],
    isClassicSapPositionalLayout ? 31 : 9999,
    colMap.productCode
  );
  const colProdDesc = findHeaderIndex(
    headers,
    ['Product Description', 'Material Description', 'SKU Description', 'Description', 'Short Text', 'MAKTX'],
    isClassicSapPositionalLayout ? 32 : 9999,
    colMap.productDescription
  );
  const colUOM = findHeaderIndex(
    headers,
    ['Base Unit of Measure', 'Base Unit', 'Sales Unit', 'Order Unit', 'UoM', 'UOM', 'Unit of Measure', 'MEINS', 'VRKME'],
    isClassicSapPositionalLayout ? 33 : 9999,
    colMap.uom
  );
  const colOpenQty = findQuantityHeaderIndex(
    headers,
    qtyCandidates,
    isClassicSapPositionalLayout ? 61 : 9999,
    colMap.openQuantity
  );
  const colRate = findRateHeaderIndex(headers, colMap.unitRate);
  const colRateUnit = findHeaderIndex(headers, ['Rate Unit', 'Price Unit'], 9999);
  const rateColHeaderText = colRate >= 0 ? normalizeExcelHeaderText(headers[colRate] || '') : '';
  const colChannel = findHeaderIndex(
    headers,
    ['Channel', 'Channel / Market', 'Market Type', 'Order Type', 'Plan Mode'],
    9999
  );
  const colOrderDate = findHeaderIndex(
    headers,
    [
      'Sales Order Date',
      'Order Date',
      'Document Date',
      'Doc. Date',
      'Doc Date',
      'Created On',
      'Creation Date',
      'PO Date',
      'Req. Delivery Date',
      'Booking Date',
      'ERDAT',
      'AUDAT',
    ],
    isClassicSapPositionalLayout ? 4 : 9999,
    colMap.orderDate
  );
  const findLineItemHeaderIndex = (hdrs: string[]): number => {
    const norm = hdrs.map((h) => normalizeExcelHeaderText(h));
    if (colMap.lineItemNo && colMap.lineItemNo.trim()) {
      const ovIdx = norm.indexOf(normalizeExcelHeaderText(colMap.lineItemNo));
      if (ovIdx !== -1) return ovIdx;
    }
    const exactCandidates = [
      'line item no',
      'line item',
      'line no',
      'line',
      'sales document item',
      'sales doc item',
      'sales order item',
      'order item no',
      'order item',
      'doc item',
      'document item',
      'sd document item',
      'sd item',
      'so item no',
      'so item',
      'so line no',
      'so line',
      'item no',
      'itm no',
      'item number',
      'item',
      'itm',
      'posnr',
      'pos',
      'position',
    ];
    for (const cand of exactCandidates) {
      const idx = norm.indexOf(cand);
      if (idx !== -1) return idx;
    }
    const partialCandidates = [
      'line item',
      'sales document item',
      'sales doc item',
      'sales order item',
      'order item',
      'document item',
      'item no',
      'so item',
      'posnr',
    ];
    for (const cand of partialCandidates) {
      const idx = norm.findIndex(
        (h) =>
          h.includes(cand) &&
          !h.includes('desc') &&
          !h.includes('qty') &&
          !h.includes('quantity') &&
          !h.includes('name') &&
          !h.includes('amount') &&
          !h.includes('price')
      );
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const colLineItem = findLineItemHeaderIndex(headers);
  const colDistChannel = findHeaderIndex(
    headers,
    [
      'Distribution Channel',
      'Dist. Channel',
      'Dist Channel',
      'Dist. Chl',
      'Dist Chl',
      'Distr. Chan',
      'Distr.Channel',
      'DChl',
      'VTWEG',
      'Sales Channel',
      'Division',
    ],
    isClassicSapPositionalLayout ? 12 : 9999,
    colMap.distributionChannel
  );
  const colDistChanDesc = findHeaderIndex(
    headers,
    [
      'Distribution Channel Description',
      'Dist. Channel Description',
      'Dist Channel Description',
      'Distribution Channel Desc',
      'Channel Description',
      'VTEXT',
    ],
    isClassicSapPositionalLayout ? 13 : 9999,
    colMap.distChanDesc
  );
  const colPlant = findHeaderIndex(
    headers,
    [
      'Plant',
      'Plant Code',
      'Delivering Plant',
      'Supply Plant',
      'Dispatch Plant',
      'Plnt',
      'WERKS',
      'Site',
      'Unit',
    ],
    isClassicSapPositionalLayout ? 1 : 9999,
    colMap.plant
  );

  // Guard hardcoded AA/AB fallback so shifted SAP layouts NEVER misread an unrelated column
  const looksLikeUnrelatedHeader = (hdr: string): boolean => {
    const h = normalizeExcelHeaderText(hdr);
    if (!h) return false;
    return [
      'date',
      'qty',
      'quantity',
      'uom',
      'unit',
      'weight',
      'plant',
      'route',
      'zone',
      'city',
      'dist',
      'channel',
      'material',
      'product',
      'sales order',
      'credit',
      'amount',
      'price',
    ].some((tok) => h.includes(tok));
  };

  const shipToFallback =
    isClassicSapPositionalLayout &&
    headers.length > 26 &&
    !looksLikeUnrelatedHeader(headers[26])
      ? 26
      : 9999;

  // Support explicit Ship-to / POS headers first, falling back safely to Column AA / AB
  const colPosCode = findHeaderIndex(
    headers,
    [
      'Ship-to Party',
      'Ship to Party',
      'Ship-to',
      'POS Code',
      'POS ID',
      'POS No',
      'POS Number',
      'POS',
      'DR / POS',
      'DR/POS',
      'POS / DR',
      'P.O.S',
      'Point of Sale',
      'Retailer POS',
      'Sub Dealer Code',
    ],
    shipToFallback,
    colMap.shipToCode
  );
  const shipToNameFallback =
    colPosCode >= 0 &&
    colPosCode + 1 < headers.length &&
    !looksLikeUnrelatedHeader(headers[colPosCode + 1])
      ? colPosCode + 1
      : 9999;
  const colShipToName = findHeaderIndex(
    headers,
    [
      'Ship-to Party Name',
      'Ship to Party Name',
      'POS Party Name',
      'POS Name',
      'Retailer Name',
      'Sub Dealer Name',
    ],
    shipToNameFallback,
    colMap.shipToName
  );

  const colCreditBlock = findHeaderIndex(
    headers,
    [
      'Credit Block',
      'Credit Control',
      'Credit Status',
      'Billing Block',
      'CMGST',
      'FAKSK',
      'Credit Hold',
      'Hold Status',
      'Block Status',
      'Credit Limit',
    ],
    9999
  );
  const colOverdueDays = findHeaderIndex(
    headers,
    ['Overdue Days', 'Ageing Days', 'Due Days', 'Overdue Ageing'],
    9999
  );
  const colOverdueAmount = findHeaderIndex(
    headers,
    ['Overdue Amount', 'Overdue Amt', 'Overdue Value', 'Balance Overdue'],
    9999
  );
  const colDeliveryBlock = findHeaderIndex(
    headers,
    [
      'Delivery Block',
      'Deliv. Block',
      'Del. Block',
      'Shipping Block',
      'LIFSK',
      'Dlv. Block',
      'Delivery Blk',
    ],
    9999
  );
  const colRejectionReason = findHeaderIndex(
    headers,
    ['Reason for Rejection', 'Rejection Reason', 'Reason for Rej.', 'Rejection', 'Rej. Reason', 'ABGRU'],
    9999
  );
  const colSalesman = findHeaderIndex(
    headers,
    [
      'Salesman',
      'Salesman Name',
      'Sale Man',
      'Sales Man',
      'Sales Person',
      'Salesperson',
      'Sales Employee',
      'Sales Emp',
      'Sales Rep',
      'Sales Representative',
      'Sales Executive',
      'Territory Officer',
      'Field Officer',
      'SO Name',
      'TSE',
      'TSO',
      'ASM',
      'BEZEI',
      'VKBUR',
    ],
    9999,
    colMap.salesman
  );
  const colSalesManager = findHeaderIndex(
    headers,
    [
      'Sales Manager',
      'Sale Manager',
      'Sales Manager Name',
      'RSM',
      'ZSM',
      'Regional Manager',
      'Area Manager',
      'State Head',
      'Sales Head',
      'Reporting Manager',
      'Manager Name',
      'Manager',
    ],
    9999,
    colMap.salesManager
  );

  if (colDR === -1 || colOpenQty === -1) {
    throw new SapHeaderMappingError(
      'Required columns ("Sold-to Party / DR Code" or "Open Quantity") auto-detect nahi ho paye. Column Mapping me naya header name select karke Save & Re-Import karein.',
      headers.filter(Boolean),
      sampleRowStrings
    );
  }

  const normalizeCreditBlockValue = (rawVal: unknown): string => {
    const clean = cleanImportTokenCell(rawVal);
    if (!clean) return '';
    const up = clean.toUpperCase();
    if (
      up === 'A' ||
      up === 'OK' ||
      up === 'NO' ||
      up === '0' ||
      up === '00' ||
      up === '-' ||
      up === 'CLEAR' ||
      up === 'NORMAL' ||
      up === 'OPEN' ||
      up === 'RELEASED' ||
      up === 'UNLOCKED' ||
      up === 'NOT BLOCKED'
    ) {
      return '';
    }
    if (up === 'B') return 'Credit Block (SAP B)';
    if (up === 'C') return 'Credit Partial Release (SAP C)';
    if (up === 'Y' || up === 'YES' || up === 'X') return 'Credit Blocked';
    return clean;
  };

  const normalizeDeliveryBlockValue = (rawVal: unknown): string => {
    const clean = cleanImportTokenCell(rawVal);
    if (!clean) return '';
    const up = clean.toUpperCase();
    if (
      up === '0' ||
      up === '00' ||
      up === '-' ||
      up === 'NO' ||
      up === 'NONE' ||
      up === 'CLEAR' ||
      up === 'OPEN'
    ) {
      return '';
    }
    return clean.length <= 4 ? `Deliv Block (${clean})` : clean;
  };

  const normalizeRejectionReasonValue = (rawVal: unknown): string => {
    const clean = cleanImportTokenCell(rawVal);
    if (!clean) return '';
    const up = clean.toUpperCase();
    if (up === '0' || up === '00' || up === '-' || up === 'NO' || up === 'NONE') {
      return '';
    }
    return clean;
  };

  const allowedPlantSet = new Set(
    (options?.allowedPlants || [])
      .map((p) => normalizePlantCode(p))
      .filter(Boolean)
  );
  const excludeBlockedOrders = Boolean(options?.excludeBlockedOrders);
  const autoConvertMtToBags = options?.autoConvertMtToBags !== false;

  // Determine whether this file uses SAP Distribution Channel codes (e.g. 03/10/16) or UOM column
  // so Pen_Rpt() VBA cleaning runs automatically without affecting simple Pending_Order_Template sheets.
  let hasSapNumericDistCodes = false;
  let hasUomValues = false;
  for (let r = headerRowIdx + 1; r < rawGrid.length; r++) {
    const line = rawGrid[r] as unknown[];
    if (!line || line.length === 0) continue;
    if (colDistChannel >= 0) {
      const d = String(line[colDistChannel] ?? '').trim();
      if (/^\d{1,3}$/.test(d)) {
        hasSapNumericDistCodes = true;
      }
    }
    if (colUOM >= 0 && String(line[colUOM] ?? '').trim() !== '') {
      hasUomValues = true;
    }
    if (hasSapNumericDistCodes && hasUomValues) break;
  }

  const applyVbaRawCleaning =
    hasSapNumericDistCodes || hasUomValues || colZoneCode >= 0 || colDistChanDesc >= 0;

  let rawRowCount = 0;
  let deletedRowCount = 0;
  let rejectedRowCount = 0;
  let blockedExcludedCount = 0;
  let uomConvertedCount = 0;
  let excludedPlantRowCount = 0;
  const detectedPlantsSet = new Set<string>();
  let autoExtractedRoutesCount = 0;
  let openMarketAssignedCount = 0;
  const unresolvedNestleRoutes: UnresolvedNestleRouteItem[] = [];

  const rows: CleanedOrderRow[] = [];
  const rowDedupeKeys: string[] = [];
  for (let r = headerRowIdx + 1; r < rawGrid.length; r++) {
    const line = rawGrid[r] as unknown[];
    if (!line || line.length === 0) continue;

    const rawDrCell = cleanImportTokenCell(line[colDR]).toUpperCase();
    const rawShipToCode =
      colPosCode >= 0 && colPosCode < line.length
        ? cleanImportTokenCell(line[colPosCode]).toUpperCase()
        : '';
    const rawShipToName =
      colShipToName >= 0 && colShipToName < line.length
        ? cleanImportTokenCell(line[colShipToName])
        : '';
    const rawPartyS = colParty >= 0 ? cleanImportTokenCell(line[colParty]) : '';
    const hasExplicitPosHeader =
      colPosCode >= 0 && headers[colPosCode]?.toLowerCase().includes('pos');
    const rawPosCol = rawShipToCode;

    // Header-tracked Ship-to / POS Code + Name (with safe AA/AB fallback)
    const drCode = (rawShipToCode || rawDrCell || rawPosCol).toUpperCase();
    const altDrCode = rawDrCell && rawDrCell !== drCode ? rawDrCell : undefined;
    const partyName = rawShipToName || rawPartyS;

    // Skip SAP ALV footer / grand total summary lines
    const partyUp = partyName.toUpperCase();
    if (
      drCode === 'RESULT' ||
      drCode === 'OVERALL RESULT' ||
      drCode === 'TOTAL' ||
      drCode === 'GRAND TOTAL' ||
      partyUp === 'OVERALL RESULT' ||
      partyUp === 'GRAND TOTAL'
    ) {
      continue;
    }

    // Only populate posCode for explicit POS header values or POS-prefixed tokens (e.g. POS1717)
    const explicitPosVal = hasExplicitPosHeader ? rawPosCol : '';
    const aaIsPos = /^POS[\s\-_]*[A-Z0-9]+/i.test(rawShipToCode) ? rawShipToCode : '';
    const posCode =
      explicitPosVal && aaIsPos && explicitPosVal !== aaIsPos
        ? `${explicitPosVal} / ${aaIsPos}`
        : explicitPosVal || aaIsPos;

    const salesOrder = colSO >= 0 ? cleanImportTokenCell(line[colSO]) : '';
    const agency = colAgency >= 0 ? cleanImportTokenCell(line[colAgency]) : '';
    const productCode = colProdCode >= 0 ? cleanImportTokenCell(line[colProdCode]) : '';
    const productDescription =
      (colProdDesc >= 0 ? cleanImportTokenCell(line[colProdDesc]) : '') || productCode;
    const rawQty = Number(String(line[colOpenQty] ?? '0').replace(/,/g, ''));
    let openQuantity = Number.isNaN(rawQty) || rawQty < 0 ? 0 : rawQty;

    if (!drCode && !salesOrder && !productCode && !posCode) continue;

    rawRowCount += 1;

    const rawDistVal = colDistChannel >= 0 ? cleanImportTokenCell(line[colDistChannel]) : '';
    const distNorm = rawDistVal.replace(/^0+/, '') || rawDistVal;
    const rawDistDesc = colDistChanDesc >= 0 ? cleanImportTokenCell(line[colDistChanDesc]) : '';
    const chanDescUp = rawDistDesc.toUpperCase();
    const rawUomUp = colUOM >= 0 ? String(line[colUOM] ?? '').trim().toUpperCase() : '';
    const parsedRejection =
      colRejectionReason >= 0 ? normalizeRejectionReasonValue(line[colRejectionReason]) : '';
    const parsedPlantRaw =
      colPlant >= 0 ? normalizePlantCode(cleanImportTokenCell(line[colPlant])) : '';
    if (parsedPlantRaw) {
      detectedPlantsSet.add(parsedPlantRaw);
    }

    // Always drop SAP Rejected lines (ABGRU set) so cancelled SAP items never plan onto trucks
    if (parsedRejection) {
      rejectedRowCount += 1;
      deletedRowCount += 1;
      continue;
    }

    // Plant whitelist guard (when configured in Watch Folder / Accuracy settings)
    if (allowedPlantSet.size > 0 && parsedPlantRaw && !allowedPlantSet.has(parsedPlantRaw)) {
      excludedPlantRowCount += 1;
      deletedRowCount += 1;
      continue;
    }

    // Raw SAP VBA Filter Rules (Step 5 of Pen_Rpt):
    // Delete Distribution Channel <> "03", "10", "16" | Base UOM = "EA" | Open Quantity = 0
    if (applyVbaRawCleaning) {
      const distFails =
        hasSapNumericDistCodes &&
        distNorm !== '3' &&
        distNorm !== '10' &&
        distNorm !== '16';
      const uomIsEa = hasUomValues && rawUomUp === 'EA';
      const qtyIsZero = openQuantity === 0;
      if (distFails || uomIsEa || qtyIsZero) {
        deletedRowCount += 1;
        continue;
      }
    } else if (openQuantity <= 0) {
      deletedRowCount += 1;
      continue;
    }

    // Normalize UoM MT / TO / QTL -> Bags only when SKU pack weight is explicitly detected in description
    let uomConvertedFromMt = false;
    if (
      autoConvertMtToBags &&
      openQuantity > 0 &&
      (rawUomUp === 'MT' || rawUomUp === 'TO' || rawUomUp === 'TON' || rawUomUp === 'TONS' || rawUomUp === 'QTL')
    ) {
      const wtInfo = parseUnitWeightKg(`${productDescription} ${productCode}`, 50);
      if (wtInfo.detected && wtInfo.kg > 0) {
        const factorKg = rawUomUp === 'QTL' ? 100 : 1000;
        openQuantity = Math.max(1, Math.round((openQuantity * factorKg) / wtInfo.kg));
        uomConvertedFromMt = true;
        uomConvertedCount += 1;
      }
    }

    const parsedCreditRaw =
      colCreditBlock >= 0 ? normalizeCreditBlockValue(line[colCreditBlock]) : '';
    const parsedDeliveryBlock =
      colDeliveryBlock >= 0 ? normalizeDeliveryBlockValue(line[colDeliveryBlock]) : '';
    const combinedBlockAlert = [parsedCreditRaw, parsedDeliveryBlock].filter(Boolean).join(' · ');

    if (excludeBlockedOrders && combinedBlockAlert) {
      blockedExcludedCount += 1;
      deletedRowCount += 1;
      continue;
    }

    // VBA Step 6 Route Cleaning (ExtractRouteFromZone -> ExtractRouteFromParty -> OpenMarket -> RemoveAllText)
    let route = colRoute >= 0 ? String(line[colRoute] ?? '').trim() : '';
    const zoneVal = colZoneCode >= 0 ? cleanImportTokenCell(line[colZoneCode]) : '';
    const cityVal = colCity >= 0 ? cleanImportTokenCell(line[colCity]) : '';
    const isNestleChannel =
      chanDescUp === 'NESTLE' ||
      chanDescUp === 'NESTLE OPEN' ||
      distNorm === '10' ||
      distNorm === '16';
    const isOpenMarketDist = distNorm === '3';

    const rowId = `cln_${r}_${Math.random().toString(36).slice(2, 7)}`;

    if (applyVbaRawCleaning) {
      const routeUpCheck = route.toUpperCase();
      if (!route || route === '#' || routeUpCheck === 'NOT ASSIGNED') {
        if (isNestleChannel) {
          let extracted = extractRouteFromZone(zoneVal);
          if (!extracted) {
            extracted = extractRouteFromParty(rawPartyS || partyName);
          }
          if (extracted) {
            route = extracted;
            autoExtractedRoutesCount += 1;
          } else {
            route = '#';
            unresolvedNestleRoutes.push({
              rowId,
              salesOrder,
              drCode,
              partyName,
              channelDesc: rawDistDesc || (distNorm ? `Dist ${rawDistVal}` : 'NESTLE'),
              zoneCode: zoneVal,
              city: cityVal,
              openQuantity,
            });
          }
        } else {
          route = 'OpenMarket';
          openMarketAssignedCount += 1;
        }
      }

      if (route.toUpperCase() === 'OPENMARKET' || route.toUpperCase() === 'OPEN MARKET') {
        route = 'OpenMarket';
      } else if (route !== '#') {
        const cleanDigits = removeAllTextDigits(route);
        if (cleanDigits !== '') {
          route = String(Number(cleanDigits));
        }
      }
    } else {
      route = cleanImportTokenCell(route);
    }

    const explicitChannel =
      colChannel >= 0 ? parseDispatchChannelText(String(line[colChannel] ?? '')) : undefined;
    const looksLikePosValue =
      /\bPOS[\s\-_]*\d+/i.test(posCode) ||
      posCode.startsWith('POS') ||
      drCode.startsWith('POS');
    const resolvedChannel: DispatchChannel | undefined =
      explicitChannel ||
      (looksLikePosValue
        ? 'POS'
        : isOpenMarketDist || route === 'OpenMarket'
        ? 'OPEN_MARKET'
        : undefined);
    const parsedLineItem =
      colLineItem >= 0 ? normalizeLineItemNo(cleanImportTokenCell(line[colLineItem])) : '';
    const parsedOrderDate = colOrderDate >= 0 ? parseImportedDateCell(line[colOrderDate]) : '';
    const parsedDistChannel =
      distNorm === '3' ? '03' : rawDistVal;
    const parsedPlant = parsedPlantRaw;
    const parsedOverdueDays =
      colOverdueDays >= 0
        ? Math.max(0, Math.round(Number(String(line[colOverdueDays] ?? '0').replace(/,/g, '')) || 0))
        : 0;
    const parsedOverdueAmt =
      colOverdueAmount >= 0
        ? Math.max(0, Math.round(Number(String(line[colOverdueAmount] ?? '0').replace(/,/g, '')) || 0))
        : 0;
    const parsedUnitRate = colRate >= 0 ? parseRateCellValue(line[colRate]) : 0;
    const explicitRateUnit =
      colRateUnit >= 0 ? String(line[colRateUnit] ?? '').trim().toUpperCase() : '';
    const resolvedRateUnit: 'BAG' | 'MT' =
      explicitRateUnit === 'MT'
        ? 'MT'
        : explicitRateUnit === 'BAG'
        ? 'BAG'
        : /\bmt\b|per\s*mt|\/\s*mt|\bton/i.test(rateColHeaderText)
        ? 'MT'
        : /\bbag\b|per\s*bag|\/\s*bag/i.test(rateColHeaderText)
        ? 'BAG'
        : uomConvertedFromMt && parsedUnitRate >= 5000
        ? 'MT'
        : 'BAG';

    const parsedSalesman =
      colSalesman >= 0 ? cleanImportTokenCell(line[colSalesman]) : '';
    const parsedSalesManager =
      colSalesManager >= 0 ? cleanImportTokenCell(line[colSalesManager]) : '';

    rows.push({
      id: rowId,
      salesOrder,
      lineItemNo: parsedLineItem || undefined,
      drCode,
      partyName,
      route,
      agency,
      productCode,
      productDescription,
      openQuantity,
      channel: resolvedChannel,
      posCode: posCode || undefined,
      altDrCode,
      orderDate: parsedOrderDate || undefined,
      distributionChannel: parsedDistChannel || undefined,
      plantCode: parsedPlant || undefined,
      creditBlock: combinedBlockAlert || undefined,
      deliveryBlock: parsedDeliveryBlock || undefined,
      uom: rawUomUp || undefined,
      uomConvertedFromMt: uomConvertedFromMt || undefined,
      unitRate: parsedUnitRate > 0 ? parsedUnitRate : undefined,
      rateUnit: parsedUnitRate > 0 ? resolvedRateUnit : undefined,
      overdueDays: parsedOverdueDays > 0 ? parsedOverdueDays : undefined,
      overdueAmount: parsedOverdueAmt > 0 ? parsedOverdueAmt : undefined,
      salesman: parsedSalesman || undefined,
      salesManager: parsedSalesManager || undefined,
    });

    // Deduplicate partial-dispatch SAP join rows (same SO + DR + explicit SAP Line Item + SKU):
    // when an SO line has multiple partial deliveries, SAP repeats Open Quantity across rows — keep ONLY LAST row.
    const soKey = salesOrder.trim().toUpperCase();
    const prodKey = (normalizeSkuKey(productCode) || productDescription || '').trim().toUpperCase();
    const drKey = drCode.trim().toUpperCase();
    const itemKey = colLineItem >= 0 ? parsedLineItem : '';
    rowDedupeKeys.push(
      dedupePartialEnabled && soKey && (prodKey || itemKey || drKey)
        ? `${soKey}::${drKey}::${itemKey}::${prodKey}`
        : ''
    );
  }

  if (rows.length === 0) {
    if (allowedPlantSet.size > 0 && excludedPlantRowCount > 0 && excludedPlantRowCount >= rawRowCount - rejectedRowCount) {
      throw new Error(
        `Wrong Plant Safety Guard: Is file me sirf Plant [${Array.from(detectedPlantsSet).join(', ')}] ka data hai — Allowed Plants [${Array.from(allowedPlantSet).join(', ')}] se match nahi hua.`
      );
    }
    throw new Error(
      deletedRowCount > 0
        ? `All ${deletedRowCount} row(s) were filtered out by SAP clean rules (Distribution Channel <> 03/10/16, Base UOM = EA, Rejected/Blocked, or Open Qty = 0).`
        : 'No valid pending order records found after header row.'
    );
  }

  let finalRows = rows;
  let partialDispatchDedupedCount = 0;
  if (dedupePartialEnabled && rows.length > 1) {
    const lastIdxByKey = new Map<string, number>();
    rowDedupeKeys.forEach((k, idx) => {
      if (k) lastIdxByKey.set(k, idx);
    });
    finalRows = rows.filter((_, idx) => {
      const k = rowDedupeKeys[idx];
      return !k || lastIdxByKey.get(k) === idx;
    });
    partialDispatchDedupedCount = rows.length - finalRows.length;
  }

  const keptIdSet = new Set(finalRows.map((r) => r.id));
  const filteredUnresolved = unresolvedNestleRoutes.filter((u) => keptIdSet.has(u.rowId));

  const normalizedRows = assignSalesOrderLineItems(finalRows);

  const detectedColumns: string[] = [];
  if (colSO >= 0) detectedColumns.push('Sales Order');
  detectedColumns.push(colLineItem >= 0 ? 'Item No (SAP)' : 'Item No (Auto 10/20)');
  if (colDR >= 0) detectedColumns.push('DR / Sold-to');
  if (colAgency >= 0) detectedColumns.push('Agency');
  if (colRoute >= 0) detectedColumns.push('Route');
  if (colOpenQty >= 0) detectedColumns.push('Open Qty');
  if (colRate >= 0) detectedColumns.push('Rate');
  if (colOrderDate >= 0) detectedColumns.push('Order Date');
  if (colDistChannel >= 0) detectedColumns.push('Dist. Channel');
  if (colPlant >= 0) detectedColumns.push('Plant');
  const creditBlockedRows = normalizedRows.filter(
    (r) => Boolean(r.creditBlock) || Boolean(r.deliveryBlock) || (r.overdueDays || 0) > 0 || (r.overdueAmount || 0) > 0
  ).length;
  if (creditBlockedRows > 0 || colCreditBlock >= 0 || colDeliveryBlock >= 0) {
    detectedColumns.push(`Credit/Deliv Alerts (${creditBlockedRows})`);
  }
  const posRowCount = normalizedRows.filter((r) => r.channel === 'POS' || Boolean(r.posCode)).length;
  if (posRowCount > 0 || colPosCode >= 0) detectedColumns.push(`POS (${posRowCount})`);
  if (applyVbaRawCleaning || rejectedRowCount > 0 || blockedExcludedCount > 0) {
    detectedColumns.push(`Auto-Cleaned (-${deletedRowCount} rows)`);
  }
  if (uomConvertedCount > 0) {
    detectedColumns.push(`MT/QTL->Bags (${uomConvertedCount})`);
  }
  if (partialDispatchDedupedCount > 0) {
    detectedColumns.push(`Partial Deduped (-${partialDispatchDedupedCount} rows)`);
  }

  return {
    rows: normalizedRows,
    fileName,
    detectedColumns,
    posRowCount,
    cleanStats: {
      vbaCleaningApplied: applyVbaRawCleaning,
      sourceSheetName,
      rawRowCount,
      deletedRowCount,
      rejectedRowCount,
      blockedExcludedCount,
      creditBlockedAlertCount: creditBlockedRows,
      uomConvertedCount,
      excludedPlantRowCount,
      detectedPlants: Array.from(detectedPlantsSet),
      partialDispatchDedupedCount,
      keptRowCount: normalizedRows.length,
      autoExtractedRoutesCount,
      openMarketAssignedCount,
      unresolvedNestleRoutes: filteredUnresolved,
      rawHeaders: headers.filter(Boolean),
      rawSampleRow: sampleRowStrings,
    },
  };
}

export type SapPasteParseMode = 'HEADER_MATCHED' | 'SAVED_SAP_LAYOUT' | 'SMART_CONTENT_DETECT';

export type SmartPasteColRole =
  | 'ignore'
  | 'salesOrder'
  | 'lineItemNo'
  | 'orderDate'
  | 'plantCode'
  | 'distributionChannel'
  | 'drCode'
  | 'partyName'
  | 'route'
  | 'agency'
  | 'productCode'
  | 'productDescription'
  | 'uom'
  | 'openQuantity'
  | 'unitRate'
  | 'salesman'
  | 'salesManager';

export const SMART_PASTE_ROLE_LABELS: Record<SmartPasteColRole, string> = {
  ignore: 'Ignore / Skip',
  salesOrder: 'Sales Order',
  lineItemNo: 'Item No (SAP)',
  orderDate: 'Order Date',
  plantCode: 'Plant Code',
  distributionChannel: 'Dist. Channel',
  drCode: 'DR / Sold-to Party',
  partyName: 'Party / Shop Name',
  route: 'Route',
  agency: 'Agency (AG No)',
  productCode: 'Material / SKU Code',
  productDescription: 'Product Description',
  uom: 'UoM (BAG/MT/EA)',
  openQuantity: 'Open Quantity',
  unitRate: 'Rate / Price',
  salesman: 'Salesman',
  salesManager: 'Sales Manager',
};

const SMART_ROLE_TO_SAP_HEADER: Record<SmartPasteColRole, string> = {
  ignore: '',
  salesOrder: 'Sales Order',
  lineItemNo: 'Item No',
  orderDate: 'Order Date',
  plantCode: 'Plant',
  distributionChannel: 'Distribution Channel',
  drCode: 'Sold-to Party',
  partyName: 'Sold-to Party Name',
  route: 'Route',
  agency: 'Agency',
  productCode: 'Product',
  productDescription: 'Product Description',
  uom: 'Base Unit of Measure',
  openQuantity: 'Open Quantity',
  unitRate: 'Rate',
  salesman: 'Salesman',
  salesManager: 'Sales Manager',
};

export interface PastedSapVa05ColumnInfo {
  colIndex: number;
  sample: string;
  role: SmartPasteColRole;
  headerLabel: string;
}

export interface PastedSapVa05ParseResult {
  rows: CleanedOrderRow[];
  mode: SapPasteParseMode;
  modeLabel: string;
  detectedColumns: string[];
  colAssignments: PastedSapVa05ColumnInfo[];
  rawRowCount: number;
  skippedCount: number;
  rawGrid: string[][];
}

function splitDelimitedClipboardLine(line: string, delimiter: 'tab' | 'csv' | 'semi' | 'spaces'): string[] {
  if (delimiter === 'tab') {
    return line.split('\t').map((c) => c.trim());
  }
  if (delimiter === 'spaces') {
    return line.trim().split(/\s{2,}/).map((c) => c.trim());
  }
  const sep = delimiter === 'semi' ? ';' : ',';
  const out: string[] = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < line.length; i += 1) {
    const ch = line[i];
    if (ch === '"') {
      if (inQuotes && line[i + 1] === '"') {
        cur += '"';
        i += 1;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (ch === sep && !inQuotes) {
      out.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  out.push(cur.trim());
  return out;
}

export function parseRawClipboardGrid(rawText: string): string[][] {
  const lines = String(rawText || '')
    .split(/\r?\n/)
    .map((l) => l.replace(/\u00a0/g, ' '))
    .filter((l) => l.trim().length > 0);
  if (lines.length === 0) return [];

  const hasTabs = lines.some((l) => l.includes('\t'));
  const hasSemi = !hasTabs && lines.filter((l) => l.includes(';')).length >= Math.ceil(lines.length * 0.5);
  const hasComma =
    !hasTabs &&
    !hasSemi &&
    lines.filter((l) => l.split(',').length >= 3).length >= Math.ceil(lines.length * 0.5);
  const delimiter: 'tab' | 'csv' | 'semi' | 'spaces' = hasTabs
    ? 'tab'
    : hasSemi
    ? 'semi'
    : hasComma
    ? 'csv'
    : 'spaces';

  // Skip SAP ALV horizontal separator bars (e.g. "---------")
  const parsed = lines
    .filter((l) => !/^[-=+|_\s]+$/.test(l.trim()))
    .map((l) => splitDelimitedClipboardLine(l, delimiter))
    .filter((cells) => cells.some((c) => c.trim() !== ''));
  const maxCols = parsed.reduce((m, r) => Math.max(m, r.length), 0);
  return parsed.map((r) => {
    const padded = r.slice();
    while (padded.length < maxCols) padded.push('');
    return padded;
  });
}

function inferColumnRolesFromSamples(
  dataRows: string[][],
  params?: {
    knownDrCodes?: Set<string>;
    knownProductCodes?: Set<string>;
  }
): SmartPasteColRole[] {
  const colCount = dataRows[0]?.length || 0;
  if (colCount === 0) return [];
  const roles: SmartPasteColRole[] = new Array(colCount).fill('ignore');
  const knownDr = params?.knownDrCodes;
  const knownProd = params?.knownProductCodes;

  const scores = Array.from({ length: colCount }, (_, c) => {
    const vals = dataRows.map((r) => String(r[c] ?? '').trim()).filter(Boolean);
    const n = vals.length || 1;
    let soHits = 0;
    let dateHits = 0;
    let uomHits = 0;
    let drHits = 0;
    let prodHits = 0;
    let descHits = 0;
    let routeHits = 0;
    let plantHits = 0;
    let distHits = 0;
    let lineItemHits = 0;
    let qtyHits = 0;
    let partyHits = 0;
    let rateHits = 0;

    for (const v of vals) {
      const up = v.toUpperCase();
      const numVal = Number(v.replace(/,/g, ''));
      const isNum = !Number.isNaN(numVal) && /^-?\d[\d,]*(?:\.\d+)?$/.test(v);

      if (/^\d{8,12}$/.test(v) && !/^0{8,}$/.test(v)) soHits += 1;
      if (
        /^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}$/.test(v) ||
        /^\d{4}-\d{2}-\d{2}$/.test(v) ||
        /^\d{1,2}-[A-Z]{3}-\d{2,4}$/i.test(v)
      ) {
        dateHits += 1;
      }
      if (/^(BAG|BAGS|EA|PCS|PC|MT|TO|TON|TONS|QTL|KG|KGS)$/i.test(v)) {
        uomHits += 1;
      }
      if (knownDr?.has(up) || /^(DR|POS)[-\s_]?\d+/i.test(up)) {
        drHits += 2;
      } else if (/^\d{5,8}$/.test(v) && !/^1\d{7,}$/.test(v)) {
        drHits += 0.6;
      }
      if (knownProd?.has(up) || /^(FG|MAT|SKU|PRD)[A-Z0-9_-]{3,}$/i.test(up)) {
        prodHits += 2;
      } else if (/^[A-Z0-9_-]{6,14}$/i.test(up) && /[A-Z]/.test(up) && /\d/.test(up)) {
        prodHits += 0.8;
      }
      if (
        /\b\d{1,3}\s*KG\b|\b(MASH|PELLET|CRUMB|FEED|STARTER|FINISHER|GROWER|PRE[\s-]?STARTER|BROILER|LAYER|CATTLE|BUFFALO|NESTLE|DAP|UREA|BAG)\b/i.test(
          up
        )
      ) {
        descHits += 2;
      }
      if (/^(R[-\s]?\d{1,3}|OPEN\s*MARKET|OPENMARKET|MIX|ALL|#)$/i.test(up)) {
        routeHits += 1.5;
      }
      if (/^[1-9]\d{3}$/.test(v)) {
        plantHits += 1;
      }
      if (/^(0?3|10|16|20|30)$/.test(v)) {
        distHits += 1;
      }
      if (/^0{0,4}(10|20|30|40|50|60|70|80|90|100)$/.test(v)) {
        lineItemHits += 1;
      }
      if (isNum && numVal > 0 && numVal <= 50000 && !/^\d{8,12}$/.test(v) && !/^[1-9]\d{3}$/.test(v)) {
        qtyHits += numVal <= 5000 ? 1.2 : 0.7;
      }
      if (isNum && numVal >= 150 && numVal <= 5000 && /\.\d{2}$/.test(v)) {
        rateHits += 1;
      }
      if (
        /[A-Z]{3,}/.test(up) &&
        /\s/.test(v) &&
        !/\b\d{1,3}\s*KG\b|\b(MASH|PELLET|CRUMB|STARTER|FINISHER|GROWER)\b/i.test(up)
      ) {
        partyHits += 1.2;
      }
    }

    return {
      colIndex: c,
      hasData: vals.length > 0,
      soScore: soHits / n,
      dateScore: dateHits / n,
      uomScore: uomHits / n,
      drScore: drHits / n,
      prodScore: prodHits / n,
      descScore: descHits / n,
      routeScore: routeHits / n,
      plantScore: plantHits / n,
      distScore: distHits / n,
      lineItemScore: lineItemHits / n,
      qtyScore: qtyHits / n,
      partyScore: partyHits / n,
      rateScore: rateHits / n,
    };
  });

  const claimed = new Set<number>();
  const assignBest = (
    role: SmartPasteColRole,
    key: keyof Omit<(typeof scores)[number], 'colIndex' | 'hasData'>,
    minScore: number
  ) => {
    let bestIdx = -1;
    let bestScore = minScore;
    for (const sc of scores) {
      if (!sc.hasData || claimed.has(sc.colIndex)) continue;
      const val = sc[key] as number;
      if (val >= bestScore) {
        bestScore = val;
        bestIdx = sc.colIndex;
      }
    }
    if (bestIdx >= 0) {
      roles[bestIdx] = role;
      claimed.add(bestIdx);
    }
  };

  assignBest('salesOrder', 'soScore', 0.5);
  assignBest('orderDate', 'dateScore', 0.5);
  assignBest('uom', 'uomScore', 0.5);
  assignBest('productDescription', 'descScore', 0.6);
  assignBest('productCode', 'prodScore', 0.6);
  assignBest('drCode', 'drScore', 0.55);
  assignBest('route', 'routeScore', 0.6);
  assignBest('partyName', 'partyScore', 0.5);
  assignBest('openQuantity', 'qtyScore', 0.5);
  assignBest('plantCode', 'plantScore', 0.6);
  assignBest('distributionChannel', 'distScore', 0.6);
  assignBest('lineItemNo', 'lineItemScore', 0.7);
  assignBest('unitRate', 'rateScore', 0.7);

  // If Open Quantity still missing, pick rightmost numeric column not assigned to SO/Date/Plant
  if (!roles.includes('openQuantity')) {
    for (let c = colCount - 1; c >= 0; c -= 1) {
      if (claimed.has(c)) continue;
      const vals = dataRows.map((r) => String(r[c] ?? '').trim()).filter(Boolean);
      if (vals.length === 0) continue;
      const allNumeric = vals.every((v) => {
        const n = Number(v.replace(/,/g, ''));
        return !Number.isNaN(n) && n > 0 && n <= 100000 && !/^\d{8,12}$/.test(v);
      });
      if (allNumeric) {
        roles[c] = 'openQuantity';
        claimed.add(c);
        break;
      }
    }
  }

  return roles;
}

export function parsePastedSapVa05Text(
  rawText: string,
  params?: {
    fallbackHeaders?: string[];
    columnRoleOverrides?: Record<number, SmartPasteColRole>;
    knownDrCodes?: Set<string>;
    knownProductCodes?: Set<string>;
    partyByDr?: Map<string, { partyName?: string; route?: string; agency?: string; posCode?: string }>;
    descByProductCode?: Map<string, string>;
    options?: PendingImportAccuracyOptions;
  }
): PastedSapVa05ParseResult {
  const rawGrid = parseRawClipboardGrid(rawText);
  if (rawGrid.length === 0) {
    throw new Error('Koi valid row paste nahi hui. SAP VA05 ya Excel se rows copy karke paste karein.');
  }

  const colMap = loadSapColumnMapping();
  const drCandidates = [
    ...(colMap.drCode ? [colMap.drCode] : []),
    'Sold-to Party',
    'Sold to Party',
    'Sold-to Pt',
    'DR Code',
    'Sold-to',
    'Customer Code',
    'Customer',
    'Ship-to Party',
    'POS Code',
    'KUNAG',
    'KUNNR',
  ];
  const qtyCandidates = [
    ...(colMap.openQuantity ? [colMap.openQuantity] : []),
    'Open Quantity',
    'Open Qty',
    'Open Delivery Qty',
    'Pending Qty',
    'Pending Quantity',
    'Order Quantity',
    'Order Qty',
    'OMENG',
    'KWMENG',
    'Quantity',
    'Qty',
  ];

  // Step 1: Check if pasted grid includes an SAP / Excel header row
  let headerRowIdx = -1;
  if (!params?.columnRoleOverrides || Object.keys(params.columnRoleOverrides).length === 0) {
    for (let r = 0; r < Math.min(5, rawGrid.length - 1); r += 1) {
      const rowHdrs = rawGrid[r].map((h) => String(h || '').trim());
      const hasDr = findHeaderIndex(rowHdrs, drCandidates, 9999, colMap.drCode) !== -1;
      const hasQty = findQuantityHeaderIndex(rowHdrs, qtyCandidates, 9999, colMap.openQuantity) !== -1;
      if (hasDr && hasQty) {
        headerRowIdx = r;
        break;
      }
    }
  }

  const savedSnapshot = params?.fallbackHeaders?.length
    ? { headers: params.fallbackHeaders, fileName: 'Saved Layout', updatedAt: '' }
    : loadLastImportedSapHeaders();

  let workingGrid: unknown[][] = rawGrid;
  let effectiveHeaderIdx = headerRowIdx;
  let mode: SapPasteParseMode = 'HEADER_MATCHED';
  let modeLabel = 'Auto-Matched SAP Headers';
  let colAssignments: PastedSapVa05ColumnInfo[] = [];

  if (headerRowIdx >= 0) {
    mode = 'HEADER_MATCHED';
    modeLabel = 'Pasted Header Row Auto-Matched (Any SAP Variant)';
    const hdrs = rawGrid[headerRowIdx];
    const sample = rawGrid[headerRowIdx + 1] || [];
    colAssignments = hdrs.map((h, i) => ({
      colIndex: i,
      sample: sample[i] || '',
      role: 'ignore' as SmartPasteColRole,
      headerLabel: h || `Col ${i + 1}`,
    }));
  } else if (
    savedSnapshot &&
    (!params?.columnRoleOverrides || Object.keys(params.columnRoleOverrides).length === 0) &&
    rawGrid[0].length >= Math.max(4, savedSnapshot.headers.length - 2) &&
    rawGrid[0].length <= savedSnapshot.headers.length + 2
  ) {
    // Step 2: Headerless paste with column count matching last imported SAP VA05 layout!
    const paddedHeaders = savedSnapshot.headers.slice(0, rawGrid[0].length);
    while (paddedHeaders.length < rawGrid[0].length) {
      paddedHeaders.push(`Col ${paddedHeaders.length + 1}`);
    }
    workingGrid = [paddedHeaders, ...rawGrid];
    effectiveHeaderIdx = 0;
    mode = 'SAVED_SAP_LAYOUT';
    modeLabel = `Matched Last VA05 Layout (${savedSnapshot.headers.length} cols${savedSnapshot.fileName ? ` · ${savedSnapshot.fileName}` : ''})`;
    colAssignments = paddedHeaders.map((h, i) => ({
      colIndex: i,
      sample: rawGrid[0][i] || '',
      role: 'ignore' as SmartPasteColRole,
      headerLabel: h || `Col ${i + 1}`,
    }));
  } else {
    // Step 3: Headerless custom SAP subset paste -> Smart Content Auto-Detect + optional user overrides
    mode = 'SMART_CONTENT_DETECT';
    modeLabel = 'Headerless Smart Column Auto-Detect';
    const inferred = inferColumnRolesFromSamples(rawGrid, {
      knownDrCodes: params?.knownDrCodes,
      knownProductCodes: params?.knownProductCodes,
    });
    const effectiveRoles: SmartPasteColRole[] = inferred.map((r, idx) =>
      params?.columnRoleOverrides && params.columnRoleOverrides[idx] !== undefined
        ? params.columnRoleOverrides[idx]
        : r
    );
    const synthHeaders = effectiveRoles.map((role, i) =>
      role === 'ignore' ? `Extra_${i + 1}` : SMART_ROLE_TO_SAP_HEADER[role]
    );
    workingGrid = [synthHeaders, ...rawGrid];
    effectiveHeaderIdx = 0;
    colAssignments = effectiveRoles.map((role, i) => ({
      colIndex: i,
      sample: rawGrid[0][i] || '',
      role,
      headerLabel: SMART_PASTE_ROLE_LABELS[role],
    }));
  }

  let parsedRes: ReturnType<typeof parsePendingGridToRows>;
  try {
    parsedRes = parsePendingGridToRows(
      workingGrid,
      'VA05_Quick_Paste',
      effectiveHeaderIdx,
      'Clipboard_Paste',
      {
        ...params?.options,
        // For short quick pastes without an explicit UOM/Dist column, never fail silently; let cleaning run safely
      }
    );
  } catch (err) {
    if (err instanceof SapHeaderMappingError) {
      throw new Error(
        'Paste ke columns auto-detect nahi ho paye (kam se kam Sold-to/DR Code aur Open Qty zaroori hai). Column dropdown se fields select karein ya VA05 Header row bhi saath me copy karke paste karein.'
      );
    }
    throw err;
  }

  // Enrich Party Name / Route / Agency / Description from existing Master/Archive/Cleaned if pasted subset omitted them
  const enrichedRows = parsedRes.rows.map((row) => {
    let next = row;
    const drKey = (row.drCode || '').trim().toUpperCase();
    const partyHit = drKey && params?.partyByDr ? params.partyByDr.get(drKey) : undefined;
    if (partyHit) {
      next = {
        ...next,
        partyName: next.partyName || partyHit.partyName || drKey,
        route: next.route || partyHit.route || '',
        agency: next.agency || partyHit.agency || '',
        posCode: next.posCode || partyHit.posCode || undefined,
      };
    }
    const prodKey = (row.productCode || '').trim().toUpperCase();
    if (
      prodKey &&
      (!next.productDescription || next.productDescription.trim().toUpperCase() === prodKey) &&
      params?.descByProductCode?.get(prodKey)
    ) {
      next = {
        ...next,
        productDescription: params.descByProductCode.get(prodKey) || next.productDescription,
      };
    }
    return next;
  });

  return {
    rows: enrichedRows,
    mode,
    modeLabel,
    detectedColumns: parsedRes.detectedColumns,
    colAssignments,
    rawRowCount: parsedRes.cleanStats.rawRowCount,
    skippedCount: parsedRes.cleanStats.deletedRowCount,
    rawGrid,
  };
}

export async function parseArchiveBackupFile(file: File): Promise<{
  records: ArchiveRecord[];
  fileName: string;
}> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
  const targetName =
    workbook.SheetNames.find((n) => n.toLowerCase() === 'demand_archive') ||
    workbook.SheetNames[0];
  if (!targetName) {
    throw new Error('Backup file has no worksheets.');
  }

  const sheet = workbook.Sheets[targetName];
  const rawGrid = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
  if (rawGrid.length < 2) {
    throw new Error('No archive rows found in the backup file.');
  }

  const headers = (rawGrid[0] as unknown[]).map((h) => String(h || '').trim());
  const cDemandId = findHeaderIndex(headers, ['Demand ID'], 0);
  const cDate = findHeaderIndex(headers, ['Date Time', 'Date'], 1);
  const cVeh = findHeaderIndex(headers, ['Vehicle No', 'Gaadi'], 2);
  const cRoute = findHeaderIndex(headers, ['Route'], 3);
  const cAg = findHeaderIndex(headers, ['AG No', 'Agency'], 4);
  const cDr = findHeaderIndex(headers, ['DR Code', 'Sold-to Party'], 5);
  const cSo = findHeaderIndex(headers, ['Sales Order'], 6);
  const cParty = findHeaderIndex(headers, ['Farmer / Party Name', 'Party Name'], 7);
  const cMat = findHeaderIndex(headers, ['Material Code', 'Product'], 8);
  const cDesc = findHeaderIndex(headers, ['Product Description'], 9);
  const cQty = findHeaderIndex(headers, ['Qty', 'Quantity'], 10);
  const cStatus = findHeaderIndex(headers, ['Status'], 11);
  const cObd = findHeaderIndex(headers, ['SAP OBD / Billing No', 'SAP OBD'], 12);
  const cColor = findHeaderIndex(headers, ['Colour Code', 'Color Code'], 13);
  const cChan = findHeaderIndex(headers, ['Channel / Market', 'Channel'], 9999);
  const cPos = findHeaderIndex(headers, ['POS Code', 'POS'], 9999);
  const cOrderDate = findHeaderIndex(headers, ['Order Date'], 9999);
  const cOrigQty = findHeaderIndex(headers, ['Original Pending Qty'], 9999);
  const cDistChan = findHeaderIndex(headers, ['Distribution Channel', 'Dist. Chl'], 9999);
  const cLineItem = findHeaderIndex(headers, ['Line Item No', 'Item No'], 9999);
  const cPlant = findHeaderIndex(headers, ['Plant', 'Plant Code', 'WERKS', 'Delivering Plant'], 9999);
  const cRate = findRateHeaderIndex(headers);
  const cRateUnit = findHeaderIndex(headers, ['Rate Unit', 'Price Unit'], 9999);
  const rateHdrText = cRate >= 0 ? normalizeExcelHeaderText(headers[cRate] || '') : '';

  const records: ArchiveRecord[] = [];
  for (let r = 1; r < rawGrid.length; r++) {
    const line = rawGrid[r] as unknown[];
    const demandId = String(line[cDemandId] ?? '').trim();
    if (!demandId) continue;

    const rawDt = cDate >= 0 ? line[cDate] : '';
    let isoDate = new Date().toISOString();
    if (rawDt instanceof Date && !Number.isNaN(rawDt.getTime())) {
      isoDate = rawDt.toISOString();
    } else if (typeof rawDt === 'number' && rawDt > 25000 && rawDt < 90000) {
      const utcMs = Math.round((rawDt - 25569) * 86400 * 1000);
      const d = new Date(utcMs);
      if (!Number.isNaN(d.getTime())) isoDate = d.toISOString();
    } else if (typeof rawDt === 'string' && rawDt.trim()) {
      const flexMs = parseFlexibleDateTimeMs(rawDt);
      if (flexMs !== null) {
        isoDate = new Date(flexMs).toISOString();
      }
    }

    const qtyNum = Number(String(line[cQty] ?? '0').replace(/,/g, ''));
    const chanRaw = cChan >= 0 ? String(line[cChan] ?? '') : '';
    const posRaw = cPos >= 0 ? String(line[cPos] ?? '').trim().toUpperCase() : '';
    const origQtyNum =
      cOrigQty >= 0 ? Number(String(line[cOrigQty] ?? '').replace(/,/g, '')) : NaN;
    const ordDateVal = cOrderDate >= 0 ? parseImportedDateCell(line[cOrderDate]) : '';
    const distChanVal = cDistChan >= 0 ? cleanImportTokenCell(line[cDistChan]) : '';
    const lineItemVal =
      cLineItem >= 0 ? normalizeLineItemNo(cleanImportTokenCell(line[cLineItem])) : '';
    const plantVal =
      cPlant >= 0 ? normalizePlantCode(cleanImportTokenCell(line[cPlant])) : '';
    const parsedRate = cRate >= 0 ? parseRateCellValue(line[cRate]) : 0;
    const rawRateUnit = cRateUnit >= 0 ? String(line[cRateUnit] ?? '').trim().toUpperCase() : '';
    const resolvedArchiveRateUnit: 'BAG' | 'MT' =
      rawRateUnit === 'MT' || /\bmt\b|per\s*mt|\/\s*mt/i.test(rateHdrText) ? 'MT' : 'BAG';

    records.push({
      id: `imp_${r}_${Math.random().toString(36).slice(2, 7)}`,
      demandId,
      dateTime: isoDate,
      vehicleNo: String(line[cVeh] ?? '').trim().toUpperCase(),
      route: String(line[cRoute] ?? '').trim(),
      agNo: String(line[cAg] ?? '').trim(),
      drCode: String(line[cDr] ?? '').trim().toUpperCase(),
      salesOrder: String(line[cSo] ?? '').trim().toUpperCase(),
      partyName: String(line[cParty] ?? '').trim(),
      materialCode: String(line[cMat] ?? '').trim(),
      productDescription: String(line[cDesc] ?? '').trim(),
      lineItemNo: lineItemVal || undefined,
      plantCode: plantVal || undefined,
      qty: Number.isNaN(qtyNum) ? 0 : qtyNum,
      status: String(line[cStatus] ?? '').trim() || 'Planned',
      sapObdNo: String(line[cObd] ?? '').trim(),
      colorCode: String(line[cColor] ?? '').trim().toUpperCase(),
      deducted: String(line[cStatus] ?? '').trim().toUpperCase().includes('DEDUCTED'),
      channel: parseDispatchChannelText(chanRaw),
      posCode: posRaw || undefined,
      isManual: chanRaw.toUpperCase().includes('MANUAL'),
      orderDate: ordDateVal || undefined,
      originalPendingQty: !Number.isNaN(origQtyNum) && origQtyNum > 0 ? origQtyNum : undefined,
      distributionChannel: distChanVal || undefined,
      unitRate: parsedRate > 0 ? parsedRate : undefined,
      rateUnit: parsedRate > 0 ? resolvedArchiveRateUnit : undefined,
    });
  }

  if (records.length === 0) {
    throw new Error('No valid Demand_Archive records found.');
  }

  return { records, fileName: file.name };
}

/* =========================================================
   PUBLIC FULL-COLOUR, FORMULA-POWERED EXCEL EXPORTS (ExcelJS)
   ========================================================= */
export async function downloadPendingOrderTemplate(sampleRows: CleanedOrderRow[]): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  addCleanedDataSheet(wb, sampleRows);
  await triggerWorkbookDownload(wb, 'Pending_Order_Template.xlsx');
}

export async function exportCleanedAndSummaryReportExcel(
  rows: CleanedOrderRow[],
  stampStr = localDateIso(new Date())
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();

  addCleanedDataSheet(wb, rows);

  const summary = buildSapCleanSummaryReport(rows);
  const rpt = wb.addWorksheet('Summary_Report');
  const vbaHeaderFill: ExcelJS.Fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFD9E1F2' },
  };

  // Left Table: Nestle Route Summary (A2:B...)
  rpt.getCell('A2').value = 'Nestle';
  rpt.getCell('A3').value = 'Route';
  rpt.getCell('B3').value = 'Total';

  let curRow = 4;
  if (summary.nestleRoutes.length > 0) {
    for (const item of summary.nestleRoutes) {
      const nVal = Number(item.route);
      rpt.getCell(curRow, 1).value = !Number.isNaN(nVal) && item.route !== '' ? nVal : item.route;
      rpt.getCell(curRow, 2).value = item.totalQty;
      rpt.getCell(curRow, 2).numFmt = '0';
      curRow += 1;
    }
    rpt.getCell(curRow, 1).value = 'Grand Total';
    rpt.getCell(curRow, 2).value = summary.nestleGrandTotal;
    rpt.getCell(curRow, 2).numFmt = '0';

    for (let r = 2; r <= curRow; r++) {
      for (let c = 1; c <= 2; c++) {
        const cell = rpt.getCell(r, c);
        cell.border = THIN_BORDER;
        cell.font = {
          name: 'Calibri',
          size: 11,
          bold: r <= 3 || r === curRow,
        };
        if (r <= 3 || r === curRow) {
          cell.fill = vbaHeaderFill;
        }
      }
    }
  }

  // Right Table: OpenMarket (Dist Channel = 03) (D1:...)
  rpt.getCell('D1').value = 'Distribution Channel';
  rpt.getCell('E1').value = '03';
  rpt.getCell('E1').numFmt = '@';
  rpt.getCell('E1').alignment = { horizontal: 'right' };
  for (let c = 4; c <= 5; c++) {
    const cell = rpt.getCell(1, c);
    cell.border = THIN_BORDER;
    cell.fill = vbaHeaderFill;
    cell.font = { name: 'Calibri', size: 11, bold: true };
  }

  if (summary.openMarketRows.length > 0 && summary.openMarketPlants.length > 0) {
    const startCol = 4;
    const pCount = summary.openMarketPlants.length;
    const endCol = startCol + pCount + 1;

    rpt.getCell(3, startCol).value = 'OpenMarket';
    rpt.getCell(3, startCol + 1).value = 'Plant';
    rpt.getCell(4, startCol).value = 'Sales Order Date';
    summary.openMarketPlants.forEach((p, idx) => {
      const pNum = Number(p);
      rpt.getCell(4, startCol + 1 + idx).value = !Number.isNaN(pNum) && p !== '' ? pNum : p;
    });
    rpt.getCell(4, endCol).value = 'Grand Total';

    let rCur = 5;
    for (const omRow of summary.openMarketRows) {
      const dCell = rpt.getCell(rCur, startCol);
      dCell.value = omRow.orderDate;
      summary.openMarketPlants.forEach((p, idx) => {
        const val = omRow.plantQty[p] || 0;
        if (val !== 0) {
          const c = rpt.getCell(rCur, startCol + 1 + idx);
          c.value = val;
          c.numFmt = '0';
        }
      });
      const totCell = rpt.getCell(rCur, endCol);
      totCell.value = omRow.rowTotal;
      totCell.numFmt = '0';
      rCur += 1;
    }

    rpt.getCell(rCur, startCol).value = 'Grand Total';
    summary.openMarketPlants.forEach((p, idx) => {
      const c = rpt.getCell(rCur, startCol + 1 + idx);
      c.value = summary.openMarketColTotals[p] || 0;
      c.numFmt = '0';
    });
    const gtCell = rpt.getCell(rCur, endCol);
    gtCell.value = summary.openMarketGrandTotal;
    gtCell.numFmt = '0';

    for (let r = 3; r <= rCur; r++) {
      for (let c = startCol; c <= endCol; c++) {
        const cell = rpt.getCell(r, c);
        cell.border = THIN_BORDER;
        const isHeaderOrTotal = r <= 4 || r === rCur;
        cell.font = {
          name: 'Calibri',
          size: 11,
          bold: isHeaderOrTotal || c === endCol,
        };
        if (isHeaderOrTotal) {
          cell.fill = vbaHeaderFill;
        }
      }
    }
  }

  rpt.getColumn(1).width = 16;
  rpt.getColumn(2).width = 14;
  rpt.getColumn(3).width = 3;
  rpt.getColumn(4).width = 20;
  for (let c = 5; c <= 14; c++) {
    rpt.getColumn(c).width = 14;
  }

  await triggerWorkbookDownload(wb, `Cleaned_And_Summary_${stampStr}.xlsx`);
}

export async function exportArchiveBackupExcel(
  archive: ArchiveRecord[],
  stampStr: string
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  addArchiveSheet(wb, archive);
  await triggerWorkbookDownload(wb, `Demand_Archive_${stampStr}.xlsx`);
}

export async function exportSapPunchExcel(
  lines: SapPunchLine[],
  demandId: string
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  addSapPunchSheet(wb, lines);
  const safeId = (demandId || 'Current').replace(/[^a-zA-Z0-9_-]/g, '_');
  await triggerWorkbookDownload(wb, `OBD_Punch_${safeId}.xlsx`);
}

export async function exportRowWiseExcel(
  lines: RowWiseDemandLine[],
  label: string
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  addRowWiseSheet(wb, lines);
  const safeLabel = (label || 'All_Demands').replace(/[^a-zA-Z0-9_-]/g, '_');
  await triggerWorkbookDownload(wb, `Demand_Row_Wise_${safeLabel}.xlsx`);
}

export async function exportProductTallyExcel(rows: ProductTallyRow[]): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  addProductTallySheet(wb, rows);
  const now = new Date();
  const pad = (n: number) => String(n).padStart(2, '0');
  const stamp = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}`;
  await triggerWorkbookDownload(wb, `Product_Godown_Tally_${stamp}.xlsx`);
}

export async function exportSingleMatrixExcel(
  matrix: DemandMatrixData,
  cleanedData: CleanedOrderRow[],
  sheetTab: 'demand_view' | 'all_merged' = 'demand_view',
  archive: ArchiveRecord[] = [],
  logisticsMeta?: DemandLogisticsMeta,
  defaultBagWeightKg = 50,
  includeQrImage = false
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  const sheetName = sheetTab === 'all_merged' ? 'All_Demands_Merged' : 'Demand_View';
  const ws = wb.addWorksheet(sheetName);
  const { headerProdRow } = renderMatrixBlockOnWorksheet(
    ws,
    1,
    matrix,
    cleanedData,
    archive,
    logisticsMeta,
    defaultBagWeightKg
  );
  applySheetLayoutAndPrint(ws, sheetTab, 2, 20, [headerProdRow]);

  if (includeQrImage && !matrix.isMultiDemand) {
    try {
      const obdNo =
        archive.find(
          (r) =>
            r.demandId.trim().toUpperCase() === matrix.demandId.trim().toUpperCase() &&
            r.sapObdNo?.trim()
        )?.sapObdNo || '';
      const qr = await generateDemandDownloadQr({
        matrix,
        obdNo,
        logisticsMeta,
      });
      if (qr.dataUrl && qr.dataUrl.startsWith('data:image/png')) {
        const imgId = wb.addImage({
          base64: qr.dataUrl,
          extension: 'png',
        });
        // Place QR inside the top-right header zone (Alert/Remark column) so it stays within A4 Landscape print width
        const qrCol = Math.max(10, 9 + matrix.products.length);
        ws.getRow(1).height = Math.max(ws.getRow(1).height || 20, 26);
        ws.getRow(2).height = Math.max(ws.getRow(2).height || 20, 26);
        ws.getColumn(qrCol + 1).width = Math.max(ws.getColumn(qrCol + 1).width || 12, 16);
        ws.addImage(imgId, {
          tl: { col: qrCol, row: 0 },
          ext: { width: 88, height: 88 },
        });
      }
    } catch {
      // Optional QR image skip on failure
    }
  }

  const safeId = (matrix.demandId || sheetName).replace(/[^a-zA-Z0-9_-]/g, '_');
  await triggerWorkbookDownload(wb, `${sheetName}_${safeId}.xlsx`);
}

function addPendingExecutiveSummarySheets(
  wb: ExcelJS.Workbook,
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[],
  fgStock: FgStockItem[],
  opsConfig: WorkspaceOpsConfig | undefined,
  bagWeightKg: number
): { totalProdGap: number } {
  const plannedMap = buildPlannedQtyMap(archive);

  const pipeBySku = new Map<string, number>();
  if (opsConfig?.millPipeline) {
    opsConfig.millPipeline.forEach((b) => {
      if (b.status === 'CANCELLED') return;
      const remQty = Math.max(0, (Number(b.expectedQty) || 0) - (Number(b.receivedQty) || 0));
      if (remQty <= 0) return;
      const key = normalizeSkuKey(b.materialCode || b.productDescription);
      if (!key) return;
      pipeBySku.set(key, (pipeBySku.get(key) || 0) + remQty);
    });
  }

  const fgBySku = new Map<string, { qty: number; desc: string; code: string }>();
  fgStock.forEach((item) => {
    const key = normalizeSkuKey(item.materialCode || item.productDescription);
    if (!key) return;
    const prev = fgBySku.get(key) || {
      qty: 0,
      desc: item.productDescription || item.materialCode,
      code: item.materialCode,
    };
    prev.qty += Math.max(0, Number(item.stockQty) || 0);
    fgBySku.set(key, prev);
  });

  interface PlantAcc {
    plant: string;
    channels: Set<string>;
    routes: Set<string>;
    parties: Set<string>;
    orders: Set<string>;
    skus: Set<string>;
    openBags: number;
    openMt: number;
    plannedBags: number;
    unplannedBags: number;
    overdue3dBags: number;
  }
  interface RouteAcc {
    route: string;
    channelKind: string;
    plants: Set<string>;
    parties: Set<string>;
    orders: Set<string>;
    skus: Set<string>;
    openBags: number;
    openMt: number;
    plannedBags: number;
    unplannedBags: number;
    maxAge: number;
  }
  interface VariantAcc {
    sku: string;
    desc: string;
    plants: Set<string>;
    orders: number;
    openBags: number;
    plannedBags: number;
    unplannedBags: number;
    overdue3dBags: number;
    unitKg: number;
  }

  const plantMap = new Map<string, PlantAcc>();
  const routeMap = new Map<string, RouteAcc>();
  const variantMap = new Map<string, VariantAcc>();
  const chPlantMap = new Map<string, { channel: string; plant: string; sos: Set<string>; parties: Set<string>; openBags: number; plannedBags: number; openMt: number }>();
  const ageBuckets = [
    { label: '0 - 1 Day (Fresh)', min: 0, max: 1, sos: new Set<string>(), parties: new Set<string>(), openBags: 0, unplannedBags: 0 },
    { label: '2 Days', min: 2, max: 2, sos: new Set<string>(), parties: new Set<string>(), openBags: 0, unplannedBags: 0 },
    { label: '3 - 6 Days (Overdue)', min: 3, max: 6, sos: new Set<string>(), parties: new Set<string>(), openBags: 0, unplannedBags: 0 },
    { label: '7+ Days (Critical)', min: 7, max: 99999, sos: new Set<string>(), parties: new Set<string>(), openBags: 0, unplannedBags: 0 },
  ];

  cleanedData.forEach((r) => {
    const open = Math.max(0, Number(r.openQuantity) || 0);
    if (open <= 0) return;
    const key = buildOrderPlanKey(r.drCode, r.salesOrder, r.productCode, r.lineItemNo);
    const planned = Math.min(open, plannedMap.get(key) || 0);
    const unplanned = Math.max(0, open - planned);
    const kg = parseUnitWeightKg(r.productDescription || r.productCode, bagWeightKg).kg;
    const mt = (open * kg) / 1000;
    const age = computeOrderAgingDays(r.orderDate) ?? 0;
    const plant = normalizePlantCode(r.plantCode) || 'UNASSIGNED';
    const route = (r.route || 'UNASSIGNED').trim();
    const chLabel = r.distributionChannel || r.channel || 'STANDARD';
    const skuKey = normalizeSkuKey(r.productCode || r.productDescription);

    // Plant
    let pa = plantMap.get(plant);
    if (!pa) {
      pa = {
        plant,
        channels: new Set(),
        routes: new Set(),
        parties: new Set(),
        orders: new Set(),
        skus: new Set(),
        openBags: 0,
        openMt: 0,
        plannedBags: 0,
        unplannedBags: 0,
        overdue3dBags: 0,
      };
      plantMap.set(plant, pa);
    }
    pa.channels.add(chLabel);
    if (route) pa.routes.add(route);
    if (r.drCode) pa.parties.add(r.drCode);
    if (r.salesOrder) pa.orders.add(r.salesOrder);
    if (skuKey) pa.skus.add(skuKey);
    pa.openBags += open;
    pa.openMt += mt;
    pa.plannedBags += planned;
    pa.unplannedBags += unplanned;
    if (age >= 3) pa.overdue3dBags += open;

    // Route
    let ra = routeMap.get(route);
    if (!ra) {
      ra = {
        route,
        channelKind: chLabel,
        plants: new Set(),
        parties: new Set(),
        orders: new Set(),
        skus: new Set(),
        openBags: 0,
        openMt: 0,
        plannedBags: 0,
        unplannedBags: 0,
        maxAge: 0,
      };
      routeMap.set(route, ra);
    }
    ra.plants.add(plant);
    if (r.drCode) ra.parties.add(r.drCode);
    if (r.salesOrder) ra.orders.add(r.salesOrder);
    if (skuKey) ra.skus.add(skuKey);
    ra.openBags += open;
    ra.openMt += mt;
    ra.plannedBags += planned;
    ra.unplannedBags += unplanned;
    if (age > ra.maxAge) ra.maxAge = age;

    // Variant
    let va = variantMap.get(skuKey);
    if (!va) {
      va = {
        sku: r.productCode,
        desc: r.productDescription || r.productCode,
        plants: new Set(),
        orders: 0,
        openBags: 0,
        plannedBags: 0,
        unplannedBags: 0,
        overdue3dBags: 0,
        unitKg: kg,
      };
      variantMap.set(skuKey, va);
    }
    va.plants.add(plant);
    va.orders += 1;
    va.openBags += open;
    va.plannedBags += planned;
    va.unplannedBags += unplanned;
    if (age >= 3) va.overdue3dBags += open;

    // Channel x Plant
    const cpKey = `${chLabel}__${plant}`;
    let cp = chPlantMap.get(cpKey);
    if (!cp) {
      cp = {
        channel: chLabel,
        plant,
        sos: new Set(),
        parties: new Set(),
        openBags: 0,
        plannedBags: 0,
        openMt: 0,
      };
      chPlantMap.set(cpKey, cp);
    }
    if (r.salesOrder) cp.sos.add(r.salesOrder);
    if (r.drCode) cp.parties.add(r.drCode);
    cp.openBags += open;
    cp.plannedBags += planned;
    cp.openMt += mt;

    // Ageing
    const ab = ageBuckets.find((b) => age >= b.min && age <= b.max) || ageBuckets[0];
    if (r.salesOrder) ab.sos.add(r.salesOrder);
    if (r.drCode) ab.parties.add(r.drCode);
    ab.openBags += open;
    ab.unplannedBags += unplanned;
  });

  const cleanEndRow = Math.max(2, cleanedData.length + 1);
  const archEndRow = Math.max(2, archive.length + 1);
  const fgEndRow = Math.max(2, fgStock.length + 1);

  // Sheet A: Pending_Plant_Summary (with Live SUMIF Formulas & Emerald Excel Theme)
  const wsPlant = wb.addWorksheet('Pending_Plant_Summary');
  wsPlant.mergeCells('A1:L1');
  wsPlant.getCell('A1').value = `PLANT-WISE PENDING ORDERS SUMMARY (${plantMap.size} PLANTS · LIVE FORMULAS)`;
  wsPlant.getCell('A1').fill = EXCEL_EMERALD_FILL;
  wsPlant.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  wsPlant.getRow(1).height = 24;
  const pCols = ['Plant Code', 'Channels', 'Routes', 'Parties', 'SOs', 'SKUs', 'SAP Open Bags', 'Open MT', 'Planned Bags', 'Unplanned Bags', 'Overdue 3d+', 'Est Trucks'];
  pCols.forEach((h, i) => {
    const c = wsPlant.getRow(2).getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
    c.alignment = { horizontal: i >= 2 ? 'right' : 'left', vertical: 'middle' };
  });
  const plantList = Array.from(plantMap.values()).sort((a, b) => b.openBags - a.openBags);
  plantList.forEach((p, idx) => {
    const r = idx + 3;
    const row = wsPlant.getRow(r);
    row.getCell(1).value = p.plant;
    row.getCell(2).value = Array.from(p.channels).join(', ') || '-';
    row.getCell(3).value = p.routes.size;
    row.getCell(4).value = p.parties.size;
    row.getCell(5).value = p.orders.size;
    row.getCell(6).value = p.skus.size;
    row.getCell(7).value =
      p.plant === 'UNASSIGNED'
        ? p.openBags
        : {
            formula: `IFERROR(SUMIF(Cleaned_Data!$Q$2:$Q$${cleanEndRow},A${r},Cleaned_Data!$H$2:$H$${cleanEndRow}),0)`,
            result: p.openBags,
          };
    row.getCell(8).value = {
      formula: `ROUND(G${r}*${bagWeightKg}/1000,2)`,
      result: Number(p.openMt.toFixed(2)),
    };
    row.getCell(9).value = p.plannedBags;
    row.getCell(10).value = { formula: `MAX(0,G${r}-I${r})`, result: p.unplannedBags };
    row.getCell(11).value = p.overdue3dBags;
    row.getCell(12).value = { formula: `ROUNDUP(J${r}/360,0)`, result: Math.ceil(p.unplannedBags / 360) };
    for (let c = 1; c <= 12; c++) {
      const cell = row.getCell(c);
      cell.border = THIN_BORDER;
      cell.font = { name: 'Calibri', size: 10, bold: c === 1 || c === 10 };
      if (c === 8) cell.numFmt = '0.00';
      else if (c >= 3) cell.numFmt = '#,##0';
    }
  });
  if (plantList.length > 0) {
    const tr = plantList.length + 3;
    const totRow = wsPlant.getRow(tr);
    totRow.getCell(1).value = 'GRAND TOTAL';
    for (let c = 3; c <= 12; c++) {
      const colL = colIndexToLetter(c);
      totRow.getCell(c).value = { formula: `SUM(${colL}3:${colL}${tr - 1})` };
      totRow.getCell(c).numFmt = c === 8 ? '0.00' : '#,##0';
    }
    for (let c = 1; c <= 12; c++) {
      totRow.getCell(c).fill = solidFill('FFE2E8F0');
      totRow.getCell(c).font = { name: 'Calibri', size: 10.5, bold: true };
      totRow.getCell(c).border = THIN_BORDER;
    }
  }
  applySheetLayoutAndPrint(wsPlant, 'cleaned_data', 2, 18);

  // Sheet B: Pending_Route_Summary
  const wsRt = wb.addWorksheet('Pending_Route_Summary');
  wsRt.mergeCells('A1:L1');
  wsRt.getCell('A1').value = `ROUTE-WISE PENDING ORDERS SUMMARY (${routeMap.size} ROUTES · LIVE FORMULAS)`;
  wsRt.getCell('A1').fill = EXCEL_EMERALD_FILL;
  wsRt.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  wsRt.getRow(1).height = 24;
  ['Route', 'Channel Kind', 'Plants', 'Parties', 'SOs', 'SKUs', 'SAP Open Bags', 'Open MT', 'Planned Bags', 'Unplanned Bags', 'Max Age (d)', 'Est Trucks'].forEach((h, i) => {
    const c = wsRt.getRow(2).getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });
  const rtList = Array.from(routeMap.values()).sort((a, b) => b.unplannedBags - a.unplannedBags);
  rtList.forEach((rt, idx) => {
    const r = idx + 3;
    const row = wsRt.getRow(r);
    row.getCell(1).value = rt.route;
    row.getCell(2).value = rt.channelKind;
    row.getCell(3).value = Array.from(rt.plants).join(', ') || '-';
    row.getCell(4).value = rt.parties.size;
    row.getCell(5).value = rt.orders.size;
    row.getCell(6).value = rt.skus.size;
    row.getCell(7).value = {
      formula: `IFERROR(SUMIF(Cleaned_Data!$D$2:$D$${cleanEndRow},A${r},Cleaned_Data!$H$2:$H$${cleanEndRow}),0)`,
      result: rt.openBags,
    };
    row.getCell(8).value = { formula: `ROUND(G${r}*${bagWeightKg}/1000,2)`, result: Number(rt.openMt.toFixed(2)) };
    row.getCell(9).value = {
      formula: `IFERROR(SUMIF(Demand_Archive!$D$2:$D$${archEndRow},A${r},Demand_Archive!$K$2:$K$${archEndRow}),0)`,
      result: rt.plannedBags,
    };
    row.getCell(10).value = { formula: `MAX(0,G${r}-I${r})`, result: rt.unplannedBags };
    row.getCell(11).value = rt.maxAge;
    row.getCell(12).value = { formula: `ROUNDUP(J${r}/360,0)`, result: Math.ceil(rt.unplannedBags / 360) };
    for (let c = 1; c <= 12; c++) {
      row.getCell(c).border = THIN_BORDER;
      row.getCell(c).font = { name: 'Calibri', size: 10, bold: c === 1 || c === 10 };
      if (c === 8) row.getCell(c).numFmt = '0.00';
      else if (c >= 4) row.getCell(c).numFmt = '#,##0';
    }
  });
  if (rtList.length > 0) {
    const tr = rtList.length + 3;
    const totRow = wsRt.getRow(tr);
    totRow.getCell(1).value = 'GRAND TOTAL';
    for (let c = 4; c <= 12; c++) {
      if (c === 11) continue;
      const colL = colIndexToLetter(c);
      totRow.getCell(c).value = { formula: `SUM(${colL}3:${colL}${tr - 1})` };
      totRow.getCell(c).numFmt = c === 8 ? '0.00' : '#,##0';
    }
    for (let c = 1; c <= 12; c++) {
      totRow.getCell(c).fill = solidFill('FFE2E8F0');
      totRow.getCell(c).font = { name: 'Calibri', size: 10.5, bold: true };
      totRow.getCell(c).border = THIN_BORDER;
    }
  }
  applySheetLayoutAndPrint(wsRt, 'route_planner', 2, 18);

  // Sheet C: Order_Production_Plan (Live FG + Pipeline vs Open Orders!)
  const wsProd = wb.addWorksheet('Order_Production_Plan');
  wsProd.mergeCells('A1:M1');
  wsProd.getCell('A1').value = 'VARIANT-WISE FG BALANCE & MILL ORDER PRODUCTION PLAN (LIVE FORMULAS)';
  wsProd.getCell('A1').fill = EXCEL_EMERALD_FILL;
  wsProd.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  wsProd.getRow(1).height = 24;
  [
    'Priority',
    'Material Code',
    'Product Description',
    'Plants',
    'SAP Open Bags',
    'Planned Bags',
    'Ready FG Stock',
    'Mill Pipeline',
    'Total Supply (FG+Pipe)',
    'Net To Produce (Bags)',
    'Net Produce MT',
    'Overdue 3d+ Bags',
    'Status',
  ].forEach((h, i) => {
    const c = wsProd.getRow(2).getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });

  let totalProdGap = 0;
  const prodRows = Array.from(variantMap.entries())
    .map(([skuKey, v]) => {
      const ready = fgBySku.get(skuKey)?.qty || 0;
      const pipe = pipeBySku.get(skuKey) || 0;
      const totalSupply = ready + pipe;
      const netProd = Math.max(0, v.openBags - totalSupply);
      totalProdGap += netProd;
      return { ...v, ready, pipe, totalSupply, netProd };
    })
    .sort((a, b) => b.netProd - a.netProd || b.openBags - a.openBags);

  prodRows.forEach((v, idx) => {
    const r = idx + 3;
    const row = wsProd.getRow(r);
    row.getCell(1).value = {
      formula: `IF(J${r}<=0,"4. COVERED",IF(L${r}>0,"1. CRITICAL",IF(G${r}<=0,"2. HIGH (0 FG)","3. PRODUCE")))`,
      result:
        v.netProd <= 0
          ? '4. COVERED'
          : v.overdue3dBags > 0
          ? '1. CRITICAL'
          : v.ready <= 0
          ? '2. HIGH (0 FG)'
          : '3. PRODUCE',
    };
    row.getCell(2).value = v.sku;
    row.getCell(3).value = v.desc;
    row.getCell(4).value = Array.from(v.plants).join(', ') || '-';
    row.getCell(5).value = {
      formula: `IFERROR(SUMIF(Cleaned_Data!$F$2:$F$${cleanEndRow},B${r},Cleaned_Data!$H$2:$H$${cleanEndRow}),0)`,
      result: v.openBags,
    };
    row.getCell(6).value = {
      formula: `IFERROR(SUMIF(Demand_Archive!$I$2:$I$${archEndRow},B${r},Demand_Archive!$K$2:$K$${archEndRow}),0)`,
      result: v.plannedBags,
    };
    row.getCell(7).value = {
      formula: `IFERROR(SUMIF(FG_Stock_Master!$A$2:$A$${fgEndRow},B${r},FG_Stock_Master!$C$2:$C$${fgEndRow}),0)`,
      result: v.ready,
    };
    row.getCell(8).value = v.pipe;
    row.getCell(9).value = { formula: `G${r}+H${r}`, result: v.totalSupply };
    row.getCell(10).value = { formula: `MAX(0,E${r}-I${r})`, result: v.netProd };
    row.getCell(11).value = {
      formula: `ROUND(J${r}*${v.unitKg}/1000,2)`,
      result: Number(((v.netProd * v.unitKg) / 1000).toFixed(2)),
    };
    row.getCell(12).value = v.overdue3dBags;
    row.getCell(13).value = {
      formula: `IF(J${r}<=0,"OK COVERED",IF(I${r}>=E${r},"PIPE COVERS","SHORT - PRODUCE"))`,
      result: v.netProd <= 0 ? 'OK COVERED' : 'SHORT - PRODUCE',
    };

    const rowBg = v.netProd > 0 && v.overdue3dBags > 0 ? 'FFFFF1F2' : v.netProd > 0 ? 'FFFFFBEB' : 'FFECFDF5';
    for (let c = 1; c <= 13; c++) {
      const cell = row.getCell(c);
      cell.fill = solidFill(rowBg);
      cell.border = THIN_BORDER;
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: c === 1 || c === 10 || c === 13,
        color: { argb: c === 10 && v.netProd > 0 ? 'FFB91C1C' : 'FF0F172A' },
      };
      if (c === 11) cell.numFmt = '0.00';
      else if (c >= 5 && c <= 12) cell.numFmt = '#,##0';
    }
  });
  if (prodRows.length > 0) {
    const tr = prodRows.length + 3;
    const totRow = wsProd.getRow(tr);
    totRow.getCell(1).value = 'TOTAL';
    for (let c = 5; c <= 12; c++) {
      const colL = colIndexToLetter(c);
      totRow.getCell(c).value = { formula: `SUM(${colL}3:${colL}${tr - 1})` };
      totRow.getCell(c).numFmt = c === 11 ? '0.00' : '#,##0';
    }
    for (let c = 1; c <= 13; c++) {
      totRow.getCell(c).fill = solidFill('FFE2E8F0');
      totRow.getCell(c).font = { name: 'Calibri', size: 10.5, bold: true };
      totRow.getCell(c).border = THIN_BORDER;
    }
  }
  applySheetLayoutAndPrint(wsProd, 'route_planner', 2, 18);

  // Sheet D: Pending_Ageing_Channel
  const wsAge = wb.addWorksheet('Pending_Ageing_Channel');
  wsAge.mergeCells('A1:G1');
  wsAge.getCell('A1').value = 'DISTRIBUTION CHANNEL x PLANT & ORDER AGEING MATRIX';
  wsAge.getCell('A1').fill = EXCEL_EMERALD_FILL;
  wsAge.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  wsAge.getRow(1).height = 24;
  ['Channel', 'Plant', 'SOs', 'Parties', 'SAP Open Bags', 'Open MT', 'Planned Bags'].forEach((h, i) => {
    const c = wsAge.getRow(2).getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });
  const cpRows = Array.from(chPlantMap.values()).sort((a, b) => b.openBags - a.openBags);
  cpRows.forEach((cp, idx) => {
    const r = idx + 3;
    const row = wsAge.getRow(r);
    [cp.channel, cp.plant, cp.sos.size, cp.parties.size, cp.openBags, Number(cp.openMt.toFixed(2)), cp.plannedBags].forEach((v, ci) => {
      const cell = row.getCell(ci + 1);
      cell.value = v;
      cell.border = THIN_BORDER;
      if (ci === 5) cell.numFmt = '0.00';
      else if (ci >= 2) cell.numFmt = '#,##0';
    });
  });

  const ageStartRow = cpRows.length + 5;
  wsAge.mergeCells(`A${ageStartRow}:E${ageStartRow}`);
  wsAge.getCell(`A${ageStartRow}`).value = 'ORDER AGEING BREAKDOWN (0-1d / 2d / 3-6d / 7+d)';
  wsAge.getCell(`A${ageStartRow}`).fill = solidFill('FF1E293B');
  wsAge.getCell(`A${ageStartRow}`).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  ['Ageing Bucket', 'Orders (SO)', 'Parties', 'SAP Open Bags', 'Unplanned Bags'].forEach((h, i) => {
    const c = wsAge.getRow(ageStartRow + 1).getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });
  ageBuckets.forEach((b, idx) => {
    const row = wsAge.getRow(ageStartRow + 2 + idx);
    [b.label, b.sos.size, b.parties.size, b.openBags, b.unplannedBags].forEach((v, ci) => {
      const cell = row.getCell(ci + 1);
      cell.value = v;
      cell.border = THIN_BORDER;
      if (ci >= 1) cell.numFmt = '#,##0';
    });
  });
  applySheetLayoutAndPrint(wsAge, 'cleaned_data', 2, 18);

  return { totalProdGap };
}

function addFreightAndMasterAndMisSheets(
  wb: ExcelJS.Workbook,
  params: {
    cleanedData: CleanedOrderRow[];
    archive: ArchiveRecord[];
    demandMeta?: Record<string, DemandLogisticsMeta>;
    opsConfig?: WorkspaceOpsConfig;
    bagWeightKg: number;
    lastSapRecoSnapshot?: PersistedSapBillingRecoSnapshot | null;
  }
): { totalFreightPayable: number } {
  const { cleanedData, archive, demandMeta, opsConfig, bagWeightKg, lastSapRecoSnapshot } = params;

  // 1. Freight_Settlement_Ledger (with Live Net Payable Formulas)
  const freightRows = buildTransporterFreightLedger({
    archive,
    demandMeta: demandMeta || {},
    vehicleDirectory: opsConfig?.vehicleDirectory || [],
    defaultBagWeightKg: bagWeightKg,
  });
  const wsFr = wb.addWorksheet('Freight_Settlement_Ledger');
  wsFr.mergeCells('A1:AA1');
  wsFr.getCell('A1').value = `TRANSPORTER FREIGHT & KANTA SETTLEMENT LEDGER (${freightRows.length} TRIPS · LIVE FORMULAS)`;
  wsFr.getCell('A1').fill = EXCEL_EMERALD_FILL;
  wsFr.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  wsFr.getRow(1).height = 24;
  const frHeaders = [
    'SR', 'Date / Time', 'Demand ID', 'Colour', 'Vehicle No', 'Route', 'Transporter', 'Driver',
    'LR / Gate Pass', 'Kanta Slip', 'SAP OBD', 'Bags', 'Planned MT', 'Kanta Net MT', 'Variance Kg',
    'Base Freight (Rs)', 'Detention (Rs)', 'Extra / Adj (Rs)', 'Net Payable (Rs)', 'TDS %',
    'TDS Amt (Rs)', 'After TDS (Rs)', 'POD Status', 'POD Short Bags', 'UTR / Pay Ref', 'Status', 'Bill No',
  ];
  frHeaders.forEach((h, i) => {
    const c = wsFr.getRow(2).getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });
  let totalFreightPayable = 0;
  freightRows.forEach((r, idx) => {
    const rx = idx + 3;
    totalFreightPayable += r.netPayable;
    const row = wsFr.getRow(rx);
    const vals = [
      idx + 1, formatDisplayDateTime(r.dateTime), r.demandId, r.colorCode, r.vehicleNo, r.route || 'ALL',
      r.transporterName || '-', r.driverName || '-', r.lrChallanNo || '-', r.kantaSlipNo || '-',
      r.sapObdNo || '-', r.totalBags, r.plannedMt, r.kantaNetMt || 0, r.kantaNetMt > 0 ? r.varianceKg : 0,
      r.baseFreight, r.detentionCharge, r.freightAdjustment,
      { formula: `P${rx}+Q${rx}+R${rx}`, result: r.netPayable },
      r.tdsPct || 0,
      { formula: `ROUND(S${rx}*T${rx}/100,0)`, result: r.tdsAmount || 0 },
      { formula: `S${rx}-U${rx}`, result: r.payableAfterTds ?? r.netPayable },
      r.podStatus || 'PENDING', r.podShortageBags || 0, r.paymentUtrNo || '-', r.settlementStatus, r.freightBillNo || '-',
    ];
    vals.forEach((v, ci) => {
      const cell = row.getCell(ci + 1);
      cell.value = v as ExcelJS.CellValue;
      cell.border = THIN_BORDER;
      if (ci === 12 || ci === 13) cell.numFmt = '0.00';
      else if (ci === 11 || (ci >= 14 && ci <= 21) || ci === 23) cell.numFmt = '#,##0';
    });
  });
  if (freightRows.length > 0) {
    const tr = freightRows.length + 3;
    const tot = wsFr.getRow(tr);
    tot.getCell(11).value = 'GRAND TOTAL';
    [12, 13, 14, 16, 17, 18, 19, 21, 22].forEach((cIdx) => {
      const L = colIndexToLetter(cIdx);
      tot.getCell(cIdx).value = { formula: `SUM(${L}3:${L}${tr - 1})` };
      tot.getCell(cIdx).numFmt = cIdx === 13 || cIdx === 14 ? '0.00' : '#,##0';
    });
    for (let c = 1; c <= 27; c++) {
      tot.getCell(c).fill = solidFill('FFE2E8F0');
      tot.getCell(c).font = { name: 'Calibri', size: 10.5, bold: true };
      tot.getCell(c).border = THIN_BORDER;
    }
  }
  applySheetLayoutAndPrint(wsFr, 'freight_ledger', 2, 18);

  // 2. MIS_Executive_Summary + Transporter_Ledger
  const misReport = buildMonthlyMisSummary({
    archive,
    cleanedData,
    demandMeta: demandMeta || {},
    vehicleDirectory: opsConfig?.vehicleDirectory || [],
    monthKey: 'ALL',
    defaultBagWeightKg: bagWeightKg,
  });
  const wsMis = wb.addWorksheet('MIS_Executive_Summary');
  wsMis.mergeCells('A1:D1');
  wsMis.getCell('A1').value = `DISPATCH & FREIGHT MIS EXECUTIVE SUMMARY (${misReport.monthLabel})`;
  wsMis.getCell('A1').fill = EXCEL_EMERALD_FILL;
  wsMis.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  wsMis.getRow(1).height = 24;
  ['Metric', 'Value', 'Unit', 'Notes'].forEach((h, i) => {
    const c = wsMis.getRow(2).getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });
  const misKpis: Array<[string, number | { formula: string; result: number }, string, string]> = [
    ['Total Vehicle Demands', { formula: 'IFERROR(MAX(0,COUNTA(Freight_Settlement_Ledger!C3:C2000)),0)', result: misReport.totalDemands }, 'Trips', `${misReport.sapPunchedCount} SAP Punched`],
    ['Unique Vehicles Deployed', misReport.totalVehicles, 'Trucks', `${misReport.totalParties} Active Dealers`],
    ['Total Dispatched Bags', { formula: 'IFERROR(SUM(Demand_Archive!K:K),0)', result: misReport.totalBags }, 'Bags', 'Live from Demand_Archive'],
    ['Total Planned Weight', { formula: 'IFERROR(SUM(Freight_Settlement_Ledger!M3:M2000),0)', result: misReport.totalPlannedMt }, 'MT', 'Live MT sum'],
    ['Total Base Freight', { formula: 'IFERROR(SUM(Freight_Settlement_Ledger!P3:P2000),0)', result: misReport.totalBaseFreight }, 'INR', 'Master rate + manual'],
    ['Total Detention Charges', { formula: 'IFERROR(SUM(Freight_Settlement_Ledger!Q3:Q2000),0)', result: misReport.totalDetention }, 'INR', 'Gate wait charges'],
    ['Net Freight Payable', { formula: 'IFERROR(SUM(Freight_Settlement_Ledger!S3:S2000),0)', result: misReport.totalNetPayable }, 'INR', 'Base + Detention + Adj'],
    ['Freight Settled (Paid)', misReport.settledAmount, 'INR', 'Settled trips'],
    ['Freight Pending Balance', misReport.pendingAmount, 'INR', 'Unsettled trips'],
  ];
  misKpis.forEach(([m, v, u, n], i) => {
    const row = wsMis.getRow(i + 3);
    row.getCell(1).value = m;
    row.getCell(2).value = v as ExcelJS.CellValue;
    row.getCell(3).value = u;
    row.getCell(4).value = n;
    row.getCell(2).numFmt = u === 'MT' ? '0.00' : '#,##0';
    for (let c = 1; c <= 4; c++) row.getCell(c).border = THIN_BORDER;
  });
  wsMis.getColumn(1).width = 30;
  wsMis.getColumn(2).width = 18;
  wsMis.getColumn(3).width = 12;
  wsMis.getColumn(4).width = 36;

  // 3. Detailed 360 Reco & Date/Party/Salesman/Manager MIS
  const detailedBundle = buildDetailedMisAndFullReco({
    cleanedData,
    archive,
    demandMeta: demandMeta || {},
    partyRouteMaster: opsConfig?.partyRouteMaster || [],
    sapRecoSnapshot: lastSapRecoSnapshot || null,
    vehicleDirectory: opsConfig?.vehicleDirectory || [],
    filters: buildDefaultDetailedMisFilter(),
    defaultBagWeightKg: bagWeightKg,
  });

  const ws360 = wb.addWorksheet('360_Full_Reconciliation');
  ws360.mergeCells('A1:U1');
  ws360.getCell('A1').value = `360 FULL RECONCILIATION & ACTION SUGGESTIONS (${detailedBundle.full360Reco.discrepancyCount} GAPS)`;
  ws360.getCell('A1').fill = solidFill(detailedBundle.full360Reco.isZeroError ? 'FF065F46' : 'FF991B1B');
  ws360.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  [
    'SR', 'Bucket', 'Error Flag', 'Date', 'Demand ID', 'Gaadi', 'SAP Gaadi', 'SAP OBD', 'Sales Order',
    'DR Code', 'Party Name', 'Route', 'Plant', 'Channel', 'Salesman', 'Sales Mgr', 'SKU',
    'Open Qty', 'Planned Qty', 'SAP Billed Qty', 'Action Suggestion',
  ].forEach((h, i) => {
    const c = ws360.getRow(2).getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });
  detailedBundle.full360Reco.items.slice(0, 2500).forEach((it, idx) => {
    const row = ws360.getRow(idx + 3);
    [
      idx + 1, it.category, it.isDiscrepancy ? 'ACTION NEEDED' : 'OK',
      it.dateIso ? formatDisplayDate(it.dateIso) : '-', it.demandId || '-',
      it.vehicleNo || '-', it.sapVehicleNo || '-', it.obdNo || '-', it.salesOrder || '-',
      it.drCode || '-', it.partyName || '-', it.route || '-', it.plantCode || '-',
      it.distributionChannelLabel || '-', it.salesman || '-', it.salesManager || '-',
      it.materialCode || '-', it.sapOpenQty, it.plannedQty, it.actualBilledQty, it.suggestedAction || it.diagnosis,
    ].forEach((v, ci) => {
      const cell = row.getCell(ci + 1);
      cell.value = v;
      cell.border = THIN_BORDER;
      if (it.isDiscrepancy) cell.fill = solidFill('FFFFF1F2');
      if (ci >= 17 && ci <= 19) cell.numFmt = '#,##0';
    });
  });
  applySheetLayoutAndPrint(ws360, 'ops_radar', 2, 18);

  const wsSmMis = wb.addWorksheet('Salesman_Manager_MIS');
  wsSmMis.mergeCells('A1:I1');
  wsSmMis.getCell('A1').value = 'DAILY PARTY / SALESMAN / SALES MANAGER / ROUTE MIS';
  wsSmMis.getCell('A1').fill = EXCEL_EMERALD_FILL;
  wsSmMis.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  ['Salesman', 'Sales Manager', 'Parties', 'Trucks', 'Routes', 'Open Bags', 'Planned Bags', 'Billed Bags', 'Pending Bal'].forEach((h, i) => {
    const c = wsSmMis.getRow(2).getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });
  detailedBundle.salesmanWise.forEach((sm, idx) => {
    const row = wsSmMis.getRow(idx + 3);
    [
      sm.salesman, sm.salesManagers.join(', '), sm.partiesCount, sm.vehiclesCount, sm.routesCount,
      sm.openPendingPoolBags, sm.plannedBags, sm.billedBags, sm.remainingOpenBags,
    ].forEach((v, ci) => {
      const cell = row.getCell(ci + 1);
      cell.value = v;
      cell.border = THIN_BORDER;
      if (ci >= 2) cell.numFmt = '#,##0';
    });
  });
  applySheetLayoutAndPrint(wsSmMis, 'ops_radar', 2, 18);

  // 4. Master Directories (DR_Agency_Route_Master & Vehicle_Master) for Offline VLOOKUP/VBA
  const syncedParties = buildSyncedPartyMasterEntries(
    opsConfig?.partyRouteMaster || [],
    cleanedData,
    archive,
    opsConfig?.agencyRules || {}
  ).entries;
  const syncedVehicles = buildSyncedVehicleDirectoryEntries(
    opsConfig?.vehicleDirectory || [],
    archive,
    demandMeta || {}
  ).entries;

  const wsParties = wb.addWorksheet('DR_Agency_Route_Master');
  wsParties.mergeCells('A1:K1');
  wsParties.getCell('A1').value = `DR CODE / AGENCY / ROUTE MASTER DIRECTORY (${syncedParties.length})`;
  wsParties.getCell('A1').fill = EXCEL_EMERALD_FILL;
  wsParties.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  ['SR', 'DR Code', 'AG No', 'Party Name', 'Route', 'Default Channel', 'POS Code', 'Default Vehicle No', 'Salesman', 'Sales Manager', 'Status / Credit Note'].forEach((h, i) => {
    const c = wsParties.getRow(2).getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });
  syncedParties.forEach((p, idx) => {
    const row = wsParties.getRow(idx + 3);
    [
      idx + 1, p.drCode, p.agNo, p.partyName, p.route, p.defaultChannel, p.posCode,
      p.defaultVehicleNo, p.salesman || '', p.salesManager || '', p.creditNote || p.status,
    ].forEach((v, ci) => {
      const c = row.getCell(ci + 1);
      c.value = v;
      c.border = THIN_BORDER;
    });
  });
  applySheetLayoutAndPrint(wsParties, 'master_sheet', 2, 18);

  const wsVeh = wb.addWorksheet('Vehicle_Master');
  wsVeh.mergeCells('A1:I1');
  wsVeh.getCell('A1').value = `VEHICLE & TRANSPORTER MASTER (${syncedVehicles.length})`;
  wsVeh.getCell('A1').fill = EXCEL_EMERALD_FILL;
  wsVeh.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  ['SR', 'Vehicle No', 'Transporter Name', 'Driver Name', 'Driver Mobile', 'Capacity (MT)', 'Max Bags', 'Freight Mode', 'Freight Rate (Rs)'].forEach((h, i) => {
    const c = wsVeh.getRow(2).getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });
  syncedVehicles.forEach((v, idx) => {
    const row = wsVeh.getRow(idx + 3);
    [
      idx + 1, v.vehicleNo, v.transporterName, v.driverName, v.driverMobile,
      v.defaultCapacityMt || 0, v.maxBags || 0, v.freightMode, v.freightRate || 0,
    ].forEach((val, ci) => {
      const c = row.getCell(ci + 1);
      c.value = val;
      c.border = THIN_BORDER;
    });
  });
  applySheetLayoutAndPrint(wsVeh, 'master_sheet', 2, 18);

  return { totalFreightPayable };
}

export interface FullWorkbookExportParams {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  currentMatrix: DemandMatrixData | null;
  quickInput?: {
    vehicleNo: string;
    rawParties: string;
    routeFilter: string;
    freightRate?: number;
    freightMode?: string;
    transporter?: string;
    channel?: string;
    posCode?: string;
  };
  demandMeta?: Record<string, DemandLogisticsMeta>;
  defaultBagWeightKg?: number;
  fgStock?: FgStockItem[];
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
  opsConfig?: WorkspaceOpsConfig;
  lastSapRecoSnapshot?: PersistedSapBillingRecoSnapshot | null;
}

export async function buildFullWorkbookExcelObject(
  params: FullWorkbookExportParams
): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  const bagWeightKg = params.defaultBagWeightKg || 50;
  const fgList = params.fgStock || [];
  const fgMode: FgDeductionMode = params.fgDeductionMode || 'UNPUNCHED';

  // Compute Quick Input KPI totals ahead of rendering Quick_Input so cached values match live formulas
  const totalReadyFg = fgList.reduce((s, item) => s + Math.max(0, Number(item.stockQty) || 0), 0);

  // Add Pending Executive Summaries + Production Plan FIRST to obtain live totals, or add in logical workbook order!
  // We'll create Quick_Input first so it's Tab #1 in Excel, passing computed totals!
  const preProdPlanned = buildPlannedQtyMap(params.archive);
  const prePipe = new Map<string, number>();
  (params.opsConfig?.millPipeline || []).forEach((b) => {
    if (b.status === 'CANCELLED') return;
    const remQty = Math.max(0, (Number(b.expectedQty) || 0) - (Number(b.receivedQty) || 0));
    const k = normalizeSkuKey(b.materialCode || b.productDescription);
    if (k && remQty > 0) prePipe.set(k, (prePipe.get(k) || 0) + remQty);
  });
  const preFg = new Map<string, number>();
  fgList.forEach((it) => {
    const k = normalizeSkuKey(it.materialCode || it.productDescription);
    if (k) preFg.set(k, (preFg.get(k) || 0) + Math.max(0, Number(it.stockQty) || 0));
  });
  const preReq = new Map<string, number>();
  params.cleanedData.forEach((r) => {
    const o = Math.max(0, Number(r.openQuantity) || 0);
    if (o <= 0) return;
    const pk = buildOrderPlanKey(r.drCode, r.salesOrder, r.productCode, r.lineItemNo);
    void pk;
    void preProdPlanned;
    const k = normalizeSkuKey(r.productCode || r.productDescription);
    if (k) preReq.set(k, (preReq.get(k) || 0) + o);
  });
  let totalProdGap = 0;
  preReq.forEach((reqQty, sku) => {
    const avail = (preFg.get(sku) || 0) + (prePipe.get(sku) || 0);
    totalProdGap += Math.max(0, reqQty - avail);
  });
  const preFreight = buildTransporterFreightLedger({
    archive: params.archive,
    demandMeta: params.demandMeta || {},
    vehicleDirectory: params.opsConfig?.vehicleDirectory || [],
    defaultBagWeightKg: bagWeightKg,
  });
  const totalFreightPayable = preFreight.reduce((s, r) => s + r.netPayable, 0);

  // 1. Quick_Input (Emerald Excel Look — Full Entry Box + Live KPI Dashboard + 25 Macro Slots + J:P Pre-Demand Table)
  addQuickInputSheet(wb, params.cleanedData, params.archive, params.quickInput, {
    totalReadyFg,
    totalProdGap,
    totalFreightPayable,
    currentMatrix: params.currentMatrix,
    bagWeightKg,
  });

  // 2. Demand_View + 3. OBD_Punch_Sheet
  if (params.currentMatrix) {
    const wsView = wb.addWorksheet('Demand_View');
    const curMeta = getDemandMetaEntry(params.demandMeta, params.currentMatrix.demandId);
    const { headerProdRow } = renderMatrixBlockOnWorksheet(
      wsView,
      1,
      params.currentMatrix,
      params.cleanedData,
      params.archive,
      curMeta,
      bagWeightKg
    );
    applySheetLayoutAndPrint(wsView, 'demand_view', 2, 20, [headerProdRow]);

    const punch = buildSapPunchList(params.currentMatrix);
    addSapPunchSheet(wb, punch);
  } else {
    const wsViewEmpty = wb.addWorksheet('Demand_View');
    wsViewEmpty.getCell('A1').value = 'VEHICLE NO:';
    wsViewEmpty.getCell('A2').value = 'COLOUR CODE';
    wsViewEmpty.getCell('F2').value = 'DEMAND ID';
    applySheetLayoutAndPrint(wsViewEmpty, 'demand_view', 2, 20);
    addSapPunchSheet(wb, []);
  }

  // 4. Demand_Row_Wise
  const rowWiseLines =
    params.archive.length > 0
      ? buildRowWiseLinesFromArchive(params.archive)
      : buildRowWiseLinesFromMatrix(params.currentMatrix, params.archive);
  addRowWiseSheet(wb, rowWiseLines);

  // 5. Product_Tally
  const productTallyRows = buildProductTally(params.archive, bagWeightKg);
  addProductTallySheet(wb, productTallyRows);

  // 6. Demand_Archive
  addArchiveSheet(wb, params.archive);

  // 7. All_Demands_Merged
  const merged = buildAllMergedMatrix(params.archive);
  if (merged) {
    const wsMerged = wb.addWorksheet('All_Demands_Merged');
    const { headerProdRow } = renderMatrixBlockOnWorksheet(
      wsMerged,
      1,
      merged,
      params.cleanedData,
      params.archive,
      undefined,
      bagWeightKg
    );
    applySheetLayoutAndPrint(wsMerged, 'all_merged', 2, 20, [headerProdRow]);
  } else {
    const wsMergedEmpty = wb.addWorksheet('All_Demands_Merged');
    wsMergedEmpty.getCell('A1').value = 'ALL DEMANDS MERGED (Generate or Import Demands to populate)';
    applySheetLayoutAndPrint(wsMergedEmpty, 'all_merged', 2, 20);
  }

  // 8. All_Demands_Individual
  const indivBlocks = buildAllIndividualMatrices(params.archive);
  if (indivBlocks.length > 0) {
    const wsIndiv = wb.addWorksheet('All_Demands_Individual');
    let nextRow = 1;
    const tallRows: number[] = [];
    indivBlocks.forEach((blk, idx) => {
      const { endRow, headerProdRow } = renderMatrixBlockOnWorksheet(
        wsIndiv,
        nextRow,
        blk,
        params.cleanedData,
        params.archive,
        getDemandMetaEntry(params.demandMeta, blk.demandId),
        bagWeightKg
      );
      tallRows.push(headerProdRow);
      if (idx < indivBlocks.length - 1) {
        wsIndiv.getRow(endRow).addPageBreak();
      }
      nextRow = endRow + 3;
    });
    applySheetLayoutAndPrint(wsIndiv, 'all_individual', 2, 18, tallRows);
  } else {
    const wsIndivEmpty = wb.addWorksheet('All_Demands_Individual');
    wsIndivEmpty.getCell('A1').value = 'ALL DEMANDS INDIVIDUAL (Generate or Import Demands to populate)';
    applySheetLayoutAndPrint(wsIndivEmpty, 'all_individual', 2, 18);
  }

  // 9. Daily_Vehicle_Summary
  const summary = buildDailyVehicleSummary(params.archive, bagWeightKg);
  addDailySummarySheet(wb, summary);

  // 10. Remaining_Open_Balance
  const balance = buildRemainingOpenBalance(params.cleanedData, params.archive);
  addRemainingBalanceSheet(wb, balance);

  // 10B. Partial_Reduced_Materials
  const partialData = buildPartialReducedMaterialRows(params.cleanedData, params.archive);
  addPartialMaterialsSheet(wb, partialData.rows, partialData.materialSummaries);

  // 10C. Daily Dispatch Register Summary & Details
  const register = buildDailyDispatchRegister(params.cleanedData, params.archive, bagWeightKg);
  addDispatchRegisterSummarySheet(wb, register);
  addDispatchRegisterDetailsSheet(wb, register.details);

  // 10D. NEW: Pending Plant/Route/Production Plan/Ageing Executive Summary Sheets (Live SUMIF Formulas!)
  addPendingExecutiveSummarySheets(
    wb,
    params.cleanedData,
    params.archive,
    fgList,
    params.opsConfig,
    bagWeightKg
  );

  // 11. Route_Summary + FG_Stock_Master + Dedicated Separate Sheet per Route
  const routeOverviews =
    params.cleanedData.length > 0
      ? computeAllRoutesOverview({
          cleanedData: params.cleanedData,
          archive: params.archive,
          fgStock: fgList,
          fgDeductionMode: fgMode,
          fgBaselineAt: params.fgBaselineAt,
          defaultBagWeightKg: bagWeightKg,
        })
      : [];
  addRouteOverviewSheet(wb, routeOverviews);
  addFgStockSheet(wb, fgList);
  for (const ov of routeOverviews) {
    const rtPlan = computeRoutePlanAllocation({
      cleanedData: params.cleanedData,
      archive: params.archive,
      fgStock: fgList,
      selectedRoute: ov.route,
      fgDeductionMode: fgMode,
      fgBaselineAt: params.fgBaselineAt,
      defaultBagWeightKg: bagWeightKg,
    });
    addRoutePlanSheet(wb, `Route_${ov.route}`, ov.route, rtPlan);
  }

  // 11B. NEW: Freight Settlement, MIS Executive Summary, Salesman/Manager MIS, 360 Reco & Master Directories
  addFreightAndMasterAndMisSheets(wb, {
    cleanedData: params.cleanedData,
    archive: params.archive,
    demandMeta: params.demandMeta,
    opsConfig: params.opsConfig,
    bagWeightKg,
    lastSapRecoSnapshot: params.lastSapRecoSnapshot,
  });

  // 12. Cleaned_Data
  addCleanedDataSheet(wb, params.cleanedData);

  // 13. VBA_Macro_Setup (25 Macros Index)
  addVbaSetupGuideSheet(wb);

  return wb;
}

export async function buildFullWorkbookExcelBuffer(
  params: FullWorkbookExportParams
): Promise<Uint8Array> {
  const wb = await buildFullWorkbookExcelObject(params);
  const rawBuf = await wb.xlsx.writeBuffer();
  return new Uint8Array(rawBuf);
}

export async function exportFullWorkbookExcel(params: FullWorkbookExportParams): Promise<void> {
  const wb = await buildFullWorkbookExcelObject(params);
  const now = new Date();
  const pad = (n: number) => String(n).padStart(2, '0');
  const stamp = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(
    now.getHours()
  )}${pad(now.getMinutes())}`;
  await triggerWorkbookDownload(wb, `Dispatch_Demand_Workbook_V18_${stamp}.xlsx`);
}

/* =========================================================
   FG STOCK IMPORT / TEMPLATE & ROUTE-WISE PLAN SHEETS
   ========================================================= */

export interface FgStockImportAccuracyOptions {
  allowedPlants?: string[];
  allowedSlocs?: string[];
  autoConvertMtToBags?: boolean;
}

export async function parseFgStockFile(
  file: File,
  options?: FgStockImportAccuracyOptions
): Promise<{
  items: FgStockItem[];
  fileName: string;
  fileTimestampIso: string;
  totalRowsRead: number;
  skippedOtherPlantCount: number;
  skippedOtherSlocCount: number;
  uomConvertedCount: number;
  detectedPlants: string[];
  detectedSlocs: string[];
}> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array' });
  if (workbook.SheetNames.length === 0) {
    throw new Error('Selected FG stock file has no worksheets.');
  }

  const customMap = loadSapColumnMapping();
  const matCandidates = [
    ...(customMap.productCode ? [customMap.productCode] : []),
    'Material Code',
    'Material Number',
    'Material No.',
    'Material No',
    'Material ID',
    'Material_Code',
    'Mat. Code',
    'Mat Code',
    'Mat_No',
    'Matl',
    'Material',
    'FG Material',
    'FG Code',
    'FG Item',
    'SAP Code',
    'Product Code',
    'Product ID',
    'Product',
    'SKU Code',
    'SKU No',
    'SKU ID',
    'SKU',
    'Item Code',
    'Item ID',
    'Item No',
    'Item',
    'Part No',
    'Part Code',
    'Article',
    'Grade',
    'MATNR',
    'Code',
  ];
  const descCandidates = [
    ...(customMap.productDescription ? [customMap.productDescription] : []),
    'Product Description',
    'Material Description',
    'Description',
    'SKU Name',
    'Item Name',
    'Short Text',
    'MAKTX',
  ];
  const qtyCandidates = [
    'Current FG Stock',
    'FG Stock',
    'Valuated Unrestricted-Use Stock',
    'Valuated Unrestricted-Use',
    'Val. Unrestricted-Use',
    'Val. Unrestr.-Use',
    'Val. Unrestr. Use',
    'Val.Unrestr.-Use',
    'Val. Unrestr',
    'Unrestricted-Use Stock',
    'Unrestricted-Use',
    'Unrestricted Use Stock',
    'Unrestricted Use',
    'Unrestricted Stock Qty',
    'Unrestricted Stock',
    'Unrestr.-Use',
    'Unrestr. Use',
    'Unrestr. Stock',
    'Unrest. Use',
    'Stock in Unrestr.-Use',
    'Stock in Unrest. Use',
    'Unrestricted',
    'Unrestr',
    'Total Stock Qty',
    'Total Stock',
    'Available Stock',
    'Available Qty',
    'Available',
    'Closing Stock',
    'Closing Balance',
    'Opening Stock',
    'Opening Balance',
    'Opening Qty',
    'Current Stock',
    'Physical Stock',
    'Godown Stock',
    'Free Stock',
    'Sellable Stock',
    'Net Stock',
    'On-Hand Qty',
    'On Hand Qty',
    'On Hand',
    'SOH',
    'Stock In Hand',
    'Stock (Bags)',
    'Stock (MT)',
    'Stock Quantity',
    'Stock Qty',
    'Quantity (Bags)',
    'Qty (Bags)',
    'Qty in Bags',
    'LABST',
    'CLABS',
    'Stock',
    'Quantity',
    'Qty',
    'Bags',
  ];
  const plantCandidates = [
    ...(customMap.plant ? [customMap.plant] : []),
    'Plant',
    'Plant Code',
    'WERKS',
    'Site',
    'Supply Plant',
  ];
  const slocCandidates = [
    'Storage Location',
    'SLoc',
    'Stor. Loc.',
    'Stor Loc',
    'LGORT',
    'Godown',
    'Location',
  ];
  const batchCandidates = ['Batch', 'CHARG', 'Lot No', 'Godown / Location'];
  const uomCandidates = [
    ...(customMap.uom ? [customMap.uom] : []),
    'Base Unit of Measure',
    'Base Unit',
    'Unit of Entry',
    'UoM',
    'UOM',
    'MEINS',
    'Unit',
  ];

  // Guard against Blocked / Quality Inspection / Transit / Restricted / Value columns
  // while NEVER false-blocking "Unrestricted Stock" or SAP "Val. Unrestr.-Use".
  const isBlockedOrQualityHdr = (h: string) => {
    const isUnrestricted = h.includes('unrestrict') || h.includes('unrestr') || h.includes('unrest.');
    if (
      isUnrestricted &&
      !h.includes('value') &&
      !h.includes('currency') &&
      !h.includes('amount') &&
      !h.includes('price')
    ) {
      return false;
    }
    return (
      /\bblocked\b/.test(h) ||
      h.includes('quality') ||
      /\binsp(\.|ection)?\b/.test(h) ||
      /\btransit\b/.test(h) ||
      /\breturns?\b/.test(h) ||
      /\brestricted\b/.test(h) ||
      /\bscrap\b/.test(h) ||
      h.includes('value') ||
      h.includes('total val') ||
      h.includes('stock val') ||
      h.includes('val. in') ||
      h.includes('amount') ||
      /\bamt\b/.test(h) ||
      h.includes('price') ||
      h.includes('currency') ||
      h === 'waers'
    );
  };

  const resolveFgQtyCol = (
    headers: string[],
    gridRows?: unknown[][],
    hdrRowIdx?: number,
    matIdx?: number
  ): number => {
    const normFgHdrs = headers.map((h) => normalizeExcelHeaderText(h));
    const compactFgHdrs = headers.map((h) => normalizeCompactHeaderText(h));

    for (const cand of qtyCandidates) {
      const cNorm = normalizeExcelHeaderText(cand);
      const exactIdx = normFgHdrs.findIndex((h) => h === cNorm && !isBlockedOrQualityHdr(h));
      if (exactIdx !== -1) return exactIdx;
    }
    for (const cand of qtyCandidates) {
      const cCompact = normalizeCompactHeaderText(cand);
      if (!cCompact) continue;
      const compIdx = compactFgHdrs.findIndex(
        (h, i) => h === cCompact && !isBlockedOrQualityHdr(normFgHdrs[i] || '')
      );
      if (compIdx !== -1) return compIdx;
    }
    for (const cand of qtyCandidates) {
      const cNorm = normalizeExcelHeaderText(cand);
      if (cNorm.length < 3) continue;
      const partIdx = normFgHdrs.findIndex((h) => h.includes(cNorm) && !isBlockedOrQualityHdr(h));
      if (partIdx !== -1) return partIdx;
    }
    if (
      headers.length > 2 &&
      headers.length <= 6 &&
      !isBlockedOrQualityHdr(normFgHdrs[2] || '') &&
      (normFgHdrs[2] || '') !== ''
    ) {
      return 2;
    }
    // Generic custom-header numeric fallback: if Material column is known and there is a
    // clean numeric column not marked as Plant/SLoc/Blocked/Quality/Value, pick it.
    if (gridRows && typeof hdrRowIdx === 'number' && typeof matIdx === 'number' && matIdx >= 0) {
      for (let c = 0; c < headers.length; c++) {
        if (c === matIdx) continue;
        const hn = normFgHdrs[c] || '';
        if (!hn || isBlockedOrQualityHdr(hn)) continue;
        if (
          hn.includes('plant') ||
          hn.includes('sloc') ||
          hn.includes('stor') ||
          hn.includes('batch') ||
          hn.includes('uom') ||
          hn.includes('unit') ||
          hn.includes('desc') ||
          hn.includes('name') ||
          hn.includes('date') ||
          hn.includes('code')
        ) {
          continue;
        }
        let numericSamples = 0;
        let nonNumericSamples = 0;
        for (let r = hdrRowIdx + 1; r < Math.min(gridRows.length, hdrRowIdx + 20); r++) {
          const cell = (gridRows[r] as unknown[])?.[c];
          const txt = String(cell ?? '').trim();
          if (!txt) continue;
          const num = Number(txt.replace(/,/g, ''));
          if (Number.isFinite(num)) numericSamples += 1;
          else nonNumericSamples += 1;
        }
        if (numericSamples > 0 && nonNumericSamples === 0) {
          return c;
        }
      }
    }
    return -1;
  };

  const prioritizeSheets = [...workbook.SheetNames].sort((a, b) => {
    const score = (name: string) => {
      const n = name.toLowerCase();
      if (n.includes('fg_stock') || n.includes('fg stock')) return 0;
      if (n.includes('fg') || n.includes('mb52') || n.includes('mmbe')) return 1;
      if (n.includes('stock') || n.includes('inventory')) return 2;
      if (n.includes('summary') || n.includes('cover') || n.includes('param') || n.includes('guide')) return 9;
      return 5;
    };
    return score(a) - score(b);
  });

  let rawGrid: unknown[][] = [];
  let headerRowIdx = 0;
  let headers: string[] = [];
  let colMat = -1;
  let colQty = -1;
  let firstSheetName = prioritizeSheets[0];
  let firstSheetSampleHeaders: string[] = [];

  for (const sName of prioritizeSheets) {
    const sheet = workbook.Sheets[sName];
    if (!sheet) continue;
    const grid = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
    if (grid.length < 2) continue;
    if (rawGrid.length === 0) {
      rawGrid = grid;
      firstSheetName = sName;
      for (let r = 0; r < Math.min(10, grid.length); r++) {
        const vals = (grid[r] as unknown[]).map((h) => String(h || '').trim()).filter(Boolean);
        if (vals.length >= 2) {
          firstSheetSampleHeaders = vals;
          break;
        }
      }
    }

    let matchedOnSheet = false;
    for (let r = 0; r < Math.min(45, grid.length); r++) {
      const rowHdrs = (grid[r] as unknown[]).map((h) => String(h || '').trim());
      if (rowHdrs.filter(Boolean).length < 2) continue;
      const tryMat = findHeaderIndex(rowHdrs, matCandidates, 9999);
      const tryQty = resolveFgQtyCol(rowHdrs, grid, r, tryMat);
      if (tryMat !== -1 && tryQty !== -1 && tryMat !== tryQty) {
        rawGrid = grid;
        headerRowIdx = r;
        headers = rowHdrs;
        colMat = tryMat;
        colQty = tryQty;
        matchedOnSheet = true;
        break;
      }
    }
    if (matchedOnSheet) break;
  }

  if (rawGrid.length < 2) {
    throw new Error('No FG stock rows found in the selected file.');
  }

  if (colMat === -1 || colQty === -1) {
    headers = (rawGrid[0] as unknown[]).map((h) => String(h || '').trim());
    colMat = findHeaderIndex(headers, matCandidates, 9999);
    colQty = resolveFgQtyCol(headers, rawGrid, 0, colMat);
  }

  const colDesc = findHeaderIndex(headers, descCandidates, 9999);
  const colPlant = findHeaderIndex(headers, plantCandidates, 9999);
  const colSloc = findHeaderIndex(headers, slocCandidates, 9999);
  const colBatch = findHeaderIndex(headers, batchCandidates, 9999);
  const colUom = findHeaderIndex(headers, uomCandidates, 9999);

  if (colMat === -1 || colQty === -1) {
    const previewHdrs = (
      headers.filter(Boolean).length > 0 ? headers.filter(Boolean) : firstSheetSampleHeaders
    ).slice(0, 8);
    const hdrHint =
      previewHdrs.length > 0
        ? ` Found on "${firstSheetName}": [${previewHdrs.join(', ')}].`
        : '';
    throw new Error(
      `Required columns ("Material Code" and "FG Stock / Unrestricted / Qty") could not be detected.${hdrHint} Download the FG Stock Template to verify headers.`
    );
  }

  const allowedPlantSet = new Set(
    (options?.allowedPlants || [])
      .map((p) => normalizePlantCode(p))
      .filter(Boolean)
  );
  const allowedSlocSet = new Set(
    (options?.allowedSlocs || [])
      .map((s) => String(s || '').trim().toUpperCase())
      .filter(Boolean)
  );
  const autoConvertMtToBags = options?.autoConvertMtToBags !== false;

  // Preserve the file's actual modification timestamp (SAP export generation time) if valid
  const safeFileMs =
    typeof file.lastModified === 'number' &&
    file.lastModified > 946684800000 &&
    file.lastModified <= Date.now() + 60000
      ? file.lastModified
      : Date.now();
  const fileTimestampIso = new Date(safeFileMs).toISOString();

  const agg = new Map<string, FgStockItem>();
  let totalRowsRead = 0;
  let skippedOtherPlantCount = 0;
  let skippedOtherSlocCount = 0;
  let uomConvertedCount = 0;
  const detectedPlantsSet = new Set<string>();
  const detectedSlocsSet = new Set<string>();

  for (let r = headerRowIdx + 1; r < rawGrid.length; r++) {
    const line = rawGrid[r] as unknown[];
    if (!line || line.length === 0) continue;
    const matCode = cleanImportTokenCell(line[colMat]);
    if (!matCode) continue;
    const matUpCheck = matCode.toUpperCase();
    if (
      matUpCheck === '*' ||
      matUpCheck === 'TOTAL' ||
      matUpCheck === 'GRAND TOTAL' ||
      matUpCheck === 'RESULT' ||
      matUpCheck === 'OVERALL RESULT' ||
      matUpCheck.startsWith('TOTAL ')
    ) {
      continue;
    }

    totalRowsRead += 1;
    const plantRaw = colPlant >= 0 ? normalizePlantCode(cleanImportTokenCell(line[colPlant])) : '';
    const slocRaw = colSloc >= 0 ? cleanImportTokenCell(line[colSloc]).toUpperCase() : '';
    const batchRaw = colBatch >= 0 ? cleanImportTokenCell(line[colBatch]).toUpperCase() : '';
    const effectiveSloc = slocRaw || batchRaw;

    if (plantRaw) detectedPlantsSet.add(plantRaw);
    if (slocRaw) detectedSlocsSet.add(slocRaw);

    if (allowedPlantSet.size > 0 && plantRaw && !allowedPlantSet.has(plantRaw)) {
      skippedOtherPlantCount += 1;
      continue;
    }
    if (allowedSlocSet.size > 0 && effectiveSloc && !allowedSlocSet.has(effectiveSloc)) {
      skippedOtherSlocCount += 1;
      continue;
    }

    const desc = (colDesc >= 0 ? String(line[colDesc] ?? '').trim() : '') || matCode;
    const qtyNum = Number(String(line[colQty] ?? '0').replace(/,/g, ''));
    let stockQty = Number.isNaN(qtyNum) ? 0 : Math.max(0, qtyNum);

    const rawUomUp = colUom >= 0 ? String(line[colUom] ?? '').trim().toUpperCase() : '';
    if (
      autoConvertMtToBags &&
      stockQty > 0 &&
      (rawUomUp === 'MT' || rawUomUp === 'TO' || rawUomUp === 'TON' || rawUomUp === 'TONS' || rawUomUp === 'QTL')
    ) {
      const wtInfo = parseUnitWeightKg(`${desc} ${matCode}`, 50);
      if (wtInfo.detected && wtInfo.kg > 0) {
        const factorKg = rawUomUp === 'QTL' ? 100 : 1000;
        stockQty = Math.max(0, Math.round((stockQty * factorKg) / wtInfo.kg));
        uomConvertedCount += 1;
      }
    }

    const locTag = [plantRaw, slocRaw || batchRaw].filter(Boolean).join('-');
    const key = normalizeSkuKey(matCode) || matCode.toUpperCase();
    const prev = agg.get(key);
    if (!prev) {
      agg.set(key, {
        id: `fg_imp_${r}_${Math.random().toString(36).slice(2, 6)}`,
        materialCode: matCode,
        productDescription: desc,
        stockQty,
        batchOrLocation: locTag || undefined,
        updatedAt: fileTimestampIso,
      });
    } else {
      prev.stockQty += stockQty;
      if (!prev.productDescription && desc) prev.productDescription = desc;
      if (locTag && prev.batchOrLocation && !prev.batchOrLocation.includes(locTag)) {
        prev.batchOrLocation = `${prev.batchOrLocation}, ${locTag}`;
      } else if (locTag && !prev.batchOrLocation) {
        prev.batchOrLocation = locTag;
      }
    }
  }

  const items = Array.from(agg.values());
  if (items.length === 0) {
    if (
      allowedPlantSet.size > 0 &&
      skippedOtherPlantCount > 0 &&
      skippedOtherPlantCount >= totalRowsRead
    ) {
      throw new Error(
        `Wrong Plant Safety Guard: FG file me sirf Plant [${Array.from(detectedPlantsSet).join(', ')}] mila — Allowed Plants [${Array.from(allowedPlantSet).join(', ')}] se match nahi hua.`
      );
    }
    if (
      allowedSlocSet.size > 0 &&
      skippedOtherSlocCount > 0 &&
      skippedOtherSlocCount + skippedOtherPlantCount >= totalRowsRead
    ) {
      throw new Error(
        `SLoc Filter Guard: FG file me Allowed SLocs [${Array.from(allowedSlocSet).join(', ')}] ka koi stock row nahi mila (Detected SLoc: ${Array.from(detectedSlocsSet).join(', ') || 'None'}).`
      );
    }
    throw new Error('No valid FG Stock records found after the header row.');
  }

  return {
    items,
    fileName: file.name,
    fileTimestampIso,
    totalRowsRead,
    skippedOtherPlantCount,
    skippedOtherSlocCount,
    uomConvertedCount,
    detectedPlants: Array.from(detectedPlantsSet),
    detectedSlocs: Array.from(detectedSlocsSet),
  };
}

function addFgStockSheet(wb: ExcelJS.Workbook, items: FgStockItem[]) {
  const ws = wb.addWorksheet('FG_Stock_Master');
  const hdr = ws.addRow([
    'Material Code',
    'Product Description',
    'Current FG Stock',
    'Godown / Location',
  ]);
  hdr.eachCell((cell) => {
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });

  let total = 0;
  items.forEach((item) => {
    total += Number(item.stockQty) || 0;
    const row = ws.addRow([
      item.materialCode,
      item.productDescription,
      item.stockQty,
      item.batchOrLocation || 'FG-MAIN',
    ]);
    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
      if (colNum === 3) {
        cell.numFmt = '0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });
  });

  if (items.length > 0) {
    const sumRowIdx = items.length + 2;
    const sumRow = ws.getRow(sumRowIdx);
    sumRow.getCell(2).value = 'TOTAL FG STOCK';
    sumRow.getCell(3).value = {
      formula: `SUM(C2:C${sumRowIdx - 1})`,
      result: total,
    };
    sumRow.getCell(3).numFmt = '0';
    for (let c = 1; c <= 4; c++) {
      const cell = sumRow.getCell(c);
      cell.fill = solidFill('FFF1F5F9');
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
    }
  }

  applySheetLayoutAndPrint(ws, 'route_planner', 0, 18);
}

export async function downloadFgStockTemplate(
  cleanedData: CleanedOrderRow[],
  fgStock: FgStockItem[]
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  const rows =
    fgStock.length > 0 ? fgStock : buildSampleFgStockFromPending(cleanedData, 'full');
  addFgStockSheet(wb, rows);
  await triggerWorkbookDownload(wb, 'FG_Stock_Template.xlsx');
}

function addRouteOverviewSheet(wb: ExcelJS.Workbook, overviews: RouteOverviewSummary[]) {
  const ws = wb.addWorksheet('Route_Summary');
  const hdr = ws.addRow([
    'SR',
    'Route',
    'Parties',
    'Order Lines',
    'Net Pending Qty',
    'FG Allocated Qty',
    'Shortage Qty',
    'Allocated Est. MT',
    'FG Coverage %',
  ]);
  hdr.eachCell((cell) => {
    cell.fill = solidFill('FF0284C7');
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });

  let sumPending = 0;
  let sumAlloc = 0;
  let sumShort = 0;
  let sumMt = 0;

  overviews.forEach((o, idx) => {
    sumPending += o.totalPendingQty;
    sumAlloc += o.allocatedQty;
    sumShort += o.shortageQty;
    sumMt += o.allocatedMt;
    const rIdx = idx + 2;
    const row = ws.addRow([
      idx + 1,
      o.route,
      o.partyCount,
      o.orderLineCount,
      o.totalPendingQty,
      o.allocatedQty,
      { formula: `MAX(0,E${rIdx}-F${rIdx})`, result: o.shortageQty },
      o.allocatedMt,
      { formula: `IF(E${rIdx}>0,ROUND(F${rIdx}/E${rIdx}*100,0),0)`, result: o.coveragePct },
    ]);
    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: colNum === 2 || colNum === 6,
        color: { argb: colNum === 7 && o.shortageQty > 0 ? 'FF9C0006' : 'FF0F172A' },
      };
      if (colNum === 7 && o.shortageQty > 0) cell.fill = CRIMSON_FILL;
      cell.border = THIN_BORDER;
      if (colNum === 1 || colNum === 2) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (colNum === 8) {
        cell.numFmt = '0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.numFmt = '0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });
  });

  if (overviews.length > 0) {
    const sumIdx = overviews.length + 2;
    const sRow = ws.getRow(sumIdx);
    sRow.getCell(4).value = 'GRAND TOTAL';
    sRow.getCell(5).value = { formula: `SUM(E2:E${sumIdx - 1})`, result: sumPending };
    sRow.getCell(6).value = { formula: `SUM(F2:F${sumIdx - 1})`, result: sumAlloc };
    sRow.getCell(7).value = { formula: `SUM(G2:G${sumIdx - 1})`, result: sumShort };
    sRow.getCell(8).value = {
      formula: `SUM(H2:H${sumIdx - 1})`,
      result: Math.round(sumMt * 1000) / 1000,
    };
    sRow.getCell(8).numFmt = '0.00';
    for (let c = 1; c <= 9; c++) {
      const cell = sRow.getCell(c);
      cell.fill = solidFill('FFE0F2FE');
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
      if (c >= 5 && c <= 7) cell.numFmt = '0';
    }
  }

  applySheetLayoutAndPrint(ws, 'route_planner', 0, 18);
}

function addRoutePlanSheet(
  wb: ExcelJS.Workbook,
  sheetName: string,
  routeLabel: string,
  plan: ComputeRoutePlanResult
) {
  const existingNames = new Set(wb.worksheets.map((s) => s.name.toLowerCase()));
  const baseName =
    sheetName.replace(/[\\/?*[\]:]/g, '_').trim().slice(0, 31) || 'Route_Plan';
  let safeSheetName = baseName;
  let dupIdx = 2;
  while (existingNames.has(safeSheetName.toLowerCase())) {
    const suffix = `_${dupIdx}`;
    safeSheetName = `${baseName.slice(0, 31 - suffix.length)}${suffix}`;
    dupIdx += 1;
  }
  const ws = wb.addWorksheet(safeSheetName);

  // Title metadata rows
  const titleRow = ws.getRow(1);
  titleRow.getCell(1).value = `ROUTE-WISE ORDER DEMAND PLAN (BASED ON CURRENT FG STOCK) — ROUTE: ${routeLabel}`;
  ws.mergeCells('A1:N1');
  titleRow.getCell(1).fill = solidFill('FF0284C7');
  titleRow.getCell(1).font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  titleRow.getCell(1).alignment = { horizontal: 'left', vertical: 'middle' };
  titleRow.height = 24;

  const summaryMeta = ws.getRow(2);
  summaryMeta.getCell(1).value = 'Route Demand Qty:';
  summaryMeta.getCell(2).value = plan.totalPendingQty;
  summaryMeta.getCell(4).value = 'FG Covered / Plan Qty:';
  summaryMeta.getCell(5).value = plan.totalAllocatedQty;
  summaryMeta.getCell(7).value = 'Shortage Qty:';
  summaryMeta.getCell(8).value = plan.totalShortageQty;
  summaryMeta.getCell(10).value = 'Coverage %:';
  summaryMeta.getCell(11).value = `${plan.coveragePct}%`;
  summaryMeta.getCell(13).value = 'Est. Weight:';
  summaryMeta.getCell(14).value = `${plan.totalAllocatedMt.toFixed(2)} MT`;
  for (let c = 1; c <= 14; c++) {
    const cell = summaryMeta.getCell(c);
    cell.fill = solidFill('FFF0F9FF');
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cell.border = THIN_BORDER;
  }

  // Order-wise Route Lines header
  const headers = [
    'Priority SR',
    'Include',
    'Route',
    'Sales Order',
    'AG No',
    'DR / POS Code',
    'Farmer / Party Name',
    'Material Code',
    'Product Description',
    'Net Pending Qty',
    'FG Avail Before',
    'Planned / Alloc Qty',
    'Shortage Qty',
    'Status / Est. MT',
  ];
  const hdrRow = ws.getRow(4);
  headers.forEach((h, idx) => {
    const cell = hdrRow.getCell(idx + 1);
    cell.value = h;
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = THIN_BORDER;
  });
  hdrRow.height = 26;

  const firstDataRow = 5;
  plan.lines.forEach((line, idx) => {
    const rIdx = firstDataRow + idx;
    const row = ws.getRow(rIdx);
    const statusTxt =
      line.stockStatus === 'FULL_STOCK'
        ? `FULL (${line.allocatedMt.toFixed(2)} MT)`
        : line.stockStatus === 'PARTIAL_STOCK'
        ? `PARTIAL (${line.allocatedMt.toFixed(2)} MT)`
        : line.stockStatus === 'NO_STOCK'
        ? 'OUT OF FG STOCK'
        : `NO FG MASTER (${line.allocatedMt.toFixed(2)} MT)`;

    const vals = [
      line.sr,
      line.included ? 'YES' : 'NO',
      line.route,
      line.salesOrder,
      line.agNo,
      line.posCode && line.posCode !== line.drCode ? `${line.drCode} (${line.posCode})` : line.drCode,
      line.partyName,
      line.materialCode,
      line.productDescription,
      line.netPendingQty,
      line.fgAvailableBeforeLine !== null ? line.fgAvailableBeforeLine : 'N/A',
      line.allocatedQty,
      { formula: `IF(B${rIdx}="YES",MAX(0,J${rIdx}-L${rIdx}),0)`, result: line.shortageQty },
      statusTxt,
    ];

    vals.forEach((v, cIdx) => {
      const cell = row.getCell(cIdx + 1);
      cell.value = v;
      cell.border = THIN_BORDER;
      let fillArgb = idx % 2 === 0 ? 'FFFFFFFF' : 'FFF8FAFC';
      let fontArgb = 'FF0F172A';
      if (!line.included) {
        fillArgb = 'FFF1F5F9';
        fontArgb = 'FF64748B';
      } else if (line.stockStatus === 'NO_STOCK') {
        fillArgb = 'FFFFC7CE';
        fontArgb = 'FF9C0006';
      } else if (line.stockStatus === 'PARTIAL_STOCK') {
        fillArgb = 'FFFFF2CC';
        fontArgb = 'FF78350F';
      } else if (line.stockStatus === 'FULL_STOCK' && cIdx >= 11) {
        fillArgb = 'FFDCFCE7';
        fontArgb = 'FF166534';
      }
      cell.fill = solidFill(fillArgb);
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: cIdx === 11 || cIdx === 12,
        color: { argb: fontArgb },
      };
      if (cIdx === 0 || cIdx === 1 || cIdx === 2 || cIdx === 4) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (cIdx >= 9 && cIdx <= 12) {
        if (typeof v === 'number' || (v && typeof v === 'object')) {
          cell.numFmt = '0';
        }
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    });
  });

  // Order totals row
  const hasLines = plan.lines.length > 0;
  const lastDataRow = firstDataRow + plan.lines.length - 1;
  const sumRowIdx = hasLines ? lastDataRow + 1 : firstDataRow;
  const sumRow = ws.getRow(sumRowIdx);
  sumRow.getCell(1).value = 'ROUTE TOTAL';
  ws.mergeCells(sumRowIdx, 1, sumRowIdx, 9);
  sumRow.getCell(1).alignment = { horizontal: 'right', vertical: 'middle' };
  sumRow.getCell(10).value = hasLines
    ? { formula: `SUM(J${firstDataRow}:J${lastDataRow})`, result: plan.totalPendingQty }
    : 0;
  sumRow.getCell(12).value = hasLines
    ? { formula: `SUM(L${firstDataRow}:L${lastDataRow})`, result: plan.totalAllocatedQty }
    : 0;
  sumRow.getCell(13).value = hasLines
    ? { formula: `SUM(M${firstDataRow}:M${lastDataRow})`, result: plan.totalShortageQty }
    : 0;
  sumRow.getCell(14).value = `${plan.totalAllocatedMt.toFixed(2)} MT`;

  for (let c = 1; c <= 14; c++) {
    const cell = sumRow.getCell(c);
    cell.fill = solidFill('FFE0F2FE');
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cell.border = THIN_BORDER;
    if (c === 10 || c === 12 || c === 13) {
      cell.numFmt = '0';
      cell.alignment = { horizontal: 'right', vertical: 'middle' };
    }
  }

  // Material-Wise FG Stock Summary Table below
  if (plan.materialSummaries.length > 0) {
    const matTitleRow = sumRowIdx + 2;
    ws.getRow(matTitleRow).getCell(1).value = `MATERIAL-WISE FG STOCK CHECK (${routeLabel})`;
    ws.mergeCells(matTitleRow, 1, matTitleRow, 9);
    ws.getRow(matTitleRow).getCell(1).fill = solidFill('FF0F766E');
    ws.getRow(matTitleRow).getCell(1).font = {
      name: 'Calibri',
      size: 11,
      bold: true,
      color: { argb: 'FFFFFFFF' },
    };

    const matHdrRow = matTitleRow + 1;
    const matHeaders = [
      'SR',
      'Material Code',
      'Product Description',
      'Pack Kg',
      'Route Demand',
      'Gross FG Stock',
      'Committed Archive',
      'FG Avail Start',
      'Route Allocated',
      'Shortage',
      'Ending FG Balance',
    ];
    matHeaders.forEach((h, idx) => {
      const cell = ws.getRow(matHdrRow).getCell(idx + 1);
      cell.value = h;
      cell.fill = NAVY_HEADER_FILL;
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.border = THIN_BORDER;
    });

    plan.materialSummaries.forEach((m: RouteMaterialSummary, idx: number) => {
      const r = matHdrRow + 1 + idx;
      const row = ws.getRow(r);
      const vals = [
        idx + 1,
        m.materialCode,
        m.productDescription,
        m.unitWeightKg,
        m.routeDemandQty,
        m.fgTotalStock !== null ? m.fgTotalStock : 'N/A',
        m.fgCommittedOther,
        m.fgAvailableStart !== null ? m.fgAvailableStart : 'N/A',
        m.allocatedQty,
        m.shortageQty,
        m.fgEndingBalance !== null ? m.fgEndingBalance : 'N/A',
      ];
      vals.forEach((v, cIdx) => {
        const cell = row.getCell(cIdx + 1);
        cell.value = v;
        cell.border = THIN_BORDER;
        const isShort = cIdx === 9 && m.shortageQty > 0;
        cell.fill = solidFill(isShort ? 'FFFFC7CE' : idx % 2 === 0 ? 'FFFFFFFF' : 'FFF8FAFC');
        cell.font = {
          name: 'Calibri',
          size: 10,
          bold: isShort || cIdx === 8,
          color: { argb: isShort ? 'FF9C0006' : 'FF0F172A' },
        };
        if (cIdx >= 3 && (typeof v === 'number')) {
          cell.numFmt = cIdx === 3 ? '0.00' : '0';
          cell.alignment = { horizontal: 'right', vertical: 'middle' };
        }
      });
    });
  }

  applySheetLayoutAndPrint(ws, 'route_planner', 0, 18, [4]);
}

export async function exportRouteWisePlanExcel(params: {
  mode: 'single' | 'all_routes_separate';
  selectedRoute: string;
  currentPlan: ComputeRoutePlanResult;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  fgStock: FgStockItem[];
  fgDeductionMode: FgDeductionMode;
  fgBaselineAt?: string;
  defaultBagWeightKg: number;
}): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();

  const now = new Date();
  const pad = (n: number) => String(n).padStart(2, '0');
  const stamp = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(
    now.getHours()
  )}${pad(now.getMinutes())}`;

  if (params.mode === 'single') {
    const label = params.selectedRoute || 'ALL';
    addRoutePlanSheet(wb, `Route_${label}`, label, params.currentPlan);
    if (params.fgStock.length > 0) {
      addFgStockSheet(wb, params.fgStock);
    }
    const safeRoute = label.replace(/[^a-zA-Z0-9_-]/g, '_');
    await triggerWorkbookDownload(wb, `Route_Plan_${safeRoute}_${stamp}.xlsx`);
    return;
  }

  // Multi-Sheet Separate Route File: Route_Summary + FG_Stock_Master + One Dedicated Sheet per Route!
  const overviews = computeAllRoutesOverview({
    cleanedData: params.cleanedData,
    archive: params.archive,
    fgStock: params.fgStock,
    fgDeductionMode: params.fgDeductionMode,
    fgBaselineAt: params.fgBaselineAt,
    defaultBagWeightKg: params.defaultBagWeightKg,
  });
  addRouteOverviewSheet(wb, overviews);
  if (params.fgStock.length > 0) {
    addFgStockSheet(wb, params.fgStock);
  }

  for (const ov of overviews) {
    const rtPlan = computeRoutePlanAllocation({
      cleanedData: params.cleanedData,
      archive: params.archive,
      fgStock: params.fgStock,
      selectedRoute: ov.route,
      fgDeductionMode: params.fgDeductionMode,
      fgBaselineAt: params.fgBaselineAt,
      defaultBagWeightKg: params.defaultBagWeightKg,
    });
    addRoutePlanSheet(wb, `Route_${ov.route}`, ov.route, rtPlan);
  }

  await triggerWorkbookDownload(wb, `All_Routes_FG_Demand_Plan_${stamp}.xlsx`);
}

// Keep unused amber reference cleanly documented if future sheet needs it
export const _EXCEL_AMBER_FILL = AMBER_FILL;

/* =========================================================
   MANUAL DEMAND EXCEL UPLOAD & PARSER
   (Supports missing DR Code / Ship-to Party Name AND
    maps 2 code-less columns before TOTAL -> FG500014)
   ========================================================= */

function looksLikeMaterialCodeToken(raw: string): boolean {
  const s = (raw || '').trim().toUpperCase();
  if (!s) return false;
  if (/^(NA|N\/A|NONE|NULL|-+|#+|CUSTOM|CUSTOM\s*FEED|FEED|SPL|EXTRA|OTHER|TOTAL)$/i.test(s)) {
    return false;
  }
  // Pure numeric 4+ digits (e.g. 500014, 43001234) or alphanumeric SKU starting with letters+digits (FG500014, MAT-101, SKU01)
  if (/^\d{4,18}$/.test(s)) return true;
  if (/^(FG|MAT|SKU|PRD|CF|FD)[-_]?\d{2,}[A-Z0-9_-]*$/i.test(s)) return true;
  if (/^[A-Z]{1,4}[-_]?\d{4,}[A-Z0-9_-]*$/i.test(s)) return true;
  return false;
}

function splitCombinedProductHeader(raw: string): { code: string; desc: string } {
  const s = (raw || '').trim();
  if (!s) return { code: '', desc: '' };
  const m = s.match(/^([A-Z0-9_-]{4,18})\s*[-:/|]\s*(.+)$/i);
  if (m && looksLikeMaterialCodeToken(m[1])) {
    return { code: m[1].trim().toUpperCase(), desc: m[2].trim() };
  }
  const mParen = s.match(/^(.+?)\s*\(([A-Z0-9_-]{4,18})\)$/i);
  if (mParen && looksLikeMaterialCodeToken(mParen[2])) {
    return { code: mParen[2].trim().toUpperCase(), desc: mParen[1].trim() };
  }
  if (looksLikeMaterialCodeToken(s)) {
    return { code: s.toUpperCase(), desc: '' };
  }
  return { code: '', desc: s };
}

function extractRouteHintFromText(text: string): string {
  const s = (text || '').trim();
  if (!s) return '';
  const m = s.match(/\broute(?:\s*no\.?)?\s*[:\-]?\s*([A-Z0-9-]+)\b/i);
  if (m && m[1]) {
    const val = m[1].trim().toUpperCase();
    return /^\d+$/.test(val) ? `R-${val}` : val;
  }
  const rShort = s.match(/\b(R[-\s]?\d{1,3})\b/i);
  if (rShort && rShort[1]) {
    return rShort[1].toUpperCase().replace(/\s+/g, '');
  }
  return '';
}

function extractVehicleHintFromGrid(rawGrid: unknown[][], fileName: string, sheetName: string): string {
  for (let r = 0; r < Math.min(8, rawGrid.length); r++) {
    const row = rawGrid[r] || [];
    for (let c = 0; c < Math.min(12, row.length); c++) {
      const txt = String(row[c] ?? '').trim();
      const up = txt.toUpperCase();
      if (/^(VEHICLE|GAADI|TRUCK)(\s*NO\.?)?:?$/i.test(txt) && c + 1 < row.length) {
        const nextVal = String(row[c + 1] ?? '').trim().toUpperCase();
        if (nextVal && nextVal.length >= 3) return nextVal;
      }
      const inlineVeh = up.match(/(?:VEHICLE|GAADI|TRUCK)\s*(?:NO\.?)?\s*[:\-]\s*([A-Z0-9-]{3,20})/i);
      if (inlineVeh && inlineVeh[1]) return inlineVeh[1].trim().toUpperCase();
    }
  }
  const plateMatch = `${sheetName} ${fileName}`.toUpperCase().match(/\b([A-Z]{2}\d{1,2}[A-Z]{1,3}\d{3,4})\b/);
  return plateMatch ? plateMatch[1] : '';
}

function parseNumericQtyCell(val: unknown): number {
  if (typeof val === 'number') {
    return Number.isFinite(val) && val > 0 ? val : 0;
  }
  const s = String(val ?? '').replace(/,/g, '').trim();
  if (!s || /^[-#]+$/.test(s)) return 0;
  const n = Number(s);
  return Number.isFinite(n) && n > 0 ? n : 0;
}

function isSummaryOrTotalRowLabel(label: string): boolean {
  const s = (label || '').trim().toUpperCase();
  if (!s) return false;
  return (
    s === 'TOTAL' ||
    s === 'GRAND TOTAL' ||
    s === 'SUB TOTAL' ||
    s === 'SUBTOTAL' ||
    s === 'NET TOTAL' ||
    s === 'SUM' ||
    s.startsWith('TOTAL ') ||
    s.startsWith('GRAND TOTAL')
  );
}

function matchProductDescByText(
  rawDesc: string,
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[]
): { materialCode: string; productDescription: string } | null {
  const target = (rawDesc || '').trim().toUpperCase();
  if (!target || target.length < 3) return null;
  for (const row of cleanedData) {
    const d = (row.productDescription || '').trim().toUpperCase();
    const c = (row.productCode || '').trim();
    if (c && d && (d === target || d.includes(target) || target.includes(d))) {
      return { materialCode: c, productDescription: row.productDescription.trim() };
    }
  }
  for (let i = archive.length - 1; i >= 0; i--) {
    const rec = archive[i];
    const d = (rec.productDescription || '').trim().toUpperCase();
    const c = (rec.materialCode || '').trim();
    if (c && d && (d === target || d.includes(target) || target.includes(d))) {
      return { materialCode: c, productDescription: rec.productDescription.trim() };
    }
  }
  return null;
}

export async function parseManualDemandExcelFile(
  file: File,
  cleanedData: CleanedOrderRow[] = [],
  archive: ArchiveRecord[] = []
): Promise<ManualExcelWorkbookParseResult> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array' });
  if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
    throw new Error('Selected Excel file has no worksheets.');
  }

  const fg500014Lookup = lookupProductDescription('FG500014', cleanedData, archive);
  const canonicalFg500014Desc = fg500014Lookup.productDescription || 'CUSTOM FEED (FG500014)';

  const sheets: Record<string, ManualExcelSheetParseResult> = {};
  const validSheetNames: string[] = [];

  for (const sheetName of workbook.SheetNames) {
    const ws = workbook.Sheets[sheetName];
    if (!ws) continue;
    const rawGrid = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
    if (rawGrid.length < 2) continue;

    // Trim trailing completely empty rows
    let lastNonEmptyRow = -1;
    let maxColCount = 0;
    for (let r = 0; r < rawGrid.length; r++) {
      const line = (rawGrid[r] || []) as unknown[];
      if (line.some((cell) => String(cell ?? '').trim() !== '')) {
        lastNonEmptyRow = r;
        if (line.length > maxColCount) maxColCount = line.length;
      }
    }
    if (lastNonEmptyRow < 1 || maxColCount === 0) continue;

    // Extract top hints
    let topText = `${file.name} ${sheetName}`;
    for (let r = 0; r < Math.min(8, lastNonEmptyRow + 1); r++) {
      topText += ' ' + ((rawGrid[r] || []) as unknown[]).map((v) => String(v ?? '')).join(' ');
    }
    const detectedRoute =
      extractRouteHintFromText(sheetName) ||
      extractRouteHintFromText(topText) ||
      extractRouteHintFromText(file.name);
    const detectedVehicleNo = extractVehicleHintFromGrid(rawGrid, file.name, sheetName);

    // Find best Header Row in top 12 rows
    const headerKeywords = [
      'sr',
      's.no',
      'sl',
      'agency',
      'ag no',
      'ag',
      'route',
      'dr code',
      'sold-to',
      'party',
      'ship to',
      'farmer',
      'sales order',
      'order',
      'total',
      'material',
      'product',
      'qty',
      'quantity',
      'pos',
      'vehicle',
      'remark',
    ];

    let headerRowIdx = 0;
    let bestScore = -1;
    for (let r = 0; r < Math.min(12, lastNonEmptyRow); r++) {
      const cells = ((rawGrid[r] || []) as unknown[]).map((c) => String(c ?? '').trim());
      const nonEmpty = cells.filter(Boolean).length;
      if (nonEmpty < 2) continue;
      let score = nonEmpty;
      let nonNumericCount = 0;
      for (const cell of cells) {
        const low = cell.toLowerCase();
        if (!low) continue;
        if (Number.isNaN(Number(cell.replace(/,/g, '')))) {
          nonNumericCount += 1;
        }
        if (headerKeywords.some((kw) => low === kw || low.includes(kw))) {
          score += 6;
        }
      }
      if (nonNumericCount === 0) {
        // Purely numeric rows (e.g. "1, 81, 20, 10, 50") are data rows, never header rows
        score -= 25;
      } else {
        score += Math.min(nonNumericCount, 6) * 2;
      }
      // Bonus if row directly above holds >= 2 Material Codes and this row holds non-numeric descriptions
      if (r > 0 && nonNumericCount >= 2) {
        const aboveCells = ((rawGrid[r - 1] || []) as unknown[]).map((c) => String(c ?? '').trim());
        const codeHitsAbove = aboveCells.filter((ac) => looksLikeMaterialCodeToken(ac)).length;
        if (codeHitsAbove >= 2 && !cells.every((c) => !c || looksLikeMaterialCodeToken(c))) {
          score += 10;
        }
      }
      if (score > bestScore) {
        bestScore = score;
        headerRowIdx = r;
      }
    }

    const headerCells = Array.from({ length: maxColCount }, (_, c) =>
      String((rawGrid[headerRowIdx] as unknown[])?.[c] ?? '').trim()
    );

    // Check if an adjacent row above headerRowIdx holds Material Codes (e.g., MATERIAL CODE -> row)
    let codeRowIdx = -1;
    if (headerRowIdx > 0) {
      const aboveCells = Array.from({ length: maxColCount }, (_, c) =>
        String((rawGrid[headerRowIdx - 1] as unknown[])?.[c] ?? '').trim()
      );
      const codeHits = aboveCells.filter((v) => looksLikeMaterialCodeToken(v)).length;
      const hasMatMarker = aboveCells.some((v) => /material\s*code|product\s*code/i.test(v));
      if (codeHits >= 1 || hasMatMarker) {
        codeRowIdx = headerRowIdx - 1;
      }
    }

    // Check if header row itself has codes and row below has descriptions
    const headerCodeHits = headerCells.filter((v) => looksLikeMaterialCodeToken(v)).length;
    let descRowIdx = -1;
    if (codeRowIdx === -1 && headerCodeHits >= 2 && headerRowIdx + 1 <= lastNonEmptyRow) {
      const belowCells = Array.from({ length: maxColCount }, (_, c) =>
        String((rawGrid[headerRowIdx + 1] as unknown[])?.[c] ?? '').trim()
      );
      const belowNonNumText = belowCells.filter(
        (v) => v && Number.isNaN(Number(v.replace(/,/g, '')))
      ).length;
      if (belowNonNumText >= 2) {
        codeRowIdx = headerRowIdx;
        descRowIdx = headerRowIdx + 1;
      }
    }

    const effectiveHdrRow = descRowIdx !== -1 ? descRowIdx : headerRowIdx;
    const dataStartRow = effectiveHdrRow + 1;
    const effHeaders = Array.from({ length: maxColCount }, (_, c) =>
      String((rawGrid[effectiveHdrRow] as unknown[])?.[c] ?? '').trim()
    );
    const codeRowCells =
      codeRowIdx !== -1
        ? Array.from({ length: maxColCount }, (_, c) =>
            String((rawGrid[codeRowIdx] as unknown[])?.[c] ?? '').trim()
          )
        : [];

    // Identify fixed metadata columns (check both effHeaders and vertically-merged codeRowCells)
    const findOptCol = (patterns: RegExp[]): number => {
      for (const pat of patterns) {
        const idx = effHeaders.findIndex((h, cIdx) => {
          const val = h || codeRowCells[cIdx] || '';
          return Boolean(val) && pat.test(val);
        });
        if (idx !== -1) return idx;
      }
      return -1;
    };

    const colSr = findOptCol([/^(sr|sr\.?\s*no|s\.?\s*no|sl\.?\s*no|#)$/i]);
    const colVeh = findOptCol([/^(vehicle|gaadi|truck)(\s*no\.?)?$/i, /vehicle\s*no/i, /gaadi/i]);
    const colRoute = findOptCol([/^route(\s*code|\s*no\.?)?$/i, /^rt$/i]);
    const colAg = findOptCol([
      /^(ag|ag\.?\s*no|agency|agency\s*no|agency\s*code|agent|dealer(\s*code)?|dlr(\s*no)?|mcc(\s*code)?|society(\s*code)?|cent(er|re)(\s*code)?|code)$/i,
      /\bagency\b/i,
    ]);
    const colDr = findOptCol([
      /^(dr|dr\.?\s*code|sold[\s-]*to\s*party|sold[\s-]*to|customer\s*code|dr\s*\/\s*pos)$/i,
    ]);
    const colSo = findOptCol([/^(sales\s*order|so|so\s*no|order\s*no|sales\s*document)$/i]);
    const colParty = findOptCol([
      /^(ship[\s-]*to\s*party(\s*name)?|sold[\s-]*to\s*party\s*name|farmer\s*\/?\s*party\s*name|party\s*name|dealer\s*name|customer\s*name|shop\s*name|farmer\s*name|society\s*name|cent(er|re)\s*name|name)$/i,
    ]);
    const colPos = findOptCol([/^(pos|pos\s*code|pos\s*id|pos\s*no)$/i]);
    const colPlant = findOptCol([/^(plant|plant\s*code|werks|plnt|delivering\s*plant|supply\s*plant)$/i]);
    const colRemark = findOptCol([/^(remark|remarks|so\s*alert.*|alert|note|notes|status)$/i]);

    // Check for Row-Wise format (explicit Product/Material Code col + Qty col)
    const colMatRowWise = findOptCol([/^(material\s*code|product\s*code|material|sku|item\s*code)$/i]);
    const colDescRowWise = findOptCol([/^(product\s*description|material\s*description|description|item\s*name)$/i]);
    const colQtyRowWise = findOptCol([/^(qty|quantity|bags|open\s*qty|open\s*quantity|demand\s*qty|order\s*qty)$/i]);

    // Find TOTAL column (scan right-to-left)
    let totalColIdx = -1;
    for (let c = maxColCount - 1; c >= 0; c--) {
      const h = effHeaders[c] || '';
      const ch = codeRowCells[c] || '';
      if (
        /^(grand\s*)?total(\s*(qty|bags|pcs|units?|wt|mt))?$/i.test(h) ||
        /^net\s*total$/i.test(h) ||
        /^total$/i.test(ch)
      ) {
        totalColIdx = c;
        break;
      }
    }
    if (totalColIdx === -1) {
      for (let c = maxColCount - 1; c >= 0; c--) {
        if (/\btotal\b/i.test(effHeaders[c] || '') || /\btotal\b/i.test(codeRowCells[c] || '')) {
          totalColIdx = c;
          break;
        }
      }
    }

    const fixedColSet = new Set<number>(
      [colSr, colVeh, colRoute, colAg, colDr, colSo, colParty, colPos, colPlant, colRemark].filter(
        (c) => c >= 0
      )
    );

    const warnings: string[] = [];
    const hasDrCodeCol = colDr !== -1;
    const hasPartyNameCol = colParty !== -1;
    if (!hasDrCodeCol) {
      warnings.push('Is Excel mein DR Code column nahi hai — blank / optional rakh kar plan hoga.');
    }
    if (!hasPartyNameCol) {
      warnings.push('Is Excel mein Ship-to / Party Name column nahi hai — AG No / Row label se plan hoga.');
    }

    // Decide Matrix vs Row-Wise
    const isRowWise =
      colMatRowWise !== -1 &&
      colQtyRowWise !== -1 &&
      (totalColIdx === -1 || totalColIdx <= colQtyRowWise);

    const productColumns: ManualExcelProductCol[] = [];
    const parsedRows: ManualExcelParsedRow[] = [];
    const customFeedColLetters: string[] = [];

    if (isRowWise) {
      // ROW-WISE FORMAT PARSER
      const prodColMap = new Map<string, ManualExcelProductCol>();
      const rowBucket = new Map<string, ManualExcelParsedRow>();
      let mappedBlankToFg500014 = false;

      for (let r = dataStartRow; r <= lastNonEmptyRow; r++) {
        const line = (rawGrid[r] || []) as unknown[];
        const qty = parseNumericQtyCell(line[colQtyRowWise]);
        if (qty <= 0) continue;

        const srVal = colSr >= 0 ? String(line[colSr] ?? '').trim() : String(parsedRows.length + 1);
        if (isSummaryOrTotalRowLabel(srVal)) continue;

        let drVal = colDr >= 0 ? cleanImportTokenCell(line[colDr]).toUpperCase() : '';
        let agVal = colAg >= 0 ? extractAgency(String(line[colAg] ?? ''), '') : '';
        let partyVal = colParty >= 0 ? cleanImportTokenCell(line[colParty]) : '';
        let routeVal = colRoute >= 0 ? cleanImportTokenCell(line[colRoute]) : detectedRoute;
        const soVal = colSo >= 0 ? cleanImportTokenCell(line[colSo]).toUpperCase() : '';
        const vehVal = colVeh >= 0 ? cleanImportTokenCell(line[colVeh]).toUpperCase() : detectedVehicleNo;
        const posVal = colPos >= 0 ? cleanImportTokenCell(line[colPos]).toUpperCase() : '';
        const plantVal = colPlant >= 0 ? normalizePlantCode(cleanImportTokenCell(line[colPlant])) : '';
        const remVal = colRemark >= 0 ? String(line[colRemark] ?? '').trim() : '';

        if (
          isSummaryOrTotalRowLabel(partyVal) ||
          isSummaryOrTotalRowLabel(agVal) ||
          isSummaryOrTotalRowLabel(drVal)
        ) {
          continue;
        }

        let matCode = cleanImportTokenCell(line[colMatRowWise]).toUpperCase();
        let matDesc = colDescRowWise >= 0 ? String(line[colDescRowWise] ?? '').trim() : '';
        const isCustomFg = !matCode || !looksLikeMaterialCodeToken(matCode);
        if (isCustomFg) {
          matCode = 'FG500014';
          matDesc = matDesc || canonicalFg500014Desc;
          mappedBlankToFg500014 = true;
        } else {
          const lk = lookupProductDescription(matCode, cleanedData, archive);
          matCode = lk.canonicalCode || matCode;
          matDesc = matDesc || lk.productDescription || matCode;
        }

        let autoMatched = false;
        const pMeta = lookupPartyMeta(drVal, agVal, cleanedData, archive);
        if (pMeta) {
          if (!drVal && pMeta.drCode) {
            drVal = pMeta.drCode;
            autoMatched = true;
          }
          if (!partyVal && pMeta.partyName) {
            partyVal = pMeta.partyName;
            autoMatched = true;
          }
          if (!routeVal && pMeta.route) routeVal = pMeta.route;
          if (!agVal && pMeta.agNo) agVal = pMeta.agNo;
        }

        const pKey = `${matCode.toUpperCase()}||${matDesc.toUpperCase()}`;
        if (!prodColMap.has(pKey)) {
          prodColMap.set(pKey, {
            colIndex: colMatRowWise,
            colLetter: colIndexToLetter(colMatRowWise + 1),
            materialCode: matCode,
            productDescription: matDesc,
            rawHeader: matDesc,
            mappedToCustomFeedFg500014: isCustomFg,
            totalQty: 0,
          });
        }
        prodColMap.get(pKey)!.totalQty += qty;

        const rKey = agVal || drVal || partyVal || soVal || `ROW_${r + 1}`;
        let rowObj = rowBucket.get(rKey);
        if (!rowObj) {
          rowObj = {
            id: `mex_${sheetName}_${r + 1}`,
            rowNumber: r + 1,
            sr: srVal || String(parsedRows.length + 1),
            vehicleNo: vehVal,
            route: routeVal,
            agNo: agVal,
            drCode: drVal,
            salesOrder: soVal,
            partyName: partyVal,
            posCode: posVal,
            plantCode: plantVal || undefined,
            remark: remVal,
            quantities: {},
            rowTotal: 0,
            fileTotalColVal: null,
            included: true,
            autoMatchedFromPending: autoMatched,
          };
          rowBucket.set(rKey, rowObj);
          parsedRows.push(rowObj);
        }
        rowObj.quantities[pKey] = (rowObj.quantities[pKey] || 0) + qty;
        rowObj.rowTotal += qty;
      }

      productColumns.push(...Array.from(prodColMap.values()));
      if (mappedBlankToFg500014) {
        customFeedColLetters.push(colIndexToLetter(colMatRowWise + 1));
        warnings.push('Blank Material Code rows mapped to Custom Feed FG500014.');
      }
    } else {
      // MATRIX FORMAT PARSER
      // Determine upper bound of product columns (strictly before TOTAL col if present)
      const rightBound = totalColIdx !== -1 ? totalColIdx : maxColCount;
      const preTotalTwoCols = new Set<number>();
      if (totalColIdx !== -1) {
        if (totalColIdx - 2 >= 0 && !fixedColSet.has(totalColIdx - 2)) {
          preTotalTwoCols.add(totalColIdx - 2);
        }
        if (totalColIdx - 1 >= 0 && !fixedColSet.has(totalColIdx - 1)) {
          preTotalTwoCols.add(totalColIdx - 1);
        }
      }

      // Track first column where product columns start so any metadata column on left isn't mistaken
      const maxFixedLeftCol =
        fixedColSet.size > 0
          ? Math.max(
              ...Array.from(fixedColSet).filter((c) => totalColIdx === -1 || c < totalColIdx - 2),
              -1
            )
          : -1;

      interface InternalColInfo {
        colIndex: number;
        colLetter: string;
        materialCode: string;
        productDescription: string;
        rawHeader: string;
        mappedToCustomFeedFg500014: boolean;
        prodKey: string;
        hasAnyQty: boolean;
      }

      const candidateCols: InternalColInfo[] = [];

      for (let c = 0; c < rightBound; c++) {
        if (fixedColSet.has(c)) continue;
        // Skip columns strictly left of known party/agency/SR columns if blank
        const rawHdr = effHeaders[c] || '';
        const rawCodeCell = codeRowCells[c] || '';

        // Compute total qty in data rows for this column
        let colDataSum = 0;
        for (let r = dataStartRow; r <= lastNonEmptyRow; r++) {
          const line = (rawGrid[r] || []) as unknown[];
          const lblCheck =
            (colParty >= 0 ? String(line[colParty] ?? '') : '') ||
            (colAg >= 0 ? String(line[colAg] ?? '') : '') ||
            (colSr >= 0 ? String(line[colSr] ?? '') : '');
          if (isSummaryOrTotalRowLabel(lblCheck)) continue;
          colDataSum += parseNumericQtyCell(line[c]);
        }

        const isPreTotalSlot = preTotalTwoCols.has(c);

        // If column is left of fixed columns (e.g. blank margin column A) with no header & no qty, skip
        if (c < maxFixedLeftCol && !rawHdr && !rawCodeCell && colDataSum === 0) continue;

        // Parse code & description
        let matCode = cleanImportTokenCell(rawCodeCell).toUpperCase();
        let matDesc = rawHdr;

        if (!matCode && rawHdr) {
          const split = splitCombinedProductHeader(rawHdr);
          if (split.code) {
            matCode = split.code;
            matDesc = split.desc || rawHdr;
          }
        }

        // Check if this is one of the 2 columns before TOTAL without a product code!
        const hasValidCode = looksLikeMaterialCodeToken(matCode);

        if (isPreTotalSlot && !hasValidCode) {
          // Skip ONLY if completely empty header AND zero quantity across all rows
          if (!rawHdr && !rawCodeCell && colDataSum <= 0) {
            continue;
          }
          // Map to Custom Feed FG500014!
          const colLetter = colIndexToLetter(c + 1);
          customFeedColLetters.push(colLetter);
          const customDesc = canonicalFg500014Desc;
          const prodKey = `FG500014||${customDesc.toUpperCase()}`;
          candidateCols.push({
            colIndex: c,
            colLetter,
            materialCode: 'FG500014',
            productDescription: customDesc,
            rawHeader: rawHdr || rawCodeCell || `(Blank Col ${colLetter})`,
            mappedToCustomFeedFg500014: true,
            prodKey,
            hasAnyQty: colDataSum > 0,
          });
          continue;
        }

        // Skip non-product trailing/blank columns that have no header, no code, and no qty
        if (!rawHdr && !rawCodeCell && colDataSum <= 0) {
          continue;
        }

        // Regular product column: enrich missing description or missing code from Pending Orders / Archive
        if (hasValidCode) {
          const lk = lookupProductDescription(matCode, cleanedData, archive);
          matCode = lk.canonicalCode || matCode;
          if (!matDesc || matDesc === matCode) {
            matDesc = lk.productDescription || matCode;
          }
        } else if (matDesc) {
          const rev = matchProductDescByText(matDesc, cleanedData, archive);
          if (rev) {
            matCode = rev.materialCode;
            matDesc = matDesc || rev.productDescription;
          } else if (/custom\s*feed|fg\s*500014/i.test(matDesc)) {
            matCode = 'FG500014';
          } else {
            // Fallback clean SKU key when column only has product description (never overwrite non-pre-total columns unless custom)
            matCode =
              matDesc
                .toUpperCase()
                .replace(/[^A-Z0-9]+/g, '_')
                .replace(/^_+|_+$/g, '')
                .slice(0, 18) || `SKU_${colIndexToLetter(c + 1)}`;
          }
        } else {
          // Blank header column elsewhere with numeric qty -> treat gracefully
          matCode = `FG500014`;
          matDesc = canonicalFg500014Desc;
        }

        const prodKey = `${matCode.toUpperCase()}||${(matDesc || matCode).toUpperCase()}`;
        candidateCols.push({
          colIndex: c,
          colLetter: colIndexToLetter(c + 1),
          materialCode: matCode,
          productDescription: matDesc || matCode,
          rawHeader: rawHdr || rawCodeCell || colIndexToLetter(c + 1),
          mappedToCustomFeedFg500014: matCode.toUpperCase() === 'FG500014',
          prodKey,
          hasAnyQty: colDataSum > 0,
        });
      }

      if (customFeedColLetters.length > 0) {
        warnings.push(
          `Total column (${colIndexToLetter(totalColIdx + 1)}) se pehle column ${customFeedColLetters.join(
            ' & '
          )} mein product code nahi tha — unhe Custom Feed FG500014 mein map kar diya gaya hai.`
        );
      }

      // Build productColumns list (keep all pre-Total FG500014 cols with qty or header, and normal cols with header/qty)
      const activeCols = candidateCols.filter((col) => col.hasAnyQty || col.rawHeader);
      for (const col of activeCols) {
        let colSum = 0;
        for (let r = dataStartRow; r <= lastNonEmptyRow; r++) {
          const line = (rawGrid[r] || []) as unknown[];
          const lblCheck =
            (colParty >= 0 ? String(line[colParty] ?? '') : '') ||
            (colAg >= 0 ? String(line[colAg] ?? '') : '') ||
            (colSr >= 0 ? String(line[colSr] ?? '') : '');
          if (isSummaryOrTotalRowLabel(lblCheck)) continue;
          colSum += parseNumericQtyCell(line[col.colIndex]);
        }
        productColumns.push({
          colIndex: col.colIndex,
          colLetter: col.colLetter,
          materialCode: col.materialCode,
          productDescription: col.productDescription,
          rawHeader: col.rawHeader,
          mappedToCustomFeedFg500014: col.mappedToCustomFeedFg500014,
          totalQty: colSum,
        });
      }

      // Parse Data Rows
      for (let r = dataStartRow; r <= lastNonEmptyRow; r++) {
        const line = (rawGrid[r] || []) as unknown[];
        const srVal = colSr >= 0 ? String(line[colSr] ?? '').trim() : '';
        let drVal = colDr >= 0 ? cleanImportTokenCell(line[colDr]).toUpperCase() : '';
        let agVal = colAg >= 0 ? extractAgency(String(line[colAg] ?? ''), '') : '';
        let partyVal = colParty >= 0 ? cleanImportTokenCell(line[colParty]) : '';
        let routeVal = colRoute >= 0 ? cleanImportTokenCell(line[colRoute]) : detectedRoute;
        const soVal = colSo >= 0 ? cleanImportTokenCell(line[colSo]).toUpperCase() : '';
        const vehVal = colVeh >= 0 ? cleanImportTokenCell(line[colVeh]).toUpperCase() : detectedVehicleNo;
        const posVal = colPos >= 0 ? cleanImportTokenCell(line[colPos]).toUpperCase() : '';
        const plantVal = colPlant >= 0 ? normalizePlantCode(cleanImportTokenCell(line[colPlant])) : '';
        const remVal = colRemark >= 0 ? String(line[colRemark] ?? '').trim() : '';

        if (
          isSummaryOrTotalRowLabel(srVal) ||
          isSummaryOrTotalRowLabel(partyVal) ||
          isSummaryOrTotalRowLabel(agVal) ||
          isSummaryOrTotalRowLabel(drVal) ||
          isSummaryOrTotalRowLabel(routeVal)
        ) {
          continue;
        }

        // Also skip bottom Total row even if "Total" was written in any left column before product cols
        let foundTotalInLeftCells = false;
        for (let lc = 0; lc <= Math.max(0, maxFixedLeftCol + 1); lc++) {
          if (isSummaryOrTotalRowLabel(String(line[lc] ?? ''))) {
            foundTotalInLeftCells = true;
            break;
          }
        }
        if (foundTotalInLeftCells) continue;

        const quantities: Record<string, number> = {};
        let rowTotal = 0;
        for (const col of activeCols) {
          const q = parseNumericQtyCell(line[col.colIndex]);
          if (q > 0) {
            quantities[col.prodKey] = (quantities[col.prodKey] || 0) + q;
            rowTotal += q;
          }
        }

        const fileTotalColVal =
          totalColIdx !== -1 ? parseNumericQtyCell(line[totalColIdx]) : null;

        // Skip rows with zero quantity across all product columns
        if (rowTotal <= 0) continue;

        // If row has zero fixed identifiers at all (probably a summary row at bottom without label!), skip
        const hasAnyRowMeta = Boolean(srVal || agVal || drVal || partyVal || soVal || posVal);
        if (!hasAnyRowMeta && parsedRows.length > 0 && rowTotal >= parsedRows.reduce((s, p) => s + p.rowTotal, 0) * 0.85) {
          continue;
        }

        // Optional enrichment from Pending Orders if AG / DR matches (never required!)
        let autoMatched = false;
        const pMeta = lookupPartyMeta(drVal, agVal, cleanedData, archive);
        if (pMeta) {
          if (!drVal && pMeta.drCode) {
            drVal = pMeta.drCode;
            autoMatched = true;
          }
          if (!partyVal && pMeta.partyName) {
            partyVal = pMeta.partyName;
            autoMatched = true;
          }
          if (!routeVal && pMeta.route) routeVal = pMeta.route;
          if (!agVal && pMeta.agNo) agVal = pMeta.agNo;
        }

        parsedRows.push({
          id: `mex_${sheetName}_${r + 1}`,
          rowNumber: r + 1,
          sr: srVal || String(parsedRows.length + 1),
          vehicleNo: vehVal,
          route: routeVal,
          agNo: agVal,
          drCode: drVal,
          salesOrder: soVal,
          partyName: partyVal,
          posCode: posVal,
          plantCode: plantVal || undefined,
          remark: remVal,
          quantities,
          rowTotal,
          fileTotalColVal,
          included: true,
          autoMatchedFromPending: autoMatched,
        });
      }
    }

    if (parsedRows.length === 0) continue;

    validSheetNames.push(sheetName);
    sheets[sheetName] = {
      sheetName,
      format: isRowWise ? 'row_wise' : 'matrix',
      detectedVehicleNo,
      detectedRoute,
      hasDrCodeCol,
      hasPartyNameCol,
      hasTotalCol: totalColIdx !== -1,
      totalColLetter: totalColIdx !== -1 ? colIndexToLetter(totalColIdx + 1) : '',
      customFeedColLetters,
      productColumns,
      rows: parsedRows,
      warnings,
    };
  }

  if (validSheetNames.length === 0) {
    throw new Error(
      'Uploaded Excel mein koi valid demand rows nahi mili. Check karein ki quantity > 0 rows sheet mein maujood hain.'
    );
  }

  return {
    fileName: file.name,
    sheetNames: validSheetNames,
    sheets,
    defaultSheetName: validSheetNames[0],
  };
}

export async function downloadManualExcelSampleTemplate(): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  const ws = wb.addWorksheet('Route_5_Manual_Demand');

  ws.getCell('A1').value = 'Demand of Route No 5 (Sample Manual Format — No DR Code / No Ship-to Party Name)';
  ws.mergeCells('A1:H1');
  ws.getCell('A1').font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };

  // Row 2: Material Codes (Notice cols E & F before Total G have NO product code -> auto-mapped to FG500014)
  ws.getRow(2).values = ['', '', '4300101', '4300102', '', '', ''];
  // Row 3: Column Headers
  ws.getRow(3).values = ['SR', 'AG No', 'GOLD 50KG', 'PELLET 50KG', 'Custom Feed', '', 'TOTAL'];
  ws.getRow(4).values = [1, '81', 40, 20, 15, 0, { formula: 'SUM(C4:F4)', result: 75 }];
  ws.getRow(5).values = [2, '14', 25, 30, 0, 10, { formula: 'SUM(C5:F5)', result: 65 }];
  ws.getRow(6).values = [3, '205', 50, 0, 12, 8, { formula: 'SUM(C6:F6)', result: 70 }];
  ws.getRow(7).values = ['TOTAL', '', 115, 50, 27, 18, 210];

  for (let r = 2; r <= 7; r++) {
    ws.getRow(r).eachCell({ includeEmpty: true }, (cell) => {
      cell.border = THIN_BORDER;
      if (r === 2 || r === 3) {
        cell.fill = solidFill(r === 2 ? 'FFE2E8F0' : 'FF1F4E78');
        cell.font = {
          name: 'Calibri',
          size: 10,
          bold: true,
          color: { argb: r === 3 ? 'FFFFFFFF' : 'FF0F172A' },
        };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (r === 7) {
        cell.fill = solidFill('FFF1F5F9');
        cell.font = { name: 'Calibri', size: 10, bold: true };
      }
    });
  }
  applySheetLayoutAndPrint(ws, 'demand_view', 0, 20, [3]);
  await triggerWorkbookDownload(wb, 'Sample_Manual_Route_Demand_No_DR_FG500014.xlsx');
}

/* =========================================================
   PARTIAL / REDUCED MATERIALS & DAILY DISPATCH REGISTER EXPORTS
   ========================================================= */

function addPartialMaterialsSheet(
  wb: ExcelJS.Workbook,
  rows: PartialMaterialRow[],
  summaries: PartialMaterialSummary[]
) {
  const ws = wb.addWorksheet('Partial_Reduced_Materials');
  const headers = [
    'SR',
    'Colour Code',
    'Demand ID',
    'Date Time',
    'Vehicle No',
    'Route',
    'AG No',
    'DR Code',
    'Sales Order',
    'Party Name',
    'Material Code',
    'Product Description',
    'Original Pending Qty',
    'Planned Qty',
    'Reduced / Short Qty',
    'Short %',
    'Reason',
    'Status',
  ];
  const hdrRow = ws.addRow(headers);
  hdrRow.eachCell((cell) => {
    cell.fill = solidFill('FFD97706');
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });

  rows.forEach((r) => {
    const row = ws.addRow([
      r.sr,
      r.colorCode,
      r.demandId,
      formatDisplayDateTime(r.dateTime),
      r.vehicleNo,
      r.route,
      r.agNo,
      r.drCode,
      r.salesOrder,
      r.partyName,
      r.materialCode,
      r.productDescription,
      r.originalPendingQty,
      r.plannedQty,
      r.reducedQty,
      r.shortagePct,
      r.reason,
      r.status,
    ]);
    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: colNum === 15,
        color: { argb: colNum === 15 ? 'FF9C0006' : 'FF0F172A' },
      };
      if (colNum === 15) cell.fill = CRIMSON_FILL;
      cell.border = THIN_BORDER;
      if (colNum >= 13 && colNum <= 16) {
        cell.numFmt = '0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });
  });

  if (summaries.length > 0) {
    const gapIdx = rows.length + 4;
    const sumHdr = ws.getRow(gapIdx);
    sumHdr.getCell(1).value = 'MATERIAL-WISE REDUCED SUMMARY';
    ws.mergeCells(gapIdx, 1, gapIdx, 6);
    sumHdr.getCell(1).fill = NAVY_HEADER_FILL;
    sumHdr.getCell(1).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };

    const colHdr = ws.getRow(gapIdx + 1);
    ['Material Code', 'Product Description', 'Affected Lines', 'Original Qty', 'Planned Qty', 'Total Reduced Qty'].forEach(
      (h, idx) => {
        const c = colHdr.getCell(idx + 1);
        c.value = h;
        c.fill = solidFill('FFE2E8F0');
        c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
        c.border = THIN_BORDER;
      }
    );

    summaries.forEach((s, idx) => {
      const rr = ws.getRow(gapIdx + 2 + idx);
      [s.materialCode, s.productDescription, s.affectedLines, s.totalOriginalQty, s.totalPlannedQty, s.totalReducedQty].forEach(
        (v, cIdx) => {
          const cell = rr.getCell(cIdx + 1);
          cell.value = v;
          cell.border = THIN_BORDER;
          cell.font = { name: 'Calibri', size: 10, bold: cIdx === 5, color: { argb: cIdx === 5 ? 'FF9C0006' : 'FF0F172A' } };
          if (cIdx >= 2) cell.numFmt = '0';
        }
      );
    });
  }

  applySheetLayoutAndPrint(ws, 'partial_materials', 5, 19);
}

export async function exportPartialMaterialsExcel(
  rows: PartialMaterialRow[],
  summaries: PartialMaterialSummary[]
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  addPartialMaterialsSheet(wb, rows, summaries);
  const stamp = localDateIso();
  await triggerWorkbookDownload(wb, `Partial_Reduced_Materials_${stamp}.xlsx`);
}

function addDispatchRegisterSummarySheet(
  wb: ExcelJS.Workbook,
  register: DispatchRegisterResult
) {
  const ws = wb.addWorksheet('Dispatch_Reg_Summary');

  // KPI Header Block
  const title = ws.getRow(1);
  ws.mergeCells('A1:J1');
  title.getCell(1).value = 'DAILY DISPATCH REGISTER — EXECUTIVE DASHBOARD & ROUTE / DISTRIBUTION SUMMARY';
  title.getCell(1).fill = solidFill('FF0D9488');
  title.getCell(1).font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  title.height = 26;

  const kpiHdr = ws.getRow(3);
  [
    'Total Order Qty',
    'Dispatched / Planned Qty',
    'Pending Balance Qty',
    'Fill Rate %',
    'Dispatched MT',
    'Pending MT',
    'Active Vehicles',
    'Avg TAT (Days)',
  ].forEach((h, i) => {
    const c = kpiHdr.getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
    c.alignment = { horizontal: 'center', vertical: 'middle' };
  });

  const kpiVal = ws.getRow(4);
  [
    register.totalOrderQty,
    register.totalDispatchedQty,
    register.totalPendingQty,
    `${register.overallDispatchPct}%`,
    register.totalDispatchedMt,
    register.totalPendingMt,
    register.totalVehicles,
    register.avgTatDays !== null ? register.avgTatDays : '-',
  ].forEach((v, i) => {
    const c = kpiVal.getCell(i + 1);
    c.value = v;
    c.fill = solidFill('FFF0FDFA');
    c.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
    c.border = THIN_BORDER;
    c.alignment = { horizontal: 'center', vertical: 'middle' };
  });

  const renderGroupTable = (
    startRow: number,
    sectionTitle: string,
    rows: DispatchRegisterSummaryRow[]
  ): number => {
    const sec = ws.getRow(startRow);
    ws.mergeCells(startRow, 1, startRow, 11);
    sec.getCell(1).value = sectionTitle;
    sec.getCell(1).fill = NAVY_HEADER_FILL;
    sec.getCell(1).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };

    const hdr = ws.getRow(startRow + 1);
    [
      'Route',
      'Distribution Channel',
      'Order Lines',
      'Demands',
      'Vehicles',
      'Total Order Qty',
      'Dispatched Qty',
      'Pending Qty',
      'Dispatched MT',
      'Dispatch %',
      'Avg TAT (Days)',
    ].forEach((h, idx) => {
      const c = hdr.getCell(idx + 1);
      c.value = h;
      c.fill = solidFill('FFE2E8F0');
      c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      c.border = THIN_BORDER;
      c.alignment = { horizontal: 'center', vertical: 'middle' };
    });

    rows.forEach((r, idx) => {
      const rr = ws.getRow(startRow + 2 + idx);
      [
        r.route,
        r.distributionLabel,
        r.orderLineCount,
        r.demandCount,
        r.vehicleCount,
        r.totalOrderQty,
        r.dispatchedQty,
        r.pendingQty,
        r.dispatchedMt,
        `${r.dispatchPct}%`,
        r.avgTatDays !== null ? r.avgTatDays : '-',
      ].forEach((v, cIdx) => {
        const cell = rr.getCell(cIdx + 1);
        cell.value = v;
        cell.border = THIN_BORDER;
        cell.font = {
          name: 'Calibri',
          size: 10,
          bold: cIdx === 0 || cIdx === 6 || cIdx === 7,
          color: { argb: cIdx === 7 && r.pendingQty > 0 ? 'FF9C0006' : 'FF0F172A' },
        };
        if (cIdx >= 2 && cIdx <= 7) cell.numFmt = '0';
        if (cIdx === 8) cell.numFmt = '0.00';
      });
    });

    return startRow + 3 + rows.length;
  };

  let nextRow = renderGroupTable(6, '1. ROUTE-WISE DISPATCH VS PENDING SUMMARY', register.routeSummary);
  nextRow = renderGroupTable(
    nextRow + 1,
    '2. DISTRIBUTION / CHANNEL-WISE DISPATCH VS PENDING SUMMARY',
    register.distributionSummary
  );
  renderGroupTable(
    nextRow + 1,
    '3. ROUTE x DISTRIBUTION BREAKDOWN',
    register.routeDistributionSummary
  );

  applySheetLayoutAndPrint(ws, 'dispatch_register', 0, 19);
}

function addDispatchRegisterDetailsSheet(
  wb: ExcelJS.Workbook,
  details: DispatchRegisterDetailRow[]
) {
  const ws = wb.addWorksheet('Dispatch_Reg_Details');
  const headers = [
    'SR',
    'Status',
    'Route',
    'Distribution Channel',
    'Actual Order Date',
    'Dispatch / Plan Date',
    'TAT / Age (Days)',
    'Vehicle No',
    'Colour Code',
    'Demand ID',
    'SAP OBD',
    'DR Code',
    'AG No',
    'Sales Order',
    'Party Name',
    'Material Code',
    'Product Description',
    'Order Qty',
    'Dispatched Qty',
    'Pending Qty',
  ];
  const hdrRow = ws.addRow(headers);
  hdrRow.eachCell((cell) => {
    cell.fill = solidFill('FF0D9488');
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });

  details.forEach((d) => {
    const row = ws.addRow([
      d.sr,
      d.registerStatus,
      d.route,
      d.distributionLabel,
      d.orderDate || '-',
      d.dispatchDate || '-',
      d.tatDays !== null ? d.tatDays : '-',
      d.vehicleNo,
      d.colorCode,
      d.demandId,
      d.sapObdNo,
      d.drCode,
      d.agNo,
      d.salesOrder,
      d.partyName,
      d.materialCode,
      d.productDescription,
      d.orderQty,
      d.dispatchedQty,
      d.pendingQty,
    ]);
    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: colNum === 2 || colNum === 19 || colNum === 20,
        color: {
          argb:
            colNum === 2 && d.registerStatus === 'PENDING'
              ? 'FF9C0006'
              : colNum === 2 && d.registerStatus === 'DISPATCHED'
              ? 'FF166534'
              : 'FF0F172A',
        },
      };
      if (d.registerStatus === 'PENDING' && colNum === 20) {
        cell.fill = AMBER_FILL;
      }
      cell.border = THIN_BORDER;
      if (colNum >= 18 && colNum <= 20) {
        cell.numFmt = '0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });
  });

  applySheetLayoutAndPrint(ws, 'dispatch_register', 8, 18);
}

export async function exportDispatchRegisterExcel(
  register: DispatchRegisterResult,
  filteredDetails?: DispatchRegisterDetailRow[]
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  addDispatchRegisterSummarySheet(wb, register);
  addDispatchRegisterDetailsSheet(wb, filteredDetails || register.details);
  const stamp = localDateIso();
  await triggerWorkbookDownload(wb, `Daily_Dispatch_Register_${stamp}.xlsx`);
}

function normalizeSapHeaderToken(raw: string): string {
  return String(raw || '')
    .trim()
    .toLowerCase()
    .replace(/[._/\-()]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function isExcludedSapOrderQtyHeader(normHeader: string): boolean {
  if (!normHeader) return true;
  // Never pick Order / Ordered / Required / Target / Open / Pending / Planned / Weight / Value columns as Delivery/Billed Qty
  return (
    normHeader.includes('order qty') ||
    normHeader.includes('order quantity') ||
    normHeader.includes('ordered qty') ||
    normHeader.includes('ordered quantity') ||
    normHeader.includes('ord qty') ||
    normHeader.includes('ord quantity') ||
    normHeader.includes('sales order qty') ||
    normHeader.includes('sales order quantity') ||
    normHeader.includes('sales qty') ||
    normHeader.includes('sales quantity') ||
    normHeader.includes('so qty') ||
    normHeader.includes('so quantity') ||
    normHeader.includes('cumulative') ||
    normHeader.includes('cum qty') ||
    normHeader.includes('cumul') ||
    normHeader.includes('target qty') ||
    normHeader.includes('target quantity') ||
    normHeader.includes('open qty') ||
    normHeader.includes('open quantity') ||
    normHeader.includes('open delivery') ||
    normHeader.includes('open deliv') ||
    normHeader.includes('open dlv') ||
    normHeader.includes('remaining') ||
    normHeader.includes('pending') ||
    normHeader.includes('planned qty') ||
    normHeader.includes('planned quantity') ||
    normHeader.includes('plan qty') ||
    normHeader.includes('demand qty') ||
    normHeader.includes('alloc qty') ||
    normHeader.includes('allocated qty') ||
    normHeader.includes('scheduled qty') ||
    normHeader.includes('scheduled quantity') ||
    normHeader.includes('req qty') ||
    normHeader.includes('req quantity') ||
    normHeader.includes('req dlv') ||
    normHeader.includes('req deliv') ||
    normHeader.includes('req delivery') ||
    normHeader.includes('requested qty') ||
    normHeader.includes('requested quantity') ||
    normHeader.includes('required qty') ||
    normHeader.includes('required quantity') ||
    normHeader.includes('required dlv') ||
    normHeader.includes('required deliv') ||
    normHeader.includes('required delivery') ||
    normHeader.includes('original qty') ||
    normHeader.includes('original quantity') ||
    normHeader.includes('confirmed qty') ||
    normHeader.includes('confirmed quantity') ||
    normHeader.includes('weight') ||
    normHeader.includes('volume') ||
    normHeader.includes('unit') ||
    normHeader.includes('uom') ||
    normHeader.includes('amount') ||
    normHeader.includes('value') ||
    normHeader.includes('rate') ||
    normHeader.includes('price') ||
    normHeader.includes('freight') ||
    normHeader.includes('tax') ||
    normHeader.includes('gst') ||
    normHeader.includes('posnr') ||
    normHeader === 'item' ||
    normHeader === 'item no' ||
    normHeader === 'kwmeng' ||
    normHeader === 'zmeng' ||
    normHeader === 'bmeng' ||
    normHeader === 'brgew' ||
    normHeader === 'ntgew'
  );
}

function findSapBillingQtyHeaderIndex(headers: string[]): number {
  const norms = headers.map(normalizeSapHeaderToken);

  // Strict SAP hierarchy: Actual Billing / GI / Actual Delivery comes FIRST so an un-adjusted 100 Delivery/Order col
  // never overrides an 80 Billed / Actual GI / Picked column!
  const exactPreferred = [
    'billed quantity',
    'billed qty',
    'billing quantity',
    'billing qty',
    'invoiced quantity',
    'invoiced qty',
    'invoice quantity',
    'invoice qty',
    'fkimg',
    'actual gi qty',
    'actual gi quantity',
    'act gi qty',
    'total goods mvt qty',
    'goods movement qty',
    'goods issue qty',
    'gi quantity',
    'gi qty',
    'actual delivery qty',
    'actual delivery quantity',
    'act delivery qty',
    'act deliv qty',
    'act dlv qty',
    'picked quantity',
    'picked qty',
    'picking qty',
    'pikmg',
    'dispatch qty',
    'dispatch quantity',
    'dispatched qty',
    'dispatched quantity',
    'despatch qty',
    'despatch quantity',
    'despatched qty',
    'despatched quantity',
    'issued qty',
    'issued quantity',
    'delivery quantity',
    'delivery qty',
    'deliv quantity',
    'deliv qty',
    'dlv qty',
    'dlv quantity',
    'lfimg',
    'lgmng',
    'kcmeng',
  ];

  for (const cand of exactPreferred) {
    const idx = norms.indexOf(cand);
    if (idx !== -1 && !isExcludedSapOrderQtyHeader(norms[idx])) return idx;
  }

  // Tier 2: Substring match in the same strict priority order
  const partialPreferred = [
    'billed qty',
    'billed quantity',
    'billing qty',
    'billing quantity',
    'invoiced qty',
    'invoiced quantity',
    'invoice qty',
    'fkimg',
    'actual gi',
    'act gi',
    'goods mvt',
    'goods movement',
    'goods issue',
    'actual delivery',
    'act deliv',
    'picked qty',
    'picked quantity',
    'picking qty',
    'dispatch qty',
    'dispatched qty',
    'despatch qty',
    'despatched qty',
    'delivery qty',
    'delivery quantity',
    'deliv qty',
    'deliv quantity',
    'dlv qty',
    'lfimg',
    'lgmng',
  ];

  for (const cand of partialPreferred) {
    const idx = norms.findIndex(
      (h) => h.includes(cand) && !isExcludedSapOrderQtyHeader(h)
    );
    if (idx !== -1) return idx;
  }

  // Tier 3: Generic "quantity" / "qty" / "bags" / "wt" ONLY if NOT an Order/Target/Open/Pending/Value column
  for (const cand of ['quantity', 'qty', 'bags', 'despatch', 'dispatch', 'billed', 'invoiced']) {
    const idx = norms.findIndex(
      (h) => (h === cand || h.includes(cand)) && !isExcludedSapOrderQtyHeader(h)
    );
    if (idx !== -1) return idx;
  }

  // Tier 4: Net weight / weight MT fallback (if no bag/qty col exists)
  const wtIdx = norms.findIndex(
    (h) =>
      (h.includes('net wt') || h.includes('net weight') || h.includes('desp wt') || h.includes('dispatch wt') || h.includes('mt')) &&
      !h.includes('amount') &&
      !h.includes('value') &&
      !h.includes('rate')
  );
  if (wtIdx !== -1) return wtIdx;

  // Last fallback: any column with qty/quantity
  return findHeaderIndex(headers, ['Quantity', 'Qty', 'Bags'], 9999);
}

function parseSapNumericCell(val: unknown): number {
  if (typeof val === 'number') {
    return Number.isFinite(val) ? val : 0;
  }
  const raw = String(val ?? '').trim();
  if (!raw) return 0;
  // Handle SAP trailing minus sign (e.g. "180-") or comma separators
  const trailingMinus = raw.endsWith('-');
  const cleaned = raw.replace(/,/g, '').replace(/-$/, '').trim();
  const n = Number(cleaned);
  if (!Number.isFinite(n)) return 0;
  return trailingMinus ? -n : n;
}

function isSapSubtotalOrJunkRow(
  obdNo: string,
  salesOrder: string,
  materialCode: string,
  rawRow?: unknown[]
): boolean {
  const joined = `${obdNo} ${salesOrder} ${materialCode}`.trim().toUpperCase();
  if (!joined && !rawRow?.some((c) => String(c ?? '').trim())) return true;
  if (
    obdNo.startsWith('*') ||
    salesOrder.startsWith('*') ||
    obdNo === 'TOTAL' ||
    obdNo === 'SUBTOTAL' ||
    obdNo === 'SUM' ||
    obdNo === 'RESULT' ||
    obdNo === 'OVERALL RESULT' ||
    obdNo === 'DELIVERY' ||
    salesOrder === 'SALES ORDER' ||
    salesOrder === 'SALES DOCUMENT' ||
    salesOrder === 'REFERENCE DOCUMENT' ||
    salesOrder === 'TOTAL' ||
    salesOrder === 'SUBTOTAL' ||
    materialCode === 'TOTAL' ||
    materialCode === 'SUBTOTAL'
  ) {
    return true;
  }
  if (rawRow) {
    for (const c of rawRow) {
      const s = String(c ?? '').trim().toUpperCase();
      if (s.startsWith('Σ') || s === 'OVERALL RESULT' || s === 'GRAND TOTAL' || s === 'SUBTOTAL') {
        return true;
      }
    }
  }
  return false;
}

export interface SapBillingColumnOverrides {
  billingObd?: string;
  billingSo?: string;
  billingDr?: string;
  billingParty?: string;
  billingMat?: string;
  billingQty?: string;
  billingVeh?: string;
  billingDate?: string;
  billingRoute?: string;
  billingAg?: string;
  billingPos?: string;
  billingPlant?: string;
}

export async function parseSapBillingReportFile(
  file: File,
  opts?: {
    overrides?: SapBillingColumnOverrides;
    defaultBagWeightKg?: number;
    autoConvertMtToBags?: boolean;
  }
): Promise<{
  lines: SapBillingExcelLine[];
  fileName: string;
  detectedQtyColIndex: number;
  detectedQtyHeader: string;
  detectedSoHeader: string;
  detectedObdHeader: string;
  detectedMatHeader: string;
  detectedDrHeader: string;
  detectedVehHeader: string;
  detectedPartyHeader: string;
  detectedDateHeader: string;
  detectedRouteHeader: string;
  detectedAgHeader: string;
  detectedPosHeader: string;
  detectedPlantHeader: string;
  detectedHeaders: string[];
  qtyColumnOptions: Array<{ colIndex: number; header: string; sampleTotal: number }>;
}> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
  if (workbook.SheetNames.length === 0) {
    throw new Error('Selected SAP file has no worksheets.');
  }

  const savedProfile = loadSapColumnMapping();
  const customMap: SapBillingColumnOverrides = {
    billingObd: opts?.overrides?.billingObd ?? savedProfile.billingObd,
    billingSo: opts?.overrides?.billingSo ?? savedProfile.billingSo,
    billingDr: opts?.overrides?.billingDr ?? savedProfile.billingDr,
    billingParty: opts?.overrides?.billingParty ?? savedProfile.billingParty,
    billingMat: opts?.overrides?.billingMat ?? savedProfile.billingMat,
    billingQty: opts?.overrides?.billingQty ?? savedProfile.billingQty,
    billingVeh: opts?.overrides?.billingVeh ?? savedProfile.billingVeh,
    billingDate: opts?.overrides?.billingDate ?? savedProfile.billingDate,
    billingRoute: opts?.overrides?.billingRoute ?? savedProfile.billingRoute,
    billingAg: opts?.overrides?.billingAg ?? savedProfile.billingAg,
    billingPos: opts?.overrides?.billingPos ?? savedProfile.billingPos,
    billingPlant: opts?.overrides?.billingPlant ?? savedProfile.billingPlant,
  };

  const scoreBillingHeaderRow = (rowHdrs: string[]): number => {
    const nonEmpty = rowHdrs.filter(Boolean).length;
    if (nonEmpty < 2) return 0;
    let score = 0;
    const mappedNames = Object.values(customMap)
      .map((v) => normalizeExcelHeaderText(v || ''))
      .filter(Boolean);
    for (const m of mappedNames) {
      if (rowHdrs.some((h) => h === m || (m.length >= 3 && h.includes(m)))) score += 4;
    }
    if (
      rowHdrs.some((h) =>
        [
          'delivery',
          'obd',
          'outbound delivery',
          'delivery document',
          'sap obd',
          'obd no',
          'billing doc',
          'billing no',
          'bill no',
          'bill doc',
          'invoice',
          'inv no',
          'inv. no',
          'dispatch doc',
          'despatch doc',
          'dispatch no',
          'despatch no',
          'challan',
          'lr no',
          'do no',
          'waybill',
          'slip no',
          'voucher no',
          'vbeln',
        ].some((k) => h === k || (k.length >= 4 && h.includes(k)))
      )
    ) {
      score += 3;
    }
    if (
      rowHdrs.some((h) =>
        [
          'sales order',
          'sales doc',
          'sale order',
          'reference doc',
          'ref. doc',
          'preceding doc',
          'originating doc',
          'order ref',
          'so ref',
          'so no',
          'order no',
          'vgbel',
        ].some((k) => h === k || h.includes(k))
      )
    ) {
      score += 2;
    }
    if (
      rowHdrs.some((h) =>
        ['sold-to', 'sold to', 'ship-to', 'dr code', 'party', 'customer', 'dealer', 'consignee', 'buyer', 'kunag', 'kunnr'].some(
          (k) => h.includes(k)
        )
      )
    ) {
      score += 2;
    }
    if (
      rowHdrs.some((h) =>
        ['material', 'matnr', 'product', 'sku', 'item code', 'grade', 'variety', 'brand', 'fg code'].some((k) =>
          h.includes(k)
        )
      )
    ) {
      score += 2;
    }
    if (
      rowHdrs.some((h) =>
        ['qty', 'quantity', 'bags', 'billed', 'despatch', 'dispatch', 'invoiced', 'actual gi', 'lfimg', 'fkimg', 'net wt', 'weight'].some(
          (k) => h.includes(k)
        )
      )
    ) {
      score += 2;
    }
    if (
      rowHdrs.some((h) =>
        ['vehicle', 'vechicle', 'truck', 'lorry', 'gaadi', 'reg no', 'transport'].some((k) => h.includes(k))
      )
    ) {
      score += 2;
    }
    return score;
  };

  let rawGrid: unknown[][] = [];
  let headerRowIdx = 0;
  let bestScore = -1;
  for (const sName of workbook.SheetNames.slice(0, 10)) {
    const sh = workbook.Sheets[sName];
    if (!sh) continue;
    const grid = XLSX.utils.sheet_to_json<unknown[]>(sh, { header: 1, defval: '' });
    if (grid.length < 2) continue;
    for (let i = 0; i < Math.min(35, grid.length); i++) {
      const rowHdrs = (grid[i] as unknown[]).map((c) => normalizeExcelHeaderText(String(c || '')));
      const sc = scoreBillingHeaderRow(rowHdrs);
      if (sc > bestScore) {
        bestScore = sc;
        rawGrid = grid;
        headerRowIdx = i;
      }
    }
  }
  if (rawGrid.length === 0) {
    const firstSheet = workbook.SheetNames[0];
    rawGrid = XLSX.utils.sheet_to_json<unknown[]>(workbook.Sheets[firstSheet], { header: 1, defval: '' });
  }
  if (rawGrid.length < 2) {
    throw new Error('No SAP OBD / Dispatch Register rows found in the uploaded file.');
  }

  const headers = (rawGrid[headerRowIdx] as unknown[]).map((h) => String(h || '').trim());
  const resolveWithOverride = (
    overrideName: string | undefined,
    candidates: string[],
    excludeInFuzzyRe?: RegExp
  ): number => {
    const cleanedOverride = (overrideName || '').trim();
    if (cleanedOverride) {
      const idx = findHeaderIndex(headers, [cleanedOverride], 9999);
      if (idx !== -1) return idx;
    }
    if (!excludeInFuzzyRe) {
      return findHeaderIndex(headers, candidates, 9999);
    }
    const normalizedHeaders = headers.map((h) => normalizeExcelHeaderText(h));
    const compactHeaders = headers.map((h) => normalizeCompactHeaderText(h));
    for (const cand of candidates) {
      const cNorm = normalizeExcelHeaderText(cand);
      const idx = normalizedHeaders.indexOf(cNorm);
      if (idx !== -1) return idx;
    }
    for (const cand of candidates) {
      const cCompact = normalizeCompactHeaderText(cand);
      if (!cCompact) continue;
      const idx = compactHeaders.indexOf(cCompact);
      if (idx !== -1) return idx;
    }
    for (const cand of candidates) {
      const cNorm = normalizeExcelHeaderText(cand);
      if (cNorm.length < 3) continue;
      const idx = normalizedHeaders.findIndex(
        (h) => h.includes(cNorm) && !excludeInFuzzyRe.test(h)
      );
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const DOC_COL_EXCLUDE_RE = /\b(date|dt|time|block|blk|item|pos|qty|quantity|bags|wt|weight|amt|amount|value|rate|type|status|stat|priority|mode)\b/i;

  let colObd = resolveWithOverride(
    customMap.billingObd,
    [
      'Delivery',
      'Outbound Delivery',
      'Delivery Document',
      'Deliv.',
      'SAP OBD',
      'OBD No',
      'OBD Number',
      'OBD #',
      'OBD',
      'VBELN',
      'Billing Document',
      'Billing Doc',
      'Billing No',
      'Billing Number',
      'Bill Document',
      'Bill Doc',
      'Bill No',
      'Bill Number',
      'Bill #',
      'Bill',
      'Invoice Document',
      'Invoice No',
      'Invoice Number',
      'Inv. No',
      'Inv No',
      'Inv #',
      'Invoice #',
      'Tax Invoice',
      'Dispatch Doc',
      'Despatch Doc',
      'Dispatch No',
      'Despatch No',
      'Desp. No',
      'Desp No',
      'Dispatch ID',
      'Challan No',
      'Challan #',
      'Challan',
      'LR No',
      'L.R. No',
      'DO No',
      'D.O. No',
      'Waybill No',
      'Gate Pass No',
      'Slip No',
      'Voucher No',
      'Doc No',
      'Document No',
      'Doc. No',
    ],
    DOC_COL_EXCLUDE_RE
  );
  const colSo = resolveWithOverride(
    customMap.billingSo,
    [
      'Sales Order',
      'Sales Document',
      'Sale Order',
      'Sales Ord',
      'Reference Document',
      'Ref. Document',
      'Ref. Doc.',
      'Ref.Doc.',
      'Preceding Doc.',
      'Preceding Document',
      'Originating Doc',
      'Order Ref',
      'Ord Ref',
      'SO Ref',
      'SD Document',
      'VGBEL',
      'SO No',
      'SO Number',
      'S.O. No',
      'SO#',
      'SO #',
      'SO',
      'Order No',
      'Order Number',
      'Ord. No',
      'Ord No',
      'Order #',
      'PO No',
      'Customer PO',
    ],
    DOC_COL_EXCLUDE_RE
  );
  const colDr = resolveWithOverride(
    customMap.billingDr,
    [
      'Sold-to Party',
      'Sold-to',
      'Sold To Party',
      'Sold To',
      'Ship-to Party',
      'Ship-to',
      'DR Code',
      'DR No',
      'DR',
      'Dealer Code',
      'Party Code',
      'Cust Code',
      'Customer Code',
      'Customer ID',
      'Customer No',
      'Account Code',
      'Customer',
      'KUNAG',
      'KUNNR',
    ],
    /\b(name|date|dt|material|mat|item|qty|wt|weight|amt|amount|plant|route|hsncode|hsn|pin|gst|pan)\b/i
  );
  let colMat = resolveWithOverride(customMap.billingMat, [
    'Material',
    'Material Number',
    'Material Code',
    'Mat. Code',
    'Mat Code',
    'Mat No',
    'MATNR',
    'FG Code',
    'FG Material',
    'Product Code',
    'Product ID',
    'Product',
    'Item Code',
    'SKU Code',
    'SKU',
    'Grade',
    'Variety',
  ]);
  const colDesc = findHeaderIndex(
    headers,
    [
      'Material Description',
      'Product Description',
      'Product Name',
      'Item Description',
      'Item Name',
      'Material Name',
      'Particulars',
      'Grade Name',
      'Description',
      'ARKTX',
    ],
    9999
  );
  const colItem = findHeaderIndex(
    headers,
    ['Item', 'Delivery Item', 'Deliv. Item', 'Billing Item', 'Pos.', 'POSNR', 'Item No'],
    9999
  );
  const colStatus = findHeaderIndex(
    headers,
    [
      'Billing Status',
      'Bill.St.',
      'Bill. Status',
      'FKSTK',
      'Total gds mvt stat.',
      'GM Status',
      'GM Sta',
      'Goods Mvt Status',
      'WBSTK',
      'Overall Status',
      'Deliv. Status',
      'Status',
    ],
    9999
  );
  let colQty = customMap.billingQty?.trim()
    ? findHeaderIndex(headers, [customMap.billingQty.trim()], 9999)
    : -1;
  if (colQty === -1) {
    colQty = findSapBillingQtyHeaderIndex(headers);
  }
  const colUom = findHeaderIndex(
    headers,
    ['Sales Unit', 'Base Unit', 'Unit of Measure', 'UoM', 'UOM', 'Unit', 'VRKME', 'MEINS'],
    9999
  );
  let colVeh = resolveWithOverride(customMap.billingVeh, [
    'Actual Vehicle No Out',
    'Actual Vehicle No',
    'Vehicle No Out',
    'Actual Veh No',
    'Vehicle No',
    'Vehicle Number',
    'Veh No',
    'Veh. No',
    'Vehicle',
    'Vechicle No',
    'Vechicle',
    'Vehical No',
    'Truck No',
    'Truck Number',
    'Truck',
    'Lorry No',
    'Lorry',
    'Gaadi No',
    'Gaadi',
    'Reg No',
    'Registration No',
    'Transport ID',
    'Trailer',
    'Means of Transport',
  ]);
  const colParty = resolveWithOverride(customMap.billingParty, [
    'Name of sold-to party',
    'Sold-to Party Name',
    'Sold-to Name',
    'Ship-to Party Name',
    'Ship-to Name',
    'Customer Name',
    'Party Name',
    'Dealer Name',
    'Buyer Name',
    'Consignee Name',
    'Consignee',
    'Buyer',
    'Party',
    'Name 1',
    'NAME1',
  ]);
  const colRoute = resolveWithOverride(customMap.billingRoute, [
    'Route',
    'ROUTE',
    'Despatch Route',
    'Dispatch Route',
    'Shipping Route',
    'Route Description',
    'Area',
    'Region',
    'Destination',
    'Transp. Zone',
  ]);
  const colDate = resolveWithOverride(customMap.billingDate, [
    'Actual GI Date',
    'Goods Issue Date',
    'Actual Goods Movement Date',
    'Billing Date',
    'Bill Date',
    'Invoice Date',
    'Inv. Date',
    'Inv Date',
    'Despatch Date',
    'Dispatch Date',
    'Desp Date',
    'Delivery Date',
    'Material Avail. Date',
    'Mat. Avail. Date',
    'Material Availability Date',
    'Challan Date',
    'Doc. Date',
    'Document Date',
    'Created On',
    'Date',
    'WADAT_IST',
    'FKDAT',
    'MBDAT',
    'ERDAT',
  ]);
  const colPlant = resolveWithOverride(
    customMap.billingPlant,
    ['Plant', 'Plant Code', 'Shipping Point', 'Delivering Plant', 'Dispatch Plant', 'Plnt', 'Depot', 'Depo', 'WERKS', 'VSTEL'],
    /\b(date|dt|qty|wt|amt|amount|party|name)\b/i
  );
  const colAg = resolveWithOverride(
    customMap.billingAg,
    ['Agency', 'Agency Code', 'Agency Name', 'AG No', 'AG Code', 'AG', 'Sales Group', 'VKGRP', 'Agent', 'Sub Dealer'],
    DOC_COL_EXCLUDE_RE
  );
  const colPos = resolveWithOverride(
    customMap.billingPos,
    ['POS Code', 'POS No', 'POS', 'PoS', 'Point of Sale', 'POS ID', 'Ship-to POS'],
    DOC_COL_EXCLUDE_RE
  );
  const colDist = findHeaderIndex(
    headers,
    ['Dist. Channel', 'Distribution Channel', 'Distr. Chan.', 'VTWEG', 'Channel'],
    9999
  );
  const colBillSalesman = findHeaderIndex(
    headers,
    ['Salesman', 'Sale Man', 'Sales Man', 'Sales Person', 'Salesperson', 'Sales Employee', 'Sales Rep', 'Field Officer', 'TSE', 'TSO', 'ASM'],
    9999
  );
  const colBillSalesManager = findHeaderIndex(
    headers,
    ['Sales Manager', 'Sale Manager', 'RSM', 'ZSM', 'Regional Manager', 'Area Manager', 'State Head', 'Manager'],
    9999
  );

  // Sample-data heuristic fallback for arbitrary/unlabeled Dispatch Register columns
  const assignedSoFar = new Set(
    [colObd, colSo, colDr, colMat, colDesc, colQty, colVeh, colParty, colDate].filter((c) => c >= 0)
  );
  const sampleRows = rawGrid.slice(headerRowIdx + 1, headerRowIdx + 16) as unknown[][];
  const INDIAN_VEH_RE = /^[A-Z]{2}[\s-]?\d{1,2}[\s-]?[A-Z]{1,3}[\s-]?\d{3,4}$/i;
  if (colVeh === -1) {
    let bestVehCol = -1;
    let bestHits = 0;
    for (let c = 0; c < headers.length; c++) {
      if (assignedSoFar.has(c)) continue;
      let hits = 0;
      for (const sr of sampleRows) {
        const s = cleanImportTokenCell(sr?.[c]).replace(/[\s-]+/g, '').toUpperCase();
        if (s.length >= 6 && s.length <= 12 && INDIAN_VEH_RE.test(s)) hits += 1;
      }
      if (hits > bestHits && hits >= 1) {
        bestHits = hits;
        bestVehCol = c;
      }
    }
    if (bestVehCol !== -1) {
      colVeh = bestVehCol;
      assignedSoFar.add(bestVehCol);
    }
  }
  if (colMat === -1) {
    let bestMatCol = -1;
    let bestHits = 0;
    for (let c = 0; c < headers.length; c++) {
      if (assignedSoFar.has(c)) continue;
      let hits = 0;
      for (const sr of sampleRows) {
        const s = cleanImportTokenCell(sr?.[c]).toUpperCase();
        if (/^FG\d{4,}/i.test(s)) hits += 1;
      }
      if (hits > bestHits && hits >= 1) {
        bestHits = hits;
        bestMatCol = c;
      }
    }
    if (bestMatCol !== -1) {
      colMat = bestMatCol;
      assignedSoFar.add(bestMatCol);
    }
  }

  const hasAnyIdentifyingCol =
    colObd !== -1 || colSo !== -1 || colDr !== -1 || colParty !== -1 || colVeh !== -1;
  if (!hasAnyIdentifyingCol) {
    throw new Error(
      `SAP / Dispatch Register columns detect nahi ho paye (Found headers: ${
        headers.filter(Boolean).slice(0, 8).join(', ') || 'None'
      }).`
    );
  }

  // Track all numeric columns (excluding ID/item/status columns) so user can inspect or switch Qty column
  const idCols = new Set(
    [
      colObd,
      colSo,
      colDr,
      colMat,
      colDesc,
      colItem,
      colStatus,
      colUom,
      colVeh,
      colParty,
      colRoute,
      colDate,
      colPlant,
      colAg,
      colPos,
      colDist,
      colBillSalesman,
      colBillSalesManager,
    ].filter((c) => c >= 0)
  );
  const numericColTotals = new Map<number, { count: number; total: number }>();

  const bagKg = opts?.defaultBagWeightKg && opts.defaultBagWeightKg > 0 ? opts.defaultBagWeightKg : 50;
  const convertMt = opts?.autoConvertMtToBags !== false;
  const qtyHeaderNorm = colQty >= 0 ? normalizeSapHeaderToken(headers[colQty] || '') : '';
  const qtyHeaderIsMt =
    /\b(mt|to|ton|tons|tonnes|metric|net\s*wt|net\s*weight|desp\s*wt|dispatch\s*wt)\b/i.test(
      qtyHeaderNorm
    );

  const rawParsedLines: SapBillingExcelLine[] = [];
  for (let r = headerRowIdx + 1; r < rawGrid.length; r++) {
    const row = rawGrid[r] as unknown[];
    if (!row || row.length === 0) continue;
    const obdNo = colObd >= 0 ? cleanImportTokenCell(row[colObd]).toUpperCase() : '';
    const salesOrder = colSo >= 0 ? cleanImportTokenCell(row[colSo]).toUpperCase() : '';
    const drCode = colDr >= 0 ? cleanImportTokenCell(row[colDr]).toUpperCase() : '';
    const materialCode = colMat >= 0 ? cleanImportTokenCell(row[colMat]).toUpperCase() : '';
    const productDescription =
      colDesc >= 0 ? String(row[colDesc] ?? '').trim() || materialCode : materialCode;
    const itemNo = colItem >= 0 ? cleanImportTokenCell(row[colItem]).toUpperCase() : '';
    const statusFlag = colStatus >= 0 ? String(row[colStatus] ?? '').trim().toUpperCase() : '';
    let rawQty = colQty >= 0 ? parseSapNumericCell(row[colQty]) : 0;
    const uomToken = colUom >= 0 ? String(row[colUom] ?? '').trim().toUpperCase() : '';
    const rowIsMt =
      uomToken === 'MT' ||
      uomToken === 'TO' ||
      uomToken === 'TON' ||
      uomToken === 'TONS' ||
      uomToken === 'TONNE' ||
      uomToken === 'TONNES' ||
      qtyHeaderIsMt;
    if (convertMt && rowIsMt && rawQty > 0 && rawQty < 100) {
      rawQty = Math.round((rawQty * 1000) / bagKg);
    }
    const billedQty = Math.max(0, rawQty);
    const vehicleNo = colVeh >= 0 ? cleanImportTokenCell(row[colVeh]).toUpperCase() : '';
    const partyName = colParty >= 0 ? String(row[colParty] ?? '').trim() : '';
    const route = colRoute >= 0 ? cleanImportTokenCell(row[colRoute]).toUpperCase() : '';
    const plantCode = colPlant >= 0 ? cleanImportTokenCell(row[colPlant]).toUpperCase() : '';
    const agNo = colAg >= 0 ? cleanImportTokenCell(row[colAg]).toUpperCase() : '';
    const rawPosCell = colPos >= 0 ? cleanImportTokenCell(row[colPos]).toUpperCase() : '';
    const posCode =
      rawPosCell || (/^POS[\s\-_]*[A-Z0-9]+/i.test(drCode) ? drCode : '');
    const distributionChannel =
      colDist >= 0 ? String(row[colDist] ?? '').trim() : '';
    let docDateIso = '';
    if (colDate >= 0) {
      const rawDt = row[colDate];
      if (rawDt instanceof Date) {
        docDateIso = localDateIso(rawDt);
      } else if (rawDt !== null && rawDt !== undefined && String(rawDt).trim()) {
        docDateIso = normalizeDateIso(String(rawDt));
      }
    }

    if (!obdNo && !salesOrder && !drCode && !vehicleNo && !partyName && !posCode) continue;
    if (isSapSubtotalOrJunkRow(obdNo, salesOrder, materialCode, row)) continue;
    // Skip cancelled / reversed SAP lines
    if (
      statusFlag &&
      (statusFlag.includes('CANCEL') ||
        statusFlag.includes('REVERS') ||
        statusFlag.includes('STORN') ||
        statusFlag.includes('DELET'))
    ) {
      continue;
    }

    const numericByCol: Record<number, number> = {};
    for (let c = 0; c < headers.length; c++) {
      if (idCols.has(c) || !headers[c]) continue;
      const cellVal = row[c];
      if (cellVal === '' || cellVal === null || cellVal === undefined) continue;
      if (cellVal instanceof Date) continue;
      let numVal = parseSapNumericCell(cellVal);
      if (numVal > 0 && Number.isFinite(numVal)) {
        const colNorm = normalizeSapHeaderToken(headers[c] || '');
        const colIsMt =
          convertMt &&
          ((/\b(mt|to|ton|tons|tonnes|net\s*wt|net\s*weight|desp\s*wt|dispatch\s*wt)\b/i.test(
            colNorm
          ) &&
            numVal < 100) ||
            (c === colQty && rowIsMt && numVal < 100));
        if (colIsMt) {
          numVal = Math.round((numVal * 1000) / bagKg);
        }
        numericByCol[c] = numVal;
        const stat = numericColTotals.get(c) || { count: 0, total: 0 };
        stat.count += 1;
        stat.total += numVal;
        numericColTotals.set(c, stat);
      }
    }

    const billSalesman = colBillSalesman >= 0 ? String(row[colBillSalesman] ?? '').trim() : '';
    const billSalesManager = colBillSalesManager >= 0 ? String(row[colBillSalesManager] ?? '').trim() : '';

    rawParsedLines.push({
      rowNum: r + 1,
      obdNo,
      salesOrder,
      drCode,
      materialCode,
      productDescription,
      billedQty,
      vehicleNo,
      partyName: partyName || undefined,
      route: route || undefined,
      docDateIso: docDateIso || undefined,
      plantCode: plantCode || undefined,
      agNo: agNo || undefined,
      posCode: posCode || undefined,
      distributionChannel: distributionChannel || undefined,
      itemNo,
      statusFlag,
      numericByCol,
      salesman: billSalesman || undefined,
      salesManager: billSalesManager || undefined,
    });
  }

  // Strip ALV yellow subtotal rows (missing materialCode when most lines have materialCode, or missing identifying fields)
  const hasAnyMat = rawParsedLines.some((l) => Boolean(l.materialCode));
  let filteredLines = rawParsedLines.filter((l) => {
    if (
      hasAnyMat &&
      !l.materialCode &&
      !l.productDescription &&
      (!l.salesOrder || !l.obdNo)
    ) {
      return false;
    }
    return true;
  });

  // If the Excel mixes completed/billed ('C', 'BILLED', 'COMPLETED') and open/unbilled ('A', 'NOT PROCESSED', 'OPEN') status rows,
  // exclude unbilled 'A'/'OPEN' rows so un-invoiced qty doesn't add onto already billed qty!
  const hasCompletedStatus = filteredLines.some((l) => {
    const st = (l.statusFlag || '').trim();
    return st === 'C' || st.includes('COMPLET') || st.includes('BILLED') || st.includes('INVOICED');
  });
  if (hasCompletedStatus) {
    filteredLines = filteredLines.filter((l) => {
      const st = (l.statusFlag || '').trim();
      if (!st) return true;
      return !(st === 'A' || st === 'OPEN' || st.includes('NOT YET') || st.includes('UNBILLED'));
    });
  }

  // Deduplicate SAP VL06O batch-split double lines: when the same (obdNo, salesOrder, materialCode) has BOTH
  // main item(s) (< 900000, e.g. '10') AND batch-split sub-items (>= 900000, e.g. '900001'), keep only batch-split (or main) without summing both!
  const groupedForBatchCheck = new Map<string, SapBillingExcelLine[]>();
  for (const ln of filteredLines) {
    const gk = `${ln.obdNo || `ROW_${ln.rowNum}`}||${ln.salesOrder}||${ln.materialCode}`;
    const arr = groupedForBatchCheck.get(gk) || [];
    arr.push(ln);
    groupedForBatchCheck.set(gk, arr);
  }
  const lines: SapBillingExcelLine[] = [];
  groupedForBatchCheck.forEach((groupRows) => {
    const hasBatchSplitRows = groupRows.some((r) => {
      const num = parseInt((r.itemNo || '').replace(/\D+/g, ''), 10);
      return Number.isFinite(num) && num >= 900000;
    });
    const hasMainRows = groupRows.some((r) => {
      const num = parseInt((r.itemNo || '').replace(/\D+/g, ''), 10);
      return Number.isFinite(num) && num > 0 && num < 900000;
    });
    if (hasBatchSplitRows && hasMainRows) {
      const fallbackMeta = groupRows.find((r) => r.partyName || r.vehicleNo || r.route || r.docDateIso || r.agNo || r.posCode || r.distributionChannel);
      // Keep batch-split rows (they carry exact picked/GI/batch quantities) and skip duplicate main summary header item!
      for (const r of groupRows) {
        const num = parseInt((r.itemNo || '').replace(/\D+/g, ''), 10);
        if (Number.isFinite(num) && num >= 900000) {
          lines.push({
            ...r,
            partyName: r.partyName || fallbackMeta?.partyName,
            vehicleNo: r.vehicleNo || fallbackMeta?.vehicleNo || '',
            route: r.route || fallbackMeta?.route,
            docDateIso: r.docDateIso || fallbackMeta?.docDateIso,
            plantCode: r.plantCode || fallbackMeta?.plantCode,
            agNo: r.agNo || fallbackMeta?.agNo,
            posCode: r.posCode || fallbackMeta?.posCode,
            distributionChannel: r.distributionChannel || fallbackMeta?.distributionChannel,
            salesman: r.salesman || fallbackMeta?.salesman,
            salesManager: r.salesManager || fallbackMeta?.salesManager,
          });
        }
      }
    } else {
      lines.push(...groupRows);
    }
  });
  lines.sort((a, b) => a.rowNum - b.rowNum);

  if (lines.length === 0) {
    throw new Error('No valid SAP delivery / billing / dispatch lines found.');
  }

  const qtyColumnOptions = Array.from(numericColTotals.entries())
    .filter(([c, stat]) => stat.count > 0 && Boolean(headers[c]))
    .map(([colIndex, stat]) => ({
      colIndex,
      header: headers[colIndex],
      sampleTotal: Math.round(stat.total * 100) / 100,
    }))
    .sort((a, b) => {
      if (a.colIndex === colQty) return -1;
      if (b.colIndex === colQty) return 1;
      const aQty = normalizeSapHeaderToken(a.header).includes('qty') || normalizeSapHeaderToken(a.header).includes('quantity') ? 1 : 0;
      const bQty = normalizeSapHeaderToken(b.header).includes('qty') || normalizeSapHeaderToken(b.header).includes('quantity') ? 1 : 0;
      if (aQty !== bQty) return bQty - aQty;
      return a.colIndex - b.colIndex;
    });

  return {
    lines,
    fileName: file.name,
    detectedQtyColIndex: colQty,
    detectedQtyHeader: colQty >= 0 ? headers[colQty] || '' : '',
    detectedSoHeader: colSo >= 0 ? headers[colSo] || '' : '',
    detectedObdHeader: colObd >= 0 ? headers[colObd] || '' : '',
    detectedMatHeader: colMat >= 0 ? headers[colMat] || '' : '',
    detectedDrHeader: colDr >= 0 ? headers[colDr] || '' : '',
    detectedVehHeader: colVeh >= 0 ? headers[colVeh] || '' : '',
    detectedPartyHeader: colParty >= 0 ? headers[colParty] || '' : '',
    detectedDateHeader: colDate >= 0 ? headers[colDate] || '' : '',
    detectedRouteHeader: colRoute >= 0 ? headers[colRoute] || '' : '',
    detectedAgHeader: colAg >= 0 ? headers[colAg] || '' : '',
    detectedPosHeader: colPos >= 0 ? headers[colPos] || '' : '',
    detectedPlantHeader: colPlant >= 0 ? headers[colPlant] || '' : '',
    detectedHeaders: headers.filter(Boolean),
    qtyColumnOptions,
  };
}

export async function inspectBillingSpreadsheetHeaders(file: File): Promise<string[]> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: false });
  if (workbook.SheetNames.length === 0) return [];
  let bestHeaders: string[] = [];
  let bestScore = -1;
  for (const sName of workbook.SheetNames.slice(0, 10)) {
    const sh = workbook.Sheets[sName];
    if (!sh) continue;
    const grid = XLSX.utils.sheet_to_json<unknown[]>(sh, { header: 1, defval: '' });
    for (let i = 0; i < Math.min(35, grid.length); i++) {
      const rawRow = (grid[i] as unknown[]) || [];
      const nonEmpty = rawRow.map((c) => String(c ?? '').trim()).filter(Boolean);
      if (nonEmpty.length < 2) continue;
      // Favor header-like text rows over pure numeric rows
      const textCells = nonEmpty.filter((s) => /[a-zA-Z]/.test(s)).length;
      const score = textCells * 3 + nonEmpty.length;
      if (score > bestScore) {
        bestScore = score;
        bestHeaders = Array.from(new Set(nonEmpty));
      }
    }
  }
  return bestHeaders;
}

export async function exportFreightSettlementExcel(
  rows: FreightSettlementRow[],
  filterLabel?: string
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  const ws = wb.addWorksheet('Freight_Settlement_Ledger');

  const title = `TRANSPORTER FREIGHT & KANTA SETTLEMENT LEDGER${
    filterLabel ? ` — ${filterLabel}` : ''
  }`;
  ws.mergeCells('A1:AA1');
  const titleCell = ws.getCell('A1');
  titleCell.value = title;
  titleCell.fill = solidFill('FF312E81');
  titleCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.alignment = { horizontal: 'left', vertical: 'middle' };
  ws.getRow(1).height = 26;

  const headers = [
    'SR',
    'Date / Time',
    'Demand ID',
    'Colour',
    'Vehicle No',
    'Route',
    'Transporter',
    'Driver',
    'LR / Gate Pass',
    'Kanta Slip',
    'SAP OBD',
    'Bags',
    'Planned MT',
    'Kanta Net MT',
    'Variance Kg',
    'Base Freight (Rs)',
    'Detention (Rs)',
    'Extra / Adj (Rs)',
    'Net Payable (Rs)',
    'TDS %',
    'TDS Amt (Rs)',
    'After TDS (Rs)',
    'POD Status',
    'POD Short Bags',
    'UTR / Pay Ref',
    'Status',
    'Bill No',
  ];

  const hdrRow = ws.getRow(2);
  headers.forEach((h, idx) => {
    const cell = hdrRow.getCell(idx + 1);
    cell.value = h;
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });
  hdrRow.height = 24;

  let sumBags = 0;
  let sumPlanMt = 0;
  let sumKantaMt = 0;
  let sumBase = 0;
  let sumDet = 0;
  let sumAdj = 0;
  let sumNet = 0;
  let sumTds = 0;
  let sumAfterTds = 0;

  rows.forEach((r, idx) => {
    const excelRowIdx = idx + 3;
    sumBags += r.totalBags;
    sumPlanMt += r.plannedMt;
    sumKantaMt += r.kantaNetMt;
    sumBase += r.baseFreight;
    sumDet += r.detentionCharge;
    sumAdj += r.freightAdjustment;
    sumNet += r.netPayable;
    sumTds += r.tdsAmount || 0;
    sumAfterTds += r.payableAfterTds ?? r.netPayable;

    const row = ws.getRow(excelRowIdx);
    const vals = [
      idx + 1,
      formatDisplayDateTime(r.dateTime),
      r.demandId,
      r.colorCode,
      r.vehicleNo,
      r.route || 'ALL',
      r.transporterName || '-',
      r.driverName ? `${r.driverName}${r.driverMobile ? ` (${r.driverMobile})` : ''}` : '-',
      r.lrChallanNo || '-',
      r.kantaSlipNo || '-',
      r.sapObdNo || '-',
      r.totalBags,
      r.plannedMt,
      r.kantaNetMt || 0,
      r.kantaNetMt > 0 ? r.varianceKg : 0,
      r.baseFreight,
      r.detentionCharge,
      r.freightAdjustment,
      { formula: `P${excelRowIdx}+Q${excelRowIdx}+R${excelRowIdx}`, result: r.netPayable },
      r.tdsPct || 0,
      r.tdsAmount || 0,
      r.payableAfterTds ?? r.netPayable,
      r.podStatus || 'PENDING',
      r.podShortageBags || 0,
      r.paymentUtrNo || '-',
      r.settlementStatus,
      r.freightBillNo || '-',
    ];

    vals.forEach((v, cIdx) => {
      const colNum = cIdx + 1;
      const cell = row.getCell(colNum);
      cell.value = v;
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: colNum === 19 || colNum === 22 || colNum === 5,
        color: {
          argb:
            colNum === 26 && r.settlementStatus === 'SETTLED'
              ? 'FF166534'
              : colNum === 26 && r.settlementStatus === 'APPROVED'
              ? 'FF1D4ED8'
              : 'FF0F172A',
        },
      };
      cell.border = THIN_BORDER;
      if (colNum === 12 || (colNum >= 15 && colNum <= 22) || colNum === 24) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 13 || colNum === 14) {
        cell.numFmt = '0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 1 || colNum === 4 || colNum === 23 || colNum === 26) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      }
    });
  });

  if (rows.length > 0) {
    const sumRowIdx = rows.length + 3;
    const sumRow = ws.getRow(sumRowIdx);
    sumRow.getCell(11).value = 'GRAND TOTAL';
    sumRow.getCell(12).value = { formula: `SUM(L3:L${sumRowIdx - 1})`, result: sumBags };
    sumRow.getCell(13).value = { formula: `SUM(M3:M${sumRowIdx - 1})`, result: Math.round(sumPlanMt * 100) / 100 };
    sumRow.getCell(14).value = { formula: `SUM(N3:N${sumRowIdx - 1})`, result: Math.round(sumKantaMt * 100) / 100 };
    sumRow.getCell(16).value = { formula: `SUM(P3:P${sumRowIdx - 1})`, result: sumBase };
    sumRow.getCell(17).value = { formula: `SUM(Q3:Q${sumRowIdx - 1})`, result: sumDet };
    sumRow.getCell(18).value = { formula: `SUM(R3:R${sumRowIdx - 1})`, result: sumAdj };
    sumRow.getCell(19).value = { formula: `SUM(S3:S${sumRowIdx - 1})`, result: sumNet };
    sumRow.getCell(21).value = { formula: `SUM(U3:U${sumRowIdx - 1})`, result: sumTds };
    sumRow.getCell(22).value = { formula: `SUM(V3:V${sumRowIdx - 1})`, result: sumAfterTds };
    for (let c = 1; c <= 27; c++) {
      const cell = sumRow.getCell(c);
      cell.fill = solidFill('FFE0E7FF');
      cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FF1E1B4B' } };
      cell.border = THIN_BORDER;
      if (c === 12 || (c >= 16 && c <= 22)) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (c === 13 || c === 14) {
        cell.numFmt = '0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    }
  }

  applySheetLayoutAndPrint(ws, 'freight_ledger', 5, 18);
  const stamp = localDateIso();
  await triggerWorkbookDownload(wb, `Freight_Settlement_Ledger_${stamp}.xlsx`);
}

export function exportTallyFreightLedgerCsv(
  rows: FreightSettlementRow[],
  filterLabel?: string
): void {
  const esc = (val: string | number) => {
    const s = String(val ?? '');
    if (s.includes(',') || s.includes('"') || s.includes('\n')) {
      return `"${s.replace(/"/g, '""')}"`;
    }
    return s;
  };
  const headers = [
    'Voucher Date',
    'Demand ID',
    'Vehicle No',
    'Route',
    'Transporter Ledger',
    'LR / Challan No',
    'Bill No',
    'SAP OBD',
    'POD Status',
    'POD Shortage Bags',
    'Bags',
    'Planned MT',
    'Kanta Net MT',
    'Base Freight',
    'Detention',
    'Adjustment',
    'Gross Payable',
    'TDS %',
    'TDS Amount',
    'Net Bank Payable',
    'UTR / Payment Ref',
    'Payment Date',
    'Settlement Status',
  ];
  const lines = [headers.map(esc).join(',')];
  for (const r of rows) {
    lines.push(
      [
        formatDisplayDateTime(r.dateTime),
        r.demandId,
        r.vehicleNo,
        r.route || 'ALL',
        r.transporterName || 'UNASSIGNED TRANSPORTER',
        r.lrChallanNo || '',
        r.freightBillNo || '',
        r.sapObdNo || '',
        r.podStatus || 'PENDING',
        r.podShortageBags || 0,
        r.totalBags,
        r.plannedMt.toFixed(2),
        r.kantaNetMt > 0 ? r.kantaNetMt.toFixed(2) : '',
        r.baseFreight,
        r.detentionCharge,
        r.freightAdjustment,
        r.netPayable,
        r.tdsPct || 0,
        r.tdsAmount || 0,
        r.payableAfterTds ?? r.netPayable,
        r.paymentUtrNo || '',
        r.paymentDateIso || '',
        r.settlementStatus,
      ]
        .map(esc)
        .join(',')
    );
  }
  const csv = '\uFEFF' + lines.join('\r\n');
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  const stamp = localDateIso();
  const safeLabel = (filterLabel || 'Ledger').replace(/[^a-zA-Z0-9_-]+/g, '_');
  a.download = `Tally_Freight_${safeLabel}_${stamp}.csv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export async function exportMonthlyMisExcel(
  report: MonthlyMisReport,
  filterLabel?: string
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();

  const label = filterLabel || report.monthLabel;

  // Sheet 1: Executive MIS Summary
  const wsSum = wb.addWorksheet('MIS_Executive_Summary');
  wsSum.mergeCells('A1:D1');
  wsSum.getCell('A1').value = `MONTHLY DISPATCH & FREIGHT MIS — ${label}`;
  wsSum.getCell('A1').fill = solidFill('FF1E3A8A');
  wsSum.getCell('A1').font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  wsSum.getCell('A1').alignment = { horizontal: 'left', vertical: 'middle' };
  wsSum.getRow(1).height = 28;

  const kpiHdr = wsSum.getRow(2);
  ['Metric', 'Value', 'Unit / Notes', 'Share / Detail'].forEach((h, i) => {
    const c = kpiHdr.getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });

  const kpis: Array<[string, number, string, string]> = [
    ['Total Vehicle Demands', report.totalDemands, 'Trips', `${report.sapPunchedCount} SAP Punched · ${report.gateOutCount} Gate Out`],
    ['Unique Vehicles Deployed', report.totalVehicles, 'Trucks', `${report.totalParties} Active Dealers`],
    ['Total Dispatched Bags', report.totalBags, 'Bags', 'All products'],
    ['Total Planned Weight', report.totalPlannedMt, 'MT', 'Calculated from bag weights'],
    ['Total Kanta Actual Weight', report.totalKantaMt, 'MT', 'Weighbridge verified trips'],
    ['Base Freight Payable', report.totalBaseFreight, 'INR', 'Master rate + manual edits'],
    ['Detention Charges', report.totalDetention, 'INR', 'Gate wait / unloading detention'],
    ['Freight Adjustments', report.totalAdjustment, 'INR', 'Extra / deductions'],
    ['Net Freight Payable', report.totalNetPayable, 'INR', 'Base + Detention + Adj'],
    ['Freight Settled (Paid)', report.settledAmount, 'INR', `${report.totalNetPayable > 0 ? Math.round((report.settledAmount / report.totalNetPayable) * 100) : 0}% cleared`],
    ['Freight Pending Balance', report.pendingAmount, 'INR', 'Approved + Pending bills'],
  ];

  kpis.forEach(([metric, val, unit, note], idx) => {
    const row = wsSum.getRow(idx + 3);
    row.getCell(1).value = metric;
    row.getCell(2).value = val;
    row.getCell(3).value = unit;
    row.getCell(4).value = note;
    for (let c = 1; c <= 4; c++) {
      const cell = row.getCell(c);
      cell.border = THIN_BORDER;
      cell.font = { name: 'Calibri', size: 10.5, bold: idx === 8 || c === 1 };
      if (c === 2) {
        cell.numFmt = unit === 'MT' ? '0.00' : '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    }
  });
  wsSum.getColumn(1).width = 30;
  wsSum.getColumn(2).width = 18;
  wsSum.getColumn(3).width = 14;
  wsSum.getColumn(4).width = 40;

  // Sheet 2: Transporter Settlement Summary
  const wsTr = wb.addWorksheet('Transporter_Ledger');
  wsTr.mergeCells('A1:L1');
  wsTr.getCell('A1').value = `TRANSPORTER-WISE FREIGHT LEDGER — ${label}`;
  wsTr.getCell('A1').fill = solidFill('FF312E81');
  wsTr.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  wsTr.getRow(1).height = 24;
  const trHeaders = ['SR', 'Transporter', 'Trips', 'Vehicles', 'Bags', 'Planned MT', 'Kanta MT', 'Base (Rs)', 'Detention (Rs)', 'Adj (Rs)', 'Net Payable (Rs)', 'Pending (Rs)'];
  const trHdrRow = wsTr.getRow(2);
  trHeaders.forEach((h, i) => {
    const cell = trHdrRow.getCell(i + 1);
    cell.value = h;
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.border = THIN_BORDER;
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  });
  report.transporters.forEach((t, idx) => {
    const rIdx = idx + 3;
    const row = wsTr.getRow(rIdx);
    [
      idx + 1,
      t.transporterName,
      t.tripsCount,
      t.vehiclesCount,
      t.totalBags,
      t.plannedMt,
      t.kantaMt,
      t.baseFreight,
      t.detentionCharge,
      t.freightAdjustment,
      { formula: `H${rIdx}+I${rIdx}+J${rIdx}`, result: t.netPayable },
      t.pendingAmount,
    ].forEach((v, cIdx) => {
      const colNum = cIdx + 1;
      const cell = row.getCell(colNum);
      cell.value = v;
      cell.border = THIN_BORDER;
      cell.font = { name: 'Calibri', size: 10, bold: colNum === 11 };
      if (colNum === 6 || colNum === 7) {
        cell.numFmt = '0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum >= 3) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });
  });
  applySheetLayoutAndPrint(wsTr, 'freight_ledger', 3, 18);

  // Sheet 3: Route-Wise MT & Bags
  const wsRt = wb.addWorksheet('Route_Wise_Dispatch');
  wsRt.mergeCells('A1:H1');
  wsRt.getCell('A1').value = `ROUTE-WISE DISPATCH VOLUME — ${label}`;
  wsRt.getCell('A1').fill = solidFill('FF0F766E');
  wsRt.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  wsRt.getRow(1).height = 24;
  const rtHdr = wsRt.getRow(2);
  ['SR', 'Route', 'Demands', 'Vehicles', 'Total Bags', 'Planned MT', 'Kanta MT', 'Share %'].forEach((h, i) => {
    const cell = rtHdr.getCell(i + 1);
    cell.value = h;
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.border = THIN_BORDER;
  });
  report.routes.forEach((rt, idx) => {
    const row = wsRt.getRow(idx + 3);
    [idx + 1, rt.route, rt.demandsCount, rt.vehiclesCount, rt.totalBags, rt.plannedMt, rt.kantaMt, rt.sharePct].forEach((v, cIdx) => {
      const colNum = cIdx + 1;
      const cell = row.getCell(colNum);
      cell.value = v;
      cell.border = THIN_BORDER;
      cell.font = { name: 'Calibri', size: 10, bold: colNum === 2 || colNum === 6 };
      if (colNum === 6 || colNum === 7 || colNum === 8) {
        cell.numFmt = '0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum >= 3) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });
  });
  applySheetLayoutAndPrint(wsRt, 'route_planner', 3, 18);

  // Sheet 4: Party-Wise Ranking
  const wsPt = wb.addWorksheet('Party_Wise_Dispatch');
  wsPt.mergeCells('A1:I1');
  wsPt.getCell('A1').value = `PARTY-WISE DISPATCH RANKING — ${label}`;
  wsPt.getCell('A1').fill = solidFill('FF1E40AF');
  wsPt.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  wsPt.getRow(1).height = 24;
  const ptHdr = wsPt.getRow(2);
  ['Rank', 'DR Code', 'AG No', 'Party Name', 'Route', 'Trips', 'Total Bags', 'Total MT', 'Credit Alert'].forEach((h, i) => {
    const cell = ptHdr.getCell(i + 1);
    cell.value = h;
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.border = THIN_BORDER;
  });
  report.parties.forEach((p, idx) => {
    const row = wsPt.getRow(idx + 3);
    [
      idx + 1,
      p.drCode,
      p.agNo,
      p.partyName,
      p.route,
      p.demandsCount,
      p.totalBags,
      p.totalMt,
      p.creditBlock ? `${p.creditBlock}${p.overdueDays ? ` (${p.overdueDays}d)` : ''}` : '',
    ].forEach((v, cIdx) => {
      const colNum = cIdx + 1;
      const cell = row.getCell(colNum);
      cell.value = v;
      cell.border = THIN_BORDER;
      cell.font = {
        name: 'Calibri',
        size: 10,
        color: { argb: colNum === 9 && p.creditBlock ? 'FFB91C1C' : 'FF0F172A' },
      };
      if (colNum === 8) {
        cell.numFmt = '0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 6 || colNum === 7) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });
  });
  applySheetLayoutAndPrint(wsPt, 'dispatch_register', 3, 18);

  const stamp = localDateIso();
  const cleanKey = (report.monthKey || 'ALL').replace(/[^A-Z0-9_-]/gi, '_');
  await triggerWorkbookDownload(wb, `Monthly_MIS_Freight_${cleanKey}_${stamp}.xlsx`);
}

export async function exportMasterSheetExcel(
  vehicles: VehicleDirectoryEntry[],
  parties: PartyRouteMasterEntry[]
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch Master Sheet';
  wb.created = new Date();

  const wsParties = wb.addWorksheet('DR_Agency_Route_Master');
  wsParties.mergeCells('A1:K1');
  wsParties.getCell('A1').value = `DR CODE / AGENCY / ROUTE MASTER DIRECTORY (${parties.length})`;
  wsParties.getCell('A1').fill = solidFill('FF4338CA');
  wsParties.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  wsParties.getRow(1).height = 24;

  const pHeaders = [
    'SR',
    'DR Code',
    'AG No',
    'Party Name',
    'Route',
    'Default Channel',
    'POS Code',
    'Default Vehicle No',
    'Salesman',
    'Sales Manager',
    'Status / Credit Note',
  ];
  const pHdrRow = wsParties.getRow(2);
  pHeaders.forEach((h, i) => {
    const c = pHdrRow.getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });

  parties.forEach((p, idx) => {
    const row = wsParties.getRow(idx + 3);
    const noteCell = p.status !== 'NORMAL' && p.creditNote ? `${p.status} | ${p.creditNote}` : p.creditNote || p.status;
    [
      idx + 1,
      p.drCode,
      p.agNo,
      p.partyName,
      p.route,
      p.defaultChannel,
      p.posCode,
      p.defaultVehicleNo,
      p.salesman || '',
      p.salesManager || '',
      noteCell,
    ].forEach((v, cIdx) => {
      const c = row.getCell(cIdx + 1);
      c.value = v;
      c.border = THIN_BORDER;
      c.font = { name: 'Calibri', size: 10, bold: cIdx === 1 || cIdx === 2 };
    });
  });
  applySheetLayoutAndPrint(wsParties, 'master_sheet', 3, 18);

  const wsVeh = wb.addWorksheet('Vehicle_Master');
  wsVeh.mergeCells('A1:H1');
  wsVeh.getCell('A1').value = `VEHICLE & TRANSPORTER MASTER (${vehicles.length})`;
  wsVeh.getCell('A1').fill = solidFill('FF0F172A');
  wsVeh.getCell('A1').font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  wsVeh.getRow(1).height = 24;

  const vHeaders = [
    'SR',
    'Vehicle No',
    'Transporter Name',
    'Driver Name',
    'Driver Mobile',
    'Capacity (MT)',
    'Max Bags',
    'Freight Mode',
    'Freight Rate (Rs)',
  ];
  const vHdrRow = wsVeh.getRow(2);
  vHeaders.forEach((h, i) => {
    const c = vHdrRow.getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.border = THIN_BORDER;
  });

  vehicles.forEach((v, idx) => {
    const row = wsVeh.getRow(idx + 3);
    [
      idx + 1,
      v.vehicleNo,
      v.transporterName,
      v.driverName,
      v.driverMobile,
      v.defaultCapacityMt || 0,
      v.maxBags || 0,
      v.freightMode,
      v.freightRate || 0,
    ].forEach((val, cIdx) => {
      const c = row.getCell(cIdx + 1);
      c.value = val;
      c.border = THIN_BORDER;
      c.font = { name: 'Calibri', size: 10, bold: cIdx === 1 };
    });
  });
  applySheetLayoutAndPrint(wsVeh, 'master_sheet', 3, 18);

  const stamp = localDateIso();
  await triggerWorkbookDownload(wb, `GaadiDispatch_Master_Sheet_${stamp}.xlsx`);
}

export async function parseMasterSheetImportFile(file: File): Promise<{
  vehicles: VehicleDirectoryEntry[];
  parties: PartyRouteMasterEntry[];
}> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array' });
  const vehicles: VehicleDirectoryEntry[] = [];
  const parties: PartyRouteMasterEntry[] = [];
  const nowIso = new Date().toISOString();

  for (const sheetName of wb.SheetNames) {
    const sheet = wb.Sheets[sheetName];
    const grid = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
    if (grid.length < 2) continue;

    let hdrIdx = 0;
    for (let i = 0; i < Math.min(8, grid.length); i++) {
      const txt = (grid[i] as unknown[]).map((x) => String(x || '').toLowerCase()).join(' ');
      if (
        txt.includes('vehicle') ||
        txt.includes('dr code') ||
        txt.includes('ag no') ||
        txt.includes('party')
      ) {
        hdrIdx = i;
        break;
      }
    }

    const headers = (grid[hdrIdx] as unknown[]).map((h) => String(h || '').trim());
    const colDr = findHeaderIndex(headers, ['DR Code', 'DR', 'Customer Code', 'Sold-to'], 9999);
    const colAg = findHeaderIndex(headers, ['AG No', 'Agency', 'AG'], 9999);
    const colParty = findHeaderIndex(headers, ['Party Name', 'Farmer / Party Name', 'Party'], 9999);
    const colRoute = findHeaderIndex(headers, ['Route'], 9999);
    const colVeh = findHeaderIndex(headers, ['Vehicle No', 'Default Vehicle No', 'Gaadi No'], 9999);
    const colTpt = findHeaderIndex(headers, ['Transporter Name', 'Transporter'], 9999);
    const colDrv = findHeaderIndex(headers, ['Driver Name', 'Driver'], 9999);
    const colMob = findHeaderIndex(headers, ['Driver Mobile', 'Mobile', 'Phone'], 9999);
    const colCap = findHeaderIndex(headers, ['Capacity (MT)', 'Capacity', 'Cap MT'], 9999);
    const colBags = findHeaderIndex(headers, ['Max Bags', 'Bags'], 9999);
    const colMode = findHeaderIndex(headers, ['Freight Mode', 'Rate Mode'], 9999);
    const colRate = findHeaderIndex(headers, ['Freight Rate', 'Rate', 'Freight'], 9999);
    const colChan = findHeaderIndex(headers, ['Default Channel', 'Channel'], 9999);
    const colPos = findHeaderIndex(headers, ['POS Code', 'POS'], 9999);
    const colSalesman = findHeaderIndex(headers, ['Salesman', 'Sale Man', 'Sales Man', 'Sales Person', 'Field Officer', 'TSE', 'ASM'], 9999);
    const colSalesManager = findHeaderIndex(headers, ['Sales Manager', 'Sale Manager', 'RSM', 'ZSM', 'Manager'], 9999);
    const colNote = findHeaderIndex(headers, ['Status / Credit Note', 'Note', 'Credit Note'], 9999);

    const isPartySheet = colDr >= 0 || colAg >= 0 || colParty >= 0;
    const isVehSheet = !isPartySheet && colVeh >= 0;

    for (let r = hdrIdx + 1; r < grid.length; r++) {
      const row = grid[r] as unknown[];
      if (!row || row.length === 0) continue;
      if (isPartySheet) {
        const drCode = colDr >= 0 ? cleanImportTokenCell(row[colDr]).toUpperCase() : '';
        const agNo = colAg >= 0 ? cleanImportTokenCell(row[colAg]).toUpperCase() : '';
        const partyName = colParty >= 0 ? String(row[colParty] ?? '').trim() : '';
        if (!drCode && !agNo && !partyName) continue;
        const rawChan = colChan >= 0 ? String(row[colChan] ?? '').trim().toUpperCase() : '';
        const defaultChannel: DispatchChannel =
          rawChan === 'POS' || rawChan === 'OPEN_MARKET' || rawChan === 'SELF_PICKUP'
            ? rawChan
            : 'STANDARD';
        const rawNote = colNote >= 0 ? String(row[colNote] ?? '').trim() : '';
        let status: AgencyRuleStatus = 'NORMAL';
        let creditNote = rawNote;
        if (rawNote.toUpperCase().startsWith('HOLD')) status = 'HOLD';
        else if (rawNote.toUpperCase().startsWith('PRIORITY')) status = 'PRIORITY';
        if (rawNote.includes('|')) {
          const parts = rawNote.split('|');
          creditNote = parts.slice(1).join('|').trim();
        } else if (rawNote.toUpperCase() === 'NORMAL' || rawNote.toUpperCase() === 'HOLD' || rawNote.toUpperCase() === 'PRIORITY') {
          creditNote = '';
        }
        const salesmanVal = colSalesman >= 0 ? String(row[colSalesman] ?? '').trim() : '';
        const salesManagerVal = colSalesManager >= 0 ? String(row[colSalesManager] ?? '').trim() : '';
        parties.push({
          id: `prm_${Date.now()}_${r}_${Math.random().toString(36).slice(2, 5)}`,
          drCode,
          agNo,
          partyName: partyName || (agNo ? `Agency ${agNo}` : drCode),
          route: colRoute >= 0 ? String(row[colRoute] ?? '').trim().toUpperCase() : '',
          defaultChannel,
          posCode: colPos >= 0 ? cleanImportTokenCell(row[colPos]).toUpperCase() : '',
          defaultVehicleNo: colVeh >= 0 ? cleanImportTokenCell(row[colVeh]).toUpperCase() : '',
          status,
          creditNote,
          salesman: salesmanVal || undefined,
          salesManager: salesManagerVal || undefined,
          updatedAt: nowIso,
        });
      } else if (isVehSheet || (colVeh >= 0 && (colTpt >= 0 || colDrv >= 0))) {
        const vehicleNo = cleanImportTokenCell(row[colVeh]).toUpperCase().replace(/\s+/g, '');
        if (!vehicleNo) continue;
        const rawMode = colMode >= 0 ? String(row[colMode] ?? '').trim().toUpperCase() : '';
        vehicles.push({
          id: `vd_${Date.now()}_${r}_${Math.random().toString(36).slice(2, 5)}`,
          vehicleNo,
          transporterName: colTpt >= 0 ? String(row[colTpt] ?? '').trim() : '',
          driverName: colDrv >= 0 ? String(row[colDrv] ?? '').trim() : '',
          driverMobile: colMob >= 0 ? String(row[colMob] ?? '').trim() : '',
          defaultCapacityMt: colCap >= 0 ? Math.max(0, Number(row[colCap]) || 0) : 0,
          maxBags: colBags >= 0 ? Math.max(0, Number(row[colBags]) || 0) : 0,
          freightMode: rawMode.includes('BAG')
            ? 'PER_BAG'
            : rawMode.includes('MT')
            ? 'PER_MT'
            : 'FIXED',
          freightRate: colRate >= 0 ? Math.max(0, Number(row[colRate]) || 0) : 0,
        });
      }
    }
  }

  return { vehicles, parties };
}

export interface ManualCleanOptions {
  archive?: ArchiveRecord[];
  partyRouteMaster?: PartyRouteMasterEntry[];
  dedupePartialSo?: boolean;
  removeFullyPlanned?: boolean;
}

export interface ManualCleanResult {
  rows: CleanedOrderRow[];
  rawCount: number;
  keptCount: number;
  removedZeroOrJunkCount: number;
  removedFullyPlannedCount: number;
  partialDedupedCount: number;
  routesFixedCount: number;
  datesNormalizedCount: number;
  unresolvedNestleRoutes: UnresolvedNestleRouteItem[];
  pendingCleanStats: PendingCleanStats;
}

function isSummaryOrJunkPendingRow(row: CleanedOrderRow): boolean {
  const qty = Number(row.openQuantity) || 0;
  if (qty <= 0) return true;
  const drUp = (row.drCode || '').trim().toUpperCase();
  const soUp = (row.salesOrder || '').trim().toUpperCase();
  const partyUp = (row.partyName || '').trim().toUpperCase();
  const prodUp = (row.productCode || '').trim().toUpperCase();
  if (!drUp && !soUp && !prodUp && !partyUp && !(row.posCode || '').trim()) {
    return true;
  }
  const junkTokens = ['RESULT', 'OVERALL RESULT', 'GRAND TOTAL', 'TOTAL', '*'];
  if (
    junkTokens.includes(drUp) ||
    junkTokens.includes(soUp) ||
    junkTokens.includes(partyUp) ||
    junkTokens.includes(prodUp)
  ) {
    return true;
  }
  return false;
}

function findMasterRouteForPendingRow(
  drCode: string,
  agency: string,
  posCode: string,
  partyName: string,
  partyRouteMaster: PartyRouteMasterEntry[]
): string {
  const drUp = (drCode || '').trim().toUpperCase();
  const drClean = drUp.replace(/[\s-]+/g, '');
  const posUp = (posCode || '').trim().toUpperCase();
  const posClean = posUp.replace(/[\s-]+/g, '');
  const agDigits = (agency || '').replace(/\D/g, '').replace(/^0+/, '');
  const partyUp = (partyName || '').trim().toUpperCase().replace(/\s+/g, ' ');

  for (const m of partyRouteMaster) {
    const rRoute = (m.route || '').trim();
    if (!rRoute || rRoute === '#') continue;
    const mDr = (m.drCode || '').trim().toUpperCase();
    const mDrClean = mDr.replace(/[\s-]+/g, '');
    const mPos = (m.posCode || '').trim().toUpperCase();
    const mPosClean = mPos.replace(/[\s-]+/g, '');
    const mAgDigits = (m.agNo || '').replace(/\D/g, '').replace(/^0+/, '');
    const mPartyUp = (m.partyName || '').trim().toUpperCase().replace(/\s+/g, ' ');

    if (
      (drUp && (mDr === drUp || (drClean && mDrClean === drClean))) ||
      (posUp && (mPos === posUp || (posClean && mPosClean === posClean))) ||
      (agDigits && mAgDigits && mAgDigits === agDigits) ||
      (partyUp && mPartyUp && mPartyUp === partyUp)
    ) {
      return rRoute;
    }
  }
  return '';
}

export interface ManualCleanOptions {
  archive?: ArchiveRecord[];
  partyRouteMaster?: PartyRouteMasterEntry[];
  dedupePartialSo?: boolean;
  removeFullyPlanned?: boolean;
  allowedPlants?: string[];
  excludeBlockedOrders?: boolean;
}

export function cleanPendingOrdersManual(
  rows: CleanedOrderRow[],
  options: ManualCleanOptions = {}
): ManualCleanResult {
  const archive = options.archive || [];
  const partyRouteMaster = options.partyRouteMaster || [];
  const dedupePartialSo =
    options.dedupePartialSo !== undefined
      ? options.dedupePartialSo
      : loadDedupePartialSoEnabled();
  const removeFullyPlanned = options.removeFullyPlanned === true;
  const allowedPlantSet = new Set(
    (options.allowedPlants || [])
      .map((p) => normalizePlantCode(p))
      .filter(Boolean)
  );
  const excludeBlockedOrders = Boolean(options.excludeBlockedOrders);

  const rawCount = rows.length;
  let removedZeroOrJunkCount = 0;
  let removedFullyPlannedCount = 0;
  let blockedExcludedCount = 0;
  let excludedPlantRowCount = 0;
  let routesFixedCount = 0;
  let datesNormalizedCount = 0;
  let openMarketAssignedCount = 0;

  const plannedQtyMap = removeFullyPlanned ? buildPlannedQtyMap(archive) : null;
  const unresolvedNestleRoutes: UnresolvedNestleRouteItem[] = [];

  const normalizedStage: CleanedOrderRow[] = [];
  const rowDedupeKeys: string[] = [];

  for (const row of rows) {
    if (isSummaryOrJunkPendingRow(row) || Boolean(row.rejectionReason?.trim())) {
      removedZeroOrJunkCount += 1;
      continue;
    }
    const plantCodePre = normalizePlantCode(row.plantCode);
    if (allowedPlantSet.size > 0 && plantCodePre && !allowedPlantSet.has(plantCodePre)) {
      excludedPlantRowCount += 1;
      removedZeroOrJunkCount += 1;
      continue;
    }
    if (excludeBlockedOrders && (Boolean(row.creditBlock?.trim()) || Boolean(row.deliveryBlock?.trim()))) {
      blockedExcludedCount += 1;
      removedZeroOrJunkCount += 1;
      continue;
    }

    const salesOrder = cleanImportTokenCell(row.salesOrder);
    const drCode = cleanImportTokenCell(row.drCode).toUpperCase();
    const agency = cleanImportTokenCell(row.agency);
    const partyName = String(row.partyName ?? '').trim();
    const productCode = cleanImportTokenCell(row.productCode);
    const productDescription =
      String(row.productDescription ?? '').trim() || productCode;
    const posCode = cleanImportTokenCell(row.posCode).toUpperCase();
    const openQuantity = Math.max(0, Number(row.openQuantity) || 0);
    const plantCode = normalizePlantCode(row.plantCode);
    const lineItemNo = normalizeLineItemNo(row.lineItemNo);

    const rawDate = (row.orderDate || '').trim();
    const normDate = rawDate ? normalizeDateIso(rawDate) || rawDate : '';
    if (rawDate && normDate && normDate !== rawDate) {
      datesNormalizedCount += 1;
    }

    const rawDist = String(row.distributionChannel ?? '').trim();
    const distNorm = rawDist.replace(/^0+/, '') || rawDist;
    const isOpenMarketDist = distNorm === '3';

    let nextRoute = cleanImportTokenCell(row.route);
    const routeUp = nextRoute.toUpperCase();
    const routeIsMissing =
      !nextRoute || nextRoute === '#' || routeUp === 'NOT ASSIGNED';

    if (routeIsMissing) {
      const masterRoute =
        partyRouteMaster.length > 0
          ? findMasterRouteForPendingRow(drCode, agency, posCode, partyName, partyRouteMaster)
          : '';
      if (masterRoute && masterRoute !== '#') {
        nextRoute = masterRoute;
        routesFixedCount += 1;
      } else if (isOpenMarketDist || row.channel === 'OPEN_MARKET') {
        nextRoute = 'OpenMarket';
        openMarketAssignedCount += 1;
        routesFixedCount += 1;
      } else {
        const extracted = extractRouteFromParty(partyName);
        if (extracted) {
          nextRoute = extracted;
          routesFixedCount += 1;
        } else {
          nextRoute = '#';
        }
      }
    }

    const finalRouteUp = nextRoute.toUpperCase();
    if (finalRouteUp === 'OPENMARKET' || finalRouteUp === 'OPEN MARKET') {
      if (nextRoute !== 'OpenMarket') routesFixedCount += 1;
      nextRoute = 'OpenMarket';
    } else if (nextRoute && nextRoute !== '#') {
      const cleanDigits = removeAllTextDigits(nextRoute);
      if (cleanDigits !== '') {
        const normDigitsRoute = String(Number(cleanDigits));
        if (normDigitsRoute !== nextRoute) {
          routesFixedCount += 1;
        }
        nextRoute = normDigitsRoute;
      }
    }

    if (removeFullyPlanned && plannedQtyMap) {
      const planKey = buildOrderPlanKey(
        drCode,
        salesOrder,
        productCode,
        agency,
        posCode,
        partyName
      );
      const alreadyQty = planKey ? plannedQtyMap.get(planKey) || 0 : 0;
      if (alreadyQty >= openQuantity) {
        if (planKey) plannedQtyMap.set(planKey, alreadyQty - openQuantity);
        removedFullyPlannedCount += 1;
        continue;
      }
      if (planKey && alreadyQty > 0) {
        plannedQtyMap.set(planKey, 0);
      }
    }

    const isNestleRow =
      !isOpenMarketDist &&
      row.channel !== 'OPEN_MARKET' &&
      nextRoute !== 'OpenMarket';
    if (nextRoute === '#' && isNestleRow) {
      unresolvedNestleRoutes.push({
        rowId: row.id,
        salesOrder,
        drCode,
        partyName,
        channelDesc: rawDist ? `Dist ${rawDist}` : 'NESTLE',
        zoneCode: '',
        city: '',
        openQuantity,
      });
    }

    const cleanedRow: CleanedOrderRow = {
      ...row,
      salesOrder,
      lineItemNo: lineItemNo || undefined,
      drCode,
      partyName,
      route: nextRoute,
      agency,
      productCode,
      productDescription,
      openQuantity,
      posCode: posCode || undefined,
      orderDate: normDate || undefined,
      plantCode: plantCode || undefined,
    };

    normalizedStage.push(cleanedRow);

    const soKey = salesOrder.trim().toUpperCase();
    const prodKey = (normalizeSkuKey(productCode) || productDescription || '').trim().toUpperCase();
    const drKey = drCode.trim().toUpperCase();
    const itemKey = lineItemNo;
    rowDedupeKeys.push(
      dedupePartialSo && soKey && (prodKey || itemKey || drKey)
        ? `${soKey}::${drKey}::${itemKey}::${prodKey}`
        : ''
    );
  }

  let dedupedRows = normalizedStage;
  let partialDedupedCount = 0;
  if (dedupePartialSo && normalizedStage.length > 1) {
    const lastIdxByKey = new Map<string, number>();
    rowDedupeKeys.forEach((k, idx) => {
      if (k) lastIdxByKey.set(k, idx);
    });
    dedupedRows = normalizedStage.filter((_, idx) => {
      const k = rowDedupeKeys[idx];
      return !k || lastIdxByKey.get(k) === idx;
    });
    partialDedupedCount = normalizedStage.length - dedupedRows.length;
  }

  const keptIds = new Set(dedupedRows.map((r) => r.id));
  const finalUnresolved = unresolvedNestleRoutes.filter((u) => keptIds.has(u.rowId));
  const finalRows = assignSalesOrderLineItems(dedupedRows);

  return {
    rows: finalRows,
    rawCount,
    keptCount: finalRows.length,
    removedZeroOrJunkCount,
    removedFullyPlannedCount,
    partialDedupedCount,
    routesFixedCount,
    datesNormalizedCount,
    unresolvedNestleRoutes: finalUnresolved,
    pendingCleanStats: {
      vbaCleaningApplied: true,
      sourceSheetName: 'Manual Sale Order Clean',
      rawRowCount: rawCount,
      deletedRowCount: removedZeroOrJunkCount + removedFullyPlannedCount,
      blockedExcludedCount,
      excludedPlantRowCount,
      partialDispatchDedupedCount: partialDedupedCount,
      keptRowCount: finalRows.length,
      autoExtractedRoutesCount: routesFixedCount,
      openMarketAssignedCount,
      unresolvedNestleRoutes: finalUnresolved,
      rawHeaders: [
        'Sales Order',
        'SO Date',
        'Item No',
        'DR Code',
        'Party Name',
        'Route',
        'Agency',
        'Material Code',
        'Open Qty',
      ],
      rawSampleRow: [],
    },
  };
}

export async function exportDailyPlanVsBillingExcel(
  report: DailyPlanVsBillingReport
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();

  const dateTag = report.dateFilter || 'ALL_DATES';
  const ws = wb.addWorksheet('Plan_vs_Billing_Daily');

  ws.mergeCells('A1:P1');
  const titleCell = ws.getCell('A1');
  titleCell.value = `DAILY DEMAND PLANNING VS ACTUAL SAP BILLING REPORT — ${
    report.dateFilter ? report.dateFilter : 'ALL DATES'
  } (Billing Eff: ${report.billingEfficiencyPct}%)`;
  titleCell.fill = solidFill('FF1E3A8A');
  titleCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.alignment = { horizontal: 'left', vertical: 'middle' };
  ws.getRow(1).height = 26;

  const headers = [
    'SR',
    'Date / Time',
    'Demand ID',
    'Vehicle No',
    'Colour',
    'Route',
    'SAP OBD No',
    'Status',
    'Order Bags',
    'Planned Bags',
    'Actual Billed Bags',
    'Variance Bags',
    'Planned MT',
    'Kanta Net MT',
    'Variance Reason',
    'Variance Note / Variant Short',
  ];

  const hdrRow = ws.getRow(2);
  headers.forEach((h, idx) => {
    const cell = hdrRow.getCell(idx + 1);
    cell.value = h;
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });
  hdrRow.height = 24;

  report.rows.forEach((r, idx) => {
    const rowIdx = idx + 3;
    const row = ws.getRow(rowIdx);
    const shortSummary =
      r.variantShortItems.length > 0
        ? `Short (${r.totalVariantShortBags}b): ${r.variantShortItems
            .map((v) => `${v.materialCode}(-${v.shortBags}b)`)
            .join(', ')}`
        : '';
    const noteText = [r.varianceNote, shortSummary].filter(Boolean).join(' | ') || '-';

    const vals = [
      idx + 1,
      formatDisplayDateTime(r.dateTime),
      r.demandId,
      r.vehicleNo,
      r.colorCode,
      r.route || 'ALL',
      r.sapObdNo || '-',
      r.isPunched ? 'SAP BILLED' : r.status,
      r.originalOrderBags,
      r.plannedBags,
      r.actualBilledBags,
      r.varianceBags,
      Number(r.plannedMt.toFixed(2)),
      Number((r.kantaNetMt || 0).toFixed(2)),
      r.varianceReason || r.inferredReason || '-',
      noteText,
    ];

    vals.forEach((v, cIdx) => {
      const colNum = cIdx + 1;
      const cell = row.getCell(colNum);
      cell.value = v;
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: colNum === 4 || colNum === 12,
        color: {
          argb:
            colNum === 12 && r.varianceBags < 0
              ? 'FFB91C1C'
              : colNum === 12 && r.varianceBags > 0
              ? 'FF15803D'
              : 'FF0F172A',
        },
      };
      cell.border = THIN_BORDER;
      if (colNum >= 9 && colNum <= 12) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 13 || colNum === 14) {
        cell.numFmt = '0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 1 || colNum === 5 || colNum === 8) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: colNum === 16 };
      }
    });
  });

  if (report.rows.length > 0) {
    const sumIdx = report.rows.length + 3;
    const sumRow = ws.getRow(sumIdx);
    sumRow.getCell(8).value = 'GRAND TOTAL';
    sumRow.getCell(9).value = {
      formula: `SUM(I3:I${sumIdx - 1})`,
      result: report.totalOriginalOrderBags,
    };
    sumRow.getCell(10).value = {
      formula: `SUM(J3:J${sumIdx - 1})`,
      result: report.totalPlannedBags,
    };
    sumRow.getCell(11).value = {
      formula: `SUM(K3:K${sumIdx - 1})`,
      result: report.totalActualBilledBags,
    };
    sumRow.getCell(12).value = {
      formula: `SUM(L3:L${sumIdx - 1})`,
      result: report.totalVarianceBags,
    };
    sumRow.getCell(13).value = {
      formula: `SUM(M3:M${sumIdx - 1})`,
      result: Number(report.totalPlannedMt.toFixed(2)),
    };
    sumRow.getCell(14).value = {
      formula: `SUM(N3:N${sumIdx - 1})`,
      result: Number(report.totalKantaNetMt.toFixed(2)),
    };
    for (let c = 1; c <= 16; c++) {
      const cell = sumRow.getCell(c);
      cell.fill = solidFill('FFE0E7FF');
      cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FF1E1B4B' } };
      cell.border = THIN_BORDER;
      if (c >= 9 && c <= 12) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (c === 13 || c === 14) {
        cell.numFmt = '0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    }
  }

  applySheetLayoutAndPrint(ws, 'daily_summary', 5, 16);

  const wsSku = wb.addWorksheet('Variant_Short_SKU');
  wsSku.mergeCells('A1:I1');
  const skuTitle = wsSku.getCell('A1');
  skuTitle.value = `DAILY VARIANT / SKU SHORTAGE BREAKDOWN — ${
    report.dateFilter ? report.dateFilter : 'ALL DATES'
  }`;
  skuTitle.fill = solidFill('FF9A3412');
  skuTitle.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  skuTitle.alignment = { horizontal: 'left', vertical: 'middle' };
  wsSku.getRow(1).height = 26;

  const skuHeaders = [
    'SR',
    'Material Code',
    'Product Description',
    'Demands',
    'Order Bags',
    'Planned Bags',
    'Actual Billed',
    'Short vs Order (Bags)',
    'FG Available / Status',
  ];
  const skuHdrRow = wsSku.getRow(2);
  skuHeaders.forEach((h, idx) => {
    const cell = skuHdrRow.getCell(idx + 1);
    cell.value = h;
    cell.fill = NAVY_HEADER_FILL;
    cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = THIN_BORDER;
  });
  skuHdrRow.height = 24;

  report.skuShorts.forEach((s, idx) => {
    const row = wsSku.getRow(idx + 3);
    const vals = [
      idx + 1,
      s.materialCode,
      s.productDescription,
      s.demandsCount,
      s.originalOrderBags,
      s.plannedBags,
      s.actualBilledBags,
      s.shortVsOrderBags,
      `${s.fgAvailable} bags (${s.statusLabel})`,
    ];
    vals.forEach((v, cIdx) => {
      const colNum = cIdx + 1;
      const cell = row.getCell(colNum);
      cell.value = v;
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: colNum === 2 || colNum === 8,
        color: { argb: colNum === 8 && s.shortVsOrderBags > 0 ? 'FFB91C1C' : 'FF0F172A' },
      };
      cell.border = THIN_BORDER;
      if (colNum >= 4 && colNum <= 8) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 1) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    });
  });

  applySheetLayoutAndPrint(wsSku, 'product_tally', 4, 15);
  await triggerWorkbookDownload(wb, `Daily_Plan_vs_Billing_${dateTag}.xlsx`);
}

export async function exportSapVl06oDateSummaryExcel(
  result: SapBillingReconcileResult,
  options?: {
    dateBuckets?: SapBillingDateBucket[];
    demandRows?: SapBillingDateDemandRow[];
    filterDesc?: string;
  }
): Promise<void> {
  const ds = result.dateSummary;
  if (!ds) return;
  const exportBuckets = options?.dateBuckets || ds.dateBuckets;
  const exportRows = options?.demandRows || ds.demandRows;
  const filterSuffix = options?.filterDesc ? ` [${options.filterDesc}]` : '';
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();

  const wsSum = wb.addWorksheet('Date_Summary_Sheet');
  wsSum.mergeCells('A1:K1');
  const tCell = wsSum.getCell('A1');
  tCell.value = `VL06O RECONCILIATION DATE SUMMARY${filterSuffix} — ${result.fileName}`;
  tCell.fill = solidFill('FF1E3A8A');
  tCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  tCell.alignment = { horizontal: 'left', vertical: 'middle' };
  wsSum.getRow(1).height = 26;

  const kpiHeaders = [
    'Bucket',
    'Dates',
    'Total Demands',
    'VL06O Matched',
    'VL06O Pending',
    'Planned Bags',
    'SAP Billed Bags',
    'Diff (Billed - Plan)',
    'Unbilled Gap',
    'Mismatch Trucks',
  ];
  const kpiHdrRow = wsSum.getRow(3);
  kpiHeaders.forEach((h, i) => {
    const c = kpiHdrRow.getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFFFFFFF' } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = THIN_BORDER;
  });
  kpiHdrRow.height = 22;

  const kpiRows: Array<[string, number, number, number, number, number, number, number, number, number]> = [
    [
      `AAJ / TODAY (${formatDisplayDate(ds.todayIso)})`,
      1,
      ds.todayBucket.totalDemands,
      ds.todayBucket.vl06oMatchedDemands,
      ds.todayBucket.vl06oPendingDemands,
      ds.todayBucket.plannedBags,
      ds.todayBucket.sapBilledBags,
      ds.todayBucket.diffBags,
      ds.todayBucket.unbilledGapBags,
      ds.todayBucket.mismatchDemands,
    ],
    [
      'BACKDATE DEMANDS (PURANI)',
      ds.backdateTotals.datesCount,
      ds.backdateTotals.totalDemands,
      ds.backdateTotals.vl06oMatchedDemands,
      ds.backdateTotals.vl06oPendingDemands,
      ds.backdateTotals.plannedBags,
      ds.backdateTotals.sapBilledBags,
      ds.backdateTotals.diffBags,
      ds.backdateTotals.unbilledGapBags,
      ds.backdateTotals.mismatchDemands,
    ],
    [
      'GRAND TOTAL',
      ds.dateBuckets.length,
      ds.grandTotals.totalDemands,
      ds.grandTotals.vl06oMatchedDemands,
      ds.grandTotals.vl06oPendingDemands,
      ds.grandTotals.plannedBags,
      ds.grandTotals.sapBilledBags,
      ds.grandTotals.diffBags,
      ds.grandTotals.unbilledGapBags,
      ds.grandTotals.mismatchDemands,
    ],
  ];

  kpiRows.forEach((vals, idx) => {
    const row = wsSum.getRow(4 + idx);
    vals.forEach((v, cIdx) => {
      const col = cIdx + 1;
      const cell = row.getCell(col);
      cell.value = v;
      cell.border = THIN_BORDER;
      cell.font = {
        name: 'Calibri',
        size: 10.5,
        bold: idx === 2 || col === 1,
        color: { argb: idx === 2 ? 'FF1E1B4B' : 'FF0F172A' },
      };
      if (idx === 2) cell.fill = solidFill('FFE0E7FF');
      else if (idx === 1) cell.fill = solidFill('FFFEF3C7');
      if (col >= 2) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    });
  });

  const recoDateLabel = formatDisplayDate(ds.recoDateIso || ds.todayIso);

  const cfStartRow = 8;
  wsSum.mergeCells(`A${cfStartRow}:J${cfStartRow}`);
  const cfTitle = wsSum.getCell(`A${cfStartRow}`);
  cfTitle.value = `TODAY OBD & CARRY-FORWARD RECONCILIATION (OBD DATE: ${recoDateLabel})`;
  cfTitle.fill = solidFill('FF065F46');
  cfTitle.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  cfTitle.alignment = { horizontal: 'left', vertical: 'middle' };

  const cfHeaders = [
    'Reconciliation Category',
    'Trucks / Demands',
    'Planned Bags',
    'SAP Billed / OBD Bags',
    'Carry-Fwd / Gap Bags',
    'Remark / Meaning',
  ];
  const cfHdrRow = wsSum.getRow(cfStartRow + 1);
  cfHeaders.forEach((h, i) => {
    const c = cfHdrRow.getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = THIN_BORDER;
  });

  const cfSummaryRows: Array<{
    vals: [string, number, number, number, number, string];
    fillHex?: string;
    bold?: boolean;
  }> = [
    {
      vals: [
        `1. Aaj Ki Demand -> Aaj Hi OBD Bani (${recoDateLabel})`,
        ds.todayObdToday.demandsCount,
        ds.todayObdToday.plannedBags,
        ds.todayObdToday.sapBilledBags,
        Math.max(0, Math.round((ds.todayObdToday.plannedBags - ds.todayObdToday.sapBilledBags) * 100) / 100),
        'Same-day planned & OBD issued today',
      ],
      fillHex: 'FFECFDF5',
    },
    {
      vals: [
        `2. Carry-Forward / Purani Demand -> OBD Aaj Bani (${recoDateLabel})`,
        ds.carryFwdObdToday.demandsCount,
        ds.carryFwdObdToday.plannedBags,
        ds.carryFwdObdToday.sapBilledBags,
        Math.max(0, Math.round((ds.carryFwdObdToday.plannedBags - ds.carryFwdObdToday.sapBilledBags) * 100) / 100),
        'Purani carry-forward demand jinka OBD aaj ki date me bana',
      ],
      fillHex: 'FFEFF6FF',
    },
    {
      vals: [
        `3. TOTAL AAJ KI DATE KA OBD OUTPUT (1 + 2)`,
        ds.totalObdToday.demandsCount,
        Math.round((ds.todayObdToday.plannedBags + ds.carryFwdObdToday.plannedBags) * 100) / 100,
        ds.totalObdToday.sapBilledBags,
        0,
        'Total trucks & bags billed in SAP today',
      ],
      fillHex: 'FFD1FAE5',
      bold: true,
    },
    {
      vals: [
        `4. Aaj Ki Baki Demand -> Next-Day Carry Forward`,
        ds.carryFwdNextDay.demandsCount,
        ds.carryFwdNextDay.plannedBags,
        0,
        ds.carryFwdNextDay.unbilledGapBags,
        `Unbilled today (${ds.carryFwdNextDay.partialCutBags} short-cut bags included)`,
      ],
      fillHex: 'FFFEF3C7',
    },
  ];

  cfSummaryRows.forEach((entry, idx) => {
    const r = wsSum.getRow(cfStartRow + 2 + idx);
    entry.vals.forEach((v, cIdx) => {
      const col = cIdx + 1;
      const cell = r.getCell(col);
      cell.value = v;
      cell.border = THIN_BORDER;
      cell.font = { name: 'Calibri', size: 10, bold: Boolean(entry.bold || col === 1) };
      if (entry.fillHex) cell.fill = solidFill(entry.fillHex);
      if (col >= 2 && col <= 5) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    });
  });

  const bucketStartRow = cfStartRow + 7;
  wsSum.mergeCells(`A${bucketStartRow}:K${bucketStartRow}`);
  const bTitle = wsSum.getCell(`A${bucketStartRow}`);
  bTitle.value = `DATE-WISE BREAKDOWN${filterSuffix}`;
  bTitle.fill = solidFill('FF0F172A');
  bTitle.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  bTitle.alignment = { horizontal: 'left', vertical: 'middle' };

  const bHeaders = [
    'Demand Date',
    'Category',
    'Demands',
    'VL06O Matched',
    'Prior OBD Done',
    'Still Pending',
    'Planned Bags',
    'SAP Billed Bags',
    'Diff Bags',
    'Unbilled Gap',
    'Mismatch Trucks',
  ];
  const bHdrRow = wsSum.getRow(bucketStartRow + 1);
  bHeaders.forEach((h, i) => {
    const c = bHdrRow.getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = THIN_BORDER;
  });

  exportBuckets.forEach((bk, idx) => {
    const r = wsSum.getRow(bucketStartRow + 2 + idx);
    const vals = [
      formatDisplayDate(bk.dateIso),
      bk.isToday ? 'TODAY' : bk.isBackdate ? 'BACKDATE' : 'OTHER',
      bk.totalDemands,
      bk.vl06oMatchedDemands,
      bk.priorObdDemands || 0,
      bk.vl06oPendingDemands,
      bk.plannedBags,
      bk.sapBilledBags,
      bk.diffBags,
      bk.unbilledGapBags,
      bk.mismatchDemands,
    ];
    vals.forEach((v, cIdx) => {
      const col = cIdx + 1;
      const cell = r.getCell(col);
      cell.value = v;
      cell.border = THIN_BORDER;
      cell.font = { name: 'Calibri', size: 10, bold: col <= 2 };
      if (bk.isBackdate) cell.fill = solidFill('FFFFFBEB');
      if (col >= 3) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      }
    });
  });

  applySheetLayoutAndPrint(wsSum, 'daily_summary', 4, 10);

  const recoCatLabel = (cat?: string) => {
    switch (cat) {
      case 'TODAY_OBD_TODAY':
        return 'Aaj Demand -> Aaj OBD';
      case 'CARRY_FWD_OBD_TODAY':
        return 'Carry-Fwd -> OBD Aaj Bani';
      case 'CARRY_FWD_NEXT_DAY':
        return 'Carry-Fwd Next Day';
      case 'OLDER_OBD_EARLIER':
        return 'Purana OBD Earlier';
      case 'OLDER_STILL_OPEN':
        return 'Purani Demand Open';
      case 'SAP_OBD_ABSENT_IN_FILE':
        return 'Absent in Latest VL06O';
      default:
        return '-';
    }
  };

  const wsTrucks = wb.addWorksheet('Truck_Date_Reco');
  wsTrucks.mergeCells('A1:O1');
  const ttCell = wsTrucks.getCell('A1');
  ttCell.value = `TRUCK-WISE VL06O & CARRY-FORWARD SHEET (OBD DATE: ${recoDateLabel}${filterSuffix}) — ${exportRows.length} DEMAND(S)`;
  ttCell.fill = solidFill('FF1E3A8A');
  ttCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  wsTrucks.getRow(1).height = 26;

  const tHeaders = [
    'SR',
    'Demand ID',
    'Demand Date',
    'Type',
    'Gaadi No',
    'Colour',
    'Route',
    'Status',
    'SAP OBD(s)',
    'OBD Date',
    'Reco Category',
    'Planned Bags',
    'SAP Billed Bags',
    'Diff Bags',
    'Unbilled Gap',
  ];
  const tHdrRow = wsTrucks.getRow(2);
  tHeaders.forEach((h, i) => {
    const c = tHdrRow.getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = THIN_BORDER;
  });

  exportRows.forEach((dr, idx) => {
    const row = wsTrucks.getRow(idx + 3);
    const obdText = dr.suggestedObdNos.join(', ') || dr.existingObdNo || '-';
    const stText = dr.vl06oMatched
      ? dr.hasMismatch
        ? 'QTY MISMATCH'
        : 'VL06O MATCHED'
      : dr.sapAutoObdAbsent
      ? 'ABSENT IN FILE'
      : dr.alreadyObdEarlier
      ? 'OBD DONE (PRIOR)'
      : dr.obdPunchedNotInFile
      ? 'OBD PUNCHED'
      : 'VL06O PENDING';
    const vals = [
      idx + 1,
      dr.demandId,
      formatDisplayDate(dr.demandDateIso),
      dr.isToday ? 'TODAY' : dr.isBackdate ? 'BACKDATE' : 'OTHER',
      dr.vehicleNo,
      dr.colorCode,
      dr.route || 'ALL',
      stText,
      obdText,
      dr.obdDateIso ? formatDisplayDate(dr.obdDateIso) : '-',
      recoCatLabel(dr.recoCategory),
      dr.plannedBags,
      dr.sapBilledBags,
      dr.diffBags,
      dr.unbilledGapBags,
    ];
    vals.forEach((v, cIdx) => {
      const col = cIdx + 1;
      const cell = row.getCell(col);
      cell.value = v;
      cell.border = THIN_BORDER;
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: col === 4 || col === 5 || col === 11 || col === 14,
        color: {
          argb:
            col === 14 && dr.diffBags < 0
              ? 'FFB91C1C'
              : col === 8 && !dr.vl06oMatched && dr.alreadyObdEarlier
              ? 'FF0F766E'
              : col === 8 && !dr.vl06oMatched
              ? 'FFB45309'
              : col === 11 && dr.recoCategory === 'CARRY_FWD_OBD_TODAY'
              ? 'FF1D4ED8'
              : 'FF0F172A',
        },
      };
      if (dr.recoCategory === 'CARRY_FWD_OBD_TODAY') cell.fill = solidFill('FFEFF6FF');
      else if (dr.alreadyObdEarlier) cell.fill = solidFill('FFF8FAFC');
      else if (dr.isBackdate) cell.fill = solidFill('FFFFFBEB');
      if (col >= 12) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (col === 1 || col === 3 || col === 4 || col === 6 || col === 10) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    });
  });

  applySheetLayoutAndPrint(wsTrucks, 'daily_summary', 4, 15);

  const wsMis = wb.addWorksheet('Qty_Mismatches');
  wsMis.mergeCells('A1:J1');
  const mTitle = wsMis.getCell('A1');
  mTitle.value = `LINE-ITEM QTY MISMATCHES — ${result.mismatches.length} LINE(S)`;
  mTitle.fill = solidFill('FF991B1B');
  mTitle.font = { name: 'Calibri', size: 12.5, bold: true, color: { argb: 'FFFFFFFF' } };
  const mHeaders = [
    'Demand ID',
    'Demand Date',
    'Gaadi No',
    'Sales Order',
    'DR Code',
    'Party Name',
    'Material',
    'Planned Qty',
    'SAP Billed Qty',
    'Diff Qty',
  ];
  const mHdrRow = wsMis.getRow(2);
  mHeaders.forEach((h, i) => {
    const c = mHdrRow.getCell(i + 1);
    c.value = h;
    c.fill = NAVY_HEADER_FILL;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = THIN_BORDER;
  });
  result.mismatches.forEach((mm, idx) => {
    const row = wsMis.getRow(idx + 3);
    const vals = [
      mm.demandId,
      mm.demandDateIso ? formatDisplayDate(mm.demandDateIso) : '-',
      mm.vehicleNo,
      mm.salesOrder,
      mm.drCode,
      mm.partyName,
      `${mm.productDescription} (${mm.materialCode})`,
      mm.plannedQty,
      mm.sapBilledQty,
      mm.diffQty,
    ];
    vals.forEach((v, cIdx) => {
      const col = cIdx + 1;
      const cell = row.getCell(col);
      cell.value = v;
      cell.border = THIN_BORDER;
      cell.font = { name: 'Calibri', size: 10 };
      if (col >= 8) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    });
  });

  applySheetLayoutAndPrint(wsMis, 'daily_summary', 4, 10);

  if (result.lineAuditRows && result.lineAuditRows.length > 0) {
    const wsAudit = wb.addWorksheet('Line_By_Line_Audit');
    wsAudit.mergeCells('A1:P1');
    const aTitle = wsAudit.getCell('A1');
    aTitle.value = `LINE-BY-LINE DEMAND VS OBD RECONCILIATION AUDIT — ${result.lineAuditRows.length} LINE(S)`;
    aTitle.fill = solidFill('FF581C87');
    aTitle.font = { name: 'Calibri', size: 12.5, bold: true, color: { argb: 'FFFFFFFF' } };
    wsAudit.getRow(1).height = 24;

    const aHeaders = [
      'SR',
      'Audit Status',
      'Demand ID',
      'Colour',
      'Date',
      'Demand Gaadi',
      'SAP Gaadi',
      'Sales Order',
      'DR Code',
      'Party Name',
      'Planned SKU',
      'SAP SKU',
      'Planned Qty',
      'SAP Billed Qty',
      'Diff Qty',
      'OBD No(s)',
      'Excel Rows',
      'Diagnosis / Error Reason',
    ];
    wsAudit.unMergeCells('A1:P1');
    wsAudit.mergeCells('A1:R1');
    const aHdrRow = wsAudit.getRow(2);
    aHeaders.forEach((h, i) => {
      const c = aHdrRow.getCell(i + 1);
      c.value = h;
      c.fill = NAVY_HEADER_FILL;
      c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      c.alignment = { horizontal: 'center', vertical: 'middle' };
      c.border = THIN_BORDER;
    });

    result.lineAuditRows.forEach((ar, idx) => {
      const row = wsAudit.getRow(idx + 3);
      const vals = [
        idx + 1,
        ar.auditStatus,
        ar.demandId || 'UNPLANNED',
        ar.colorCode || '-',
        ar.demandDateIso ? formatDisplayDate(ar.demandDateIso) : '-',
        ar.vehicleNo || '-',
        ar.sapVehicleNo || '-',
        ar.salesOrder || '-',
        ar.drCode || '-',
        ar.partyName || '-',
        ar.materialCode || '-',
        ar.sapMaterialCode || '-',
        ar.plannedQty,
        ar.sapBilledQty,
        ar.diffQty,
        ar.obdNo || '-',
        ar.matchedRowDetails || '-',
        ar.diagnosisReason,
      ];
      vals.forEach((v, cIdx) => {
        const col = cIdx + 1;
        const cell = row.getCell(col);
        cell.value = v;
        cell.border = THIN_BORDER;
        cell.font = { name: 'Calibri', size: 10, bold: col === 2 || col === 15 };
        if (ar.isIssue) {
          cell.fill = solidFill(ar.auditStatus === 'EXTRA_UNPLANNED_SAP' ? 'FFFAF5FF' : 'FFFFF1F2');
        }
        if (col >= 13 && col <= 15) {
          cell.numFmt = '#,##0';
          cell.alignment = { horizontal: 'right', vertical: 'middle' };
        } else if (col === 1 || col === 4 || col === 5) {
          cell.alignment = { horizontal: 'center', vertical: 'middle' };
        } else {
          cell.alignment = { horizontal: 'left', vertical: 'middle' };
        }
      });
    });

    applySheetLayoutAndPrint(wsAudit, 'daily_summary', 4, 18);
  }

  await triggerWorkbookDownload(wb, `VL06O_Date_Reco_${ds.todayIso}.xlsx`);
}
