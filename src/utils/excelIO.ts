import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import {
  ArchiveRecord,
  CleanedOrderRow,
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
  ProductTallyRow,
  RemainingBalanceRow,
  RouteMaterialSummary,
  RouteOverviewSummary,
  RoutePlanLine,
  RowWiseDemandLine,
  SapBillingExcelLine,
  SapPunchLine,
  SheetTabId,
  VehicleSummaryRow,
} from '../types/demand';
import { getDemandColorHexTheme, SHEET_TAB_ARGB } from './colorEngine';
import { generateDemandDownloadQr } from './demandQr';
import {
  buildAllIndividualMatrices,
  buildAllMergedMatrix,
  buildDailyDispatchRegister,
  buildDailyVehicleSummary,
  buildPartialReducedMaterialRows,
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
  extractAgency,
  formatDispatchChannelLabel,
  formatDisplayDate,
  formatDisplayDateTime,
  localDateIso,
  lookupPartyMeta,
  lookupProductDescription,
  normalizeDateIso,
  normalizeSkuKey,
  parseFlexibleDateTimeMs,
} from './demandEngine';

const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FF475569' } },
  left: { style: 'thin', color: { argb: 'FF475569' } },
  bottom: { style: 'thin', color: { argb: 'FF475569' } },
  right: { style: 'thin', color: { argb: 'FF475569' } },
};

const NAVY_HEADER_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FF1F4E78' },
};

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
  matrix: DemandMatrixData,
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[] = [],
  logisticsMeta?: DemandLogisticsMeta,
  defaultBagWeightKg = 50
): { endRow: number; headerProdRow: number } {
  const theme = getDemandColorHexTheme(matrix.colorCode);
  const overMap = computeOverOpenQtyMap(matrix, cleanedData, archive);
  const weightStats = computeMatrixWeightSummary(
    matrix,
    defaultBagWeightKg,
    logisticsMeta?.truckCapacityMt || 0
  );

  const pCount = matrix.products.length;
  const totalCol = 8 + pCount;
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
  if (alertCol >= 10) {
    rMeta1.getCell(9).value = 'EST. WEIGHT:';
    rMeta1.getCell(10).value = `${weightStats.totalMt.toFixed(2)} MT${
      weightStats.capacityMt > 0 ? ` / ${weightStats.capacityMt} MT` : ''
    }`;
  }
  for (let c = 1; c <= Math.max(8, Math.min(alertCol, 10)); c++) {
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
    const gpCell = rMeta2.getCell(8);
    gpCell.value = gateParts.join(' | ');
    gpCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E293B' } };
  }

  // Row startRow + 2: Material Codes
  const hdrMatRow = startRow + 2;
  const rMat = ws.getRow(hdrMatRow);
  rMat.getCell(7).value = 'MATERIAL CODE ->';
  matrix.products.forEach((p, idx) => {
    rMat.getCell(8 + idx).value = p.materialCode;
  });
  for (let c = 1; c <= alertCol; c++) {
    const cell = rMat.getCell(c);
    cell.fill = solidFill(theme.rowFillArgb);
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: theme.rowFontArgb } };
    cell.alignment = { horizontal: c === 7 ? 'right' : 'center', vertical: 'middle' };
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
    'Farmer / Party Name',
  ];
  fixedHeaders.forEach((h, idx) => {
    rHdr.getCell(1 + idx).value = h;
  });
  matrix.products.forEach((p, idx) => {
    rHdr.getCell(8 + idx).value = p.productDescription;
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
    xRow.getCell(7).value = row.partyName;

    let rowSum = 0;
    matrix.products.forEach((prod, pIdx) => {
      const q = Number(row.quantities[prod.key]) || 0;
      rowSum += q;
      colSums[pIdx] += q;
      if (q > 0) {
        xRow.getCell(8 + pIdx).value = q;
      }
      xRow.getCell(8 + pIdx).numFmt = '0';
    });
    grandTotal += rowSum;

    // Live Excel =SUM(...) formula for row TOTAL (guarded when pCount === 0)
    const totalCell = xRow.getCell(totalCol);
    if (pCount > 0) {
      const firstProdLetter = colIndexToLetter(8);
      const lastProdLetter = colIndexToLetter(8 + pCount - 1);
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
      if (c === 1 || c === 3 || c === 4) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (c >= 8 && c <= totalCol) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    }

    // Over Open Qty Crimson Cell Highlight + Excel Comment
    matrix.products.forEach((prod, pIdx) => {
      const overInfo = overMap.get(`${rIdx}::${prod.key}`);
      if (overInfo) {
        const cell = xRow.getCell(8 + pIdx);
        cell.fill = CRIMSON_FILL;
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF9C0006' } };
        cell.note = `OVER OPEN QTY! Demand: ${overInfo.demandQty} | Cleaned_Data Open Qty: ${overInfo.openAvail}`;
      }
    });
  });

  // Bottom TOTAL Row with Live =SUM(...) Formulas + Merged A..G
  const hasDataRows = matrix.rows.length > 0;
  const lastDataRow = firstDataRow + matrix.rows.length - 1;
  const sumRowIdx = hasDataRows ? lastDataRow + 1 : firstDataRow;
  const rSum = ws.getRow(sumRowIdx);
  rSum.getCell(1).value = 'TOTAL';
  ws.mergeCells(sumRowIdx, 1, sumRowIdx, 7);
  rSum.getCell(1).alignment = { horizontal: 'right', vertical: 'middle' };

  matrix.products.forEach((_, pIdx) => {
    const colIdx = 8 + pIdx;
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
    'Material Code',
    'Product Description',
    'Dispatch Qty',
    'Channel / Market',
    'POS Code',
  ];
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
      l.materialCode,
      l.productDescription,
      l.dispatchQty,
      formatDispatchChannelLabel(l.channel, l.posCode),
      l.posCode || '',
    ]);
    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
      if (colNum === 9) {
        cell.numFmt = '0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });
  });

  if (lines.length > 0) {
    const sumRowIdx = lines.length + 2;
    const sumRow = ws.getRow(sumRowIdx);
    sumRow.getCell(8).value = 'TOTAL QTY';
    sumRow.getCell(9).value = {
      formula: `SUM(I2:I${sumRowIdx - 1})`,
      result: totalQty,
    };
    sumRow.getCell(9).numFmt = '0';
    for (let c = 1; c <= 11; c++) {
      const cell = sumRow.getCell(c);
      cell.fill = solidFill('FFF1F5F9');
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
      if (c === 8 || c === 9) {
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
    'Farmer / Party Name',
    'Material Code',
    'Product Description',
    'Dispatch Qty',
    'Status',
    'SAP OBD / Billing No',
    'Channel / Market',
    'POS Code',
  ];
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
        bold: colNum === 2 || colNum === 5 || colNum === 13,
        color: { argb: theme.rowFontArgb },
      };
      cell.border = THIN_BORDER;
      if (colNum === 1 || colNum === 6 || colNum === 7) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (colNum === 13) {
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
    sumRow.getCell(12).value = 'TOTAL QTY';
    sumRow.getCell(13).value = {
      formula: `SUM(M2:M${sumRowIdx - 1})`,
      result: totalQty,
    };
    sumRow.getCell(13).numFmt = '0';
    for (let c = 1; c <= 17; c++) {
      const cell = sumRow.getCell(c);
      cell.fill = solidFill('FFE6F4F1');
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.border = THIN_BORDER;
      if (c === 12 || c === 13) {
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
    });
  });

  applySheetLayoutAndPrint(ws, 'cleaned_data', 0, 18);
}

function addQuickInputSheet(
  wb: ExcelJS.Workbook,
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[],
  quickInput?: { vehicleNo: string; rawParties: string; routeFilter: string }
) {
  const ws = wb.addWorksheet('Quick_Input');
  const labels = ['Gaadi Number:', 'Parties (Typed Order):', 'Route (Optional):'];
  const values = [
    quickInput?.vehicleNo || '',
    quickInput?.rawParties || '',
    quickInput?.routeFilter || '',
  ];

  labels.forEach((lbl, idx) => {
    const row = ws.getRow(idx + 1);
    const labelCell = row.getCell(1);
    const valCell = row.getCell(2);
    labelCell.value = lbl;
    labelCell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
    labelCell.fill = solidFill('FFD9E1F2');
    labelCell.border = THIN_BORDER;
    labelCell.alignment = { horizontal: 'left', vertical: 'middle' };

    valCell.value = values[idx];
    valCell.font = { name: 'Calibri', size: 11, color: { argb: 'FF0F172A' } };
    valCell.fill = solidFill('FFFFFCDC');
    valCell.border = THIN_BORDER;
    valCell.alignment = { wrapText: true, vertical: 'middle' };
    valCell.numFmt = '@';
  });

  // Live Dashboard KPI Box (A5:B9 — mirrors GaadiDispatch Web App KPI strip)
  const totalSapOpen = cleanedData.reduce((sum, r) => sum + (Number(r.openQuantity) || 0), 0);
  const totalArchivedQty = archive.reduce((sum, r) => sum + (Number(r.qty) || 0), 0);

  ws.mergeCells('A5:B5');
  const kpiHdr = ws.getCell('A5');
  kpiHdr.value = 'LIVE DISPATCH SUMMARY';
  kpiHdr.fill = NAVY_HEADER_FILL;
  kpiHdr.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  kpiHdr.alignment = { horizontal: 'center', vertical: 'middle' };
  kpiHdr.border = THIN_BORDER;
  ws.getCell('B5').border = THIN_BORDER;

  const kpiRows: Array<{ label: string; formula: string; result: number }> = [
    {
      label: 'SAP Open Qty (Cleaned_Data):',
      formula: 'IFERROR(SUM(Cleaned_Data!H:H),0)',
      result: totalSapOpen,
    },
    {
      label: 'Archived Planned Qty:',
      formula: 'IFERROR(SUM(Demand_Archive!K:K),0)',
      result: totalArchivedQty,
    },
    {
      label: 'Archived Material Lines:',
      formula: 'IFERROR(MAX(0,COUNTA(Demand_Archive!A:A)-1),0)',
      result: archive.length,
    },
    {
      label: 'Pending Order Lines:',
      formula: 'IFERROR(MAX(0,COUNTA(Cleaned_Data!A:A)-1),0)',
      result: cleanedData.length,
    },
  ];

  kpiRows.forEach((item, idx) => {
    const rNum = 6 + idx;
    const cLabel = ws.getCell(rNum, 1);
    const cVal = ws.getCell(rNum, 2);
    cLabel.value = item.label;
    cLabel.fill = solidFill('FFF1F5F9');
    cLabel.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cLabel.border = THIN_BORDER;
    cLabel.alignment = { horizontal: 'left', vertical: 'middle' };

    cVal.value = { formula: item.formula, result: item.result };
    cVal.numFmt = '#,##0';
    cVal.fill = solidFill('FFFFFFFF');
    cVal.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1D4ED8' } };
    cVal.border = THIN_BORDER;
    cVal.alignment = { horizontal: 'right', vertical: 'middle' };
  });

  // Quick Macro Activation Note (A11:B12)
  ws.mergeCells('A11:B12');
  const noteCell = ws.getCell('A11');
  noteCell.value =
    'CLICKABLE MACROS SETUP: Open VBA_Macro_Setup tab -> Import the 4 .bas modules (Mod1..Mod4) or Paste Mod 1..4 -> Run Setup_Demand_System (Alt+F8) to activate all 20 clickable buttons in Columns D-E & G-H.';
  noteCell.fill = solidFill('FFEFF6FF');
  noteCell.font = { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF1E3A8A' } };
  noteCell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'left' };
  noteCell.border = THIN_BORDER;
  ws.getCell('B11').border = THIN_BORDER;
  ws.getCell('A12').border = THIN_BORDER;
  ws.getCell('B12').border = THIN_BORDER;

  // 20 Command Slots (D1:E12 & G1:H8 — exact slots where Setup_Demand_System places buttons)
  const coreButtons = [
    ['1. Generate Demand', 'Run_Demand_In_Typed_Sequence'],
    ['2. Save Edited Demand', 'Save_Current_Demand_Record'],
    ['3. Preview Saved Demand', 'Preview_Saved_Demand'],
    ['4. SAP Punch List', 'Export_SAP_Punch_List'],
    ['5. Backup Archive', 'Backup_Demand_Archive'],
    ['6. Deduct Archived Qty', 'Deduct_Archived_From_Cleaned'],
    ['7. Delete Demand & Sync', 'Delete_Demand_And_Sync'],
    ['8. Daily Summary & Clear', 'Daily_Summary_And_Clear'],
    ['9. Mark SAP OBD / Punched', 'Mark_SAP_OBD_Punched'],
    ['10. Remaining Balance', 'Check_Remaining_Open_Balance'],
    ['11. Import Pending File', 'Import_Pending_Order_File'],
    ['12. Apply All & Sync Everything', 'Apply_All_Logic_And_Sync_Everything'],
  ];

  coreButtons.forEach(([label, macro], idx) => {
    const r = idx + 1;
    const c1 = ws.getCell(r, 4);
    const c2 = ws.getCell(r, 5);
    c1.value = label;
    c2.value = macro;
    c1.fill = solidFill('FFE2E8F0');
    c1.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    c1.border = THIN_BORDER;
    c1.alignment = { horizontal: 'left', vertical: 'middle' };
    c2.fill = solidFill('FFF8FAFC');
    c2.font = { name: 'Consolas', size: 9, color: { argb: 'FF475569' } };
    c2.border = THIN_BORDER;
    c2.alignment = { horizontal: 'left', vertical: 'middle' };
  });

  const extraButtons = [
    ['13. Row-Wise Demand Sheet', 'Build_Row_Wise_Demand_Sheet'],
    ['14. Add Party to Active Truck', 'Add_Party_To_Current_Demand'],
    ['15. Change Gaadi No & Sync', 'Change_Vehicle_No_Current_Demand'],
    ['16. Delete Selected Row / Col', 'Delete_Selected_Row_Or_Column_And_Sync'],
    ['17. Split Selected Rows to Truck', 'Split_Selected_Rows_To_New_Truck'],
    ['18. Start New Day (Backup & Clear)', 'Start_New_Day_With_Auto_Backup'],
    ['19. Manual / POS / Open Market Add', 'Add_Manual_Demand_Line'],
    ['20. Route-Wise FG Plan & Sheets', 'Build_Route_Wise_FG_Plans'],
  ];

  extraButtons.forEach(([label, macro], idx) => {
    const r = idx + 1;
    const c1 = ws.getCell(r, 7);
    const c2 = ws.getCell(r, 8);
    c1.value = label;
    c2.value = macro;
    c1.fill = solidFill(idx === 7 ? 'FFE0F2FE' : 'FFCCFBF1');
    c1.font = { name: 'Calibri', size: 10, bold: true, color: { argb: idx === 7 ? 'FF0369A1' : 'FF115E59' } };
    c1.border = THIN_BORDER;
    c1.alignment = { horizontal: 'left', vertical: 'middle' };
    c2.fill = solidFill(idx === 7 ? 'FFF0F9FF' : 'FFF0FDFA');
    c2.font = { name: 'Consolas', size: 9, color: { argb: idx === 7 ? 'FF0284C7' : 'FF0F766E' } };
    c2.border = THIN_BORDER;
    c2.alignment = { horizontal: 'left', vertical: 'middle' };
  });

  applySheetLayoutAndPrint(ws, 'quick_input', 0, 22);
  ws.getColumn(1).width = 30;
  ws.getColumn(2).width = 48;
  ws.getColumn(3).width = 4;
  ws.getColumn(4).width = 32;
  ws.getColumn(5).width = 38;
  ws.getColumn(6).width = 4;
  ws.getColumn(7).width = 36;
  ws.getColumn(8).width = 42;
  ws.getRow(2).height = 42;
  ws.getRow(11).height = 24;
  ws.getRow(12).height = 24;
}

function addVbaSetupGuideSheet(wb: ExcelJS.Workbook) {
  const ws = wb.addWorksheet('VBA_Macro_Setup');
  ws.properties.tabColor = { argb: 'FF334155' };

  ws.mergeCells('A1:D1');
  const title = ws.getCell('A1');
  title.value = 'GAADIDISPATCH V17 — EXCEL CLICKABLE MACRO SETUP GUIDE (20 WORKING MACROS)';
  title.fill = NAVY_HEADER_FILL;
  title.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  title.alignment = { horizontal: 'left', vertical: 'middle' };
  ws.getRow(1).height = 28;

  const steps: Array<[string, string, string]> = [
    [
      'STEP 1',
      'Open this Workbook in Desktop Excel',
      'Is downloaded .xlsx file ko Microsoft Excel (Windows/Mac) mein kholein.',
    ],
    [
      'STEP 2',
      'Import 4 .bas Files OR Paste Mod 1..4',
      'Alt + F11 dabayein -> File -> Import File se 4 .bas files (Mod1 Core, Mod2 Ops, Mod3 Render, Mod4 Engine) import karein YA Insert -> Module 4 baar karke Copy Mod 1..4 paste karein.',
    ],
    [
      'STEP 3',
      'Create All 20 Clickable Buttons',
      'Excel mein Alt + F8 dabayein -> "Setup_Demand_System" select karke Run dabayein. Quick_Input par saare 20 clickable macro buttons aur live formulas ban jayenge!',
    ],
    [
      'STEP 4',
      'Save As Macro-Enabled (.xlsm)',
      'File -> Save As -> File Type: "Excel Macro-Enabled Workbook (*.xlsm)" choose karke save kar lein. Ab roz sirf buttons click karke kaam karein!',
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
    row.height = 34;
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
    [12, '12. Apply All & Sync Everything', 'Apply_All_Logic_And_Sync_Everything', 'Normalizes unique Colour Codes & syncs all 10 sheets + B&W print'],
    [13, '13. Row-Wise Demand Sheet', 'Build_Row_Wise_Demand_Sheet', 'Builds colour-coded Demand_Row_Wise sheet with live =SUM()'],
    [14, '14. Add Party to Active Truck', 'Add_Party_To_Current_Demand', 'Appends unplanned party/agency directly into active Demand_View'],
    [15, '15. Change Gaadi No & Sync', 'Change_Vehicle_No_Current_Demand', 'Renames Vehicle No across Demand_View, Archive & all sheets'],
    [16, '16. Delete Selected Row / Col', 'Delete_Selected_Row_Or_Column_And_Sync', 'Deletes selected party row or material column in Demand_View & syncs'],
    [17, '17. Split Selected Rows to Truck', 'Split_Selected_Rows_To_New_Truck', 'Moves selected rows onto a brand-new Gaadi with a unique CLR-xxx colour'],
    [18, '18. Start New Day (Backup & Clear)', 'Start_New_Day_With_Auto_Backup', 'Auto-backs up today Archive first, then clears for next day dispatch'],
    [19, '19. Manual / POS / Open Market Add', 'Add_Manual_Demand_Line', 'Adds manual order (DR Code, AG, SO, Product Code auto-desc from Cleaned_Data, Qty, POS/Open Market) to active or new demand'],
    [20, '20. Route-Wise FG Plan & Sheets', 'Build_Route_Wise_FG_Plans', 'Builds Route_Summary & creates a dedicated Route_<Route> sheet per route based on FG_Stock_Master'],
  ];

  macroIndex.forEach(([num, label, macro, desc], idx) => {
    const r = 10 + idx;
    const row = ws.getRow(r);
    row.getCell(1).value = num;
    row.getCell(2).value = label;
    row.getCell(3).value = macro;
    row.getCell(4).value = desc;

    const bg = num >= 13 ? 'FFF0FDFA' : idx % 2 === 0 ? 'FFFFFFFF' : 'FFF8FAFC';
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
function findHeaderIndex(headers: string[], candidates: string[], fallback: number): number {
  const normalizedHeaders = headers.map((h) => String(h || '').trim().toLowerCase());
  for (const cand of candidates) {
    const idx = normalizedHeaders.indexOf(cand.toLowerCase());
    if (idx !== -1) return idx;
  }
  for (const cand of candidates) {
    const idx = normalizedHeaders.findIndex((h) => h.includes(cand.toLowerCase()));
    if (idx !== -1) return idx;
  }
  return fallback < headers.length ? fallback : -1;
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

export async function parsePendingOrderFile(file: File): Promise<{
  rows: CleanedOrderRow[];
  fileName: string;
  detectedColumns: string[];
  posRowCount: number;
}> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) {
    throw new Error('Selected file has no worksheets.');
  }

  const sheet = workbook.Sheets[firstSheetName];
  const rawGrid = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
  if (rawGrid.length < 2) {
    throw new Error('No pending order rows found in the selected file.');
  }

  const headers = (rawGrid[0] as unknown[]).map((h) => String(h || '').trim());

  const colSO = findHeaderIndex(headers, ['Sales Order', 'SO', 'Sales Document'], 3);
  const colDR = findHeaderIndex(headers, ['Sold-to Party', 'DR Code', 'Sold-to', 'Customer'], 17);
  const colParty = findHeaderIndex(
    headers,
    [
      'Sold to Party Name',
      'Sold-to Party Name',
      'Party Name',
      'Farmer / Party Name',
      'Customer Name',
    ],
    18
  );
  const colRoute = findHeaderIndex(headers, ['Route', 'Route Code'], 19);
  const colAgency = findHeaderIndex(headers, ['Agency', 'AG No', 'Agency No'], 20);
  const colProdCode = findHeaderIndex(headers, ['Product', 'Material Code', 'Material', 'SKU'], 31);
  const colProdDesc = findHeaderIndex(
    headers,
    ['Product Description', 'Material Description', 'Description'],
    32
  );
  const colOpenQty = findHeaderIndex(
    headers,
    ['Open Quantity', 'Open Qty', 'Pending Qty', 'Order Quantity', 'Quantity', 'Qty'],
    61
  );
  const colChannel = findHeaderIndex(
    headers,
    ['Channel', 'Channel / Market', 'Market Type', 'Order Type', 'Plan Mode'],
    9999
  );
  const colOrderDate = findHeaderIndex(
    headers,
    [
      'Order Date',
      'Document Date',
      'Doc. Date',
      'Doc Date',
      'Created On',
      'PO Date',
      'Req. Delivery Date',
      'Booking Date',
    ],
    9999
  );
  const colDistChannel = findHeaderIndex(
    headers,
    [
      'Distribution Channel',
      'Dist. Channel',
      'Dist Channel',
      'Distr. Chan',
      'Sales Channel',
      'Division',
    ],
    9999
  );
  // Support explicit POS headers as well as SAP Column AA (0-indexed column 26)
  const colPosCode = findHeaderIndex(
    headers,
    [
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
    ],
    26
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

  if (colDR === -1 || colOpenQty === -1) {
    throw new Error(
      'Required columns ("Sold-to Party" / "DR Code" and "Open Quantity") could not be detected. Download the template to check column headers.'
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

  const rows: CleanedOrderRow[] = [];
  for (let r = 1; r < rawGrid.length; r++) {
    const line = rawGrid[r] as unknown[];
    if (!line || line.length === 0) continue;

    const rawDrCell = cleanImportTokenCell(line[colDR]).toUpperCase();
    const rawColAA = line.length > 26 ? cleanImportTokenCell(line[26]).toUpperCase() : '';
    const rawColAB = line.length > 27 ? cleanImportTokenCell(line[27]) : '';
    const rawPartyS = colParty >= 0 ? cleanImportTokenCell(line[colParty]) : '';
    const hasExplicitPosHeader =
      colPosCode >= 0 && headers[colPosCode]?.toLowerCase().includes('pos');
    const rawPosCol = colPosCode >= 0 ? cleanImportTokenCell(line[colPosCode]).toUpperCase() : '';

    // User SAP layout: Column AA holds DR / POS Code; Column AB holds matching Party Name (fallback to Col R/S)
    const drCode = (rawColAA || rawDrCell || rawPosCol).toUpperCase();
    const altDrCode = rawDrCell && rawDrCell !== drCode ? rawDrCell : undefined;
    const partyName = rawColAB || rawPartyS;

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
    const aaIsPos = /^POS[\s\-_]*[A-Z0-9]+/i.test(rawColAA) ? rawColAA : '';
    const posCode =
      explicitPosVal && aaIsPos && explicitPosVal !== aaIsPos
        ? `${explicitPosVal} / ${aaIsPos}`
        : explicitPosVal || aaIsPos;

    const salesOrder = colSO >= 0 ? cleanImportTokenCell(line[colSO]) : '';
    const route = colRoute >= 0 ? cleanImportTokenCell(line[colRoute]) : '';
    const agency = colAgency >= 0 ? cleanImportTokenCell(line[colAgency]) : '';
    const productCode = colProdCode >= 0 ? cleanImportTokenCell(line[colProdCode]) : '';
    const productDescription =
      (colProdDesc >= 0 ? String(line[colProdDesc] ?? '').trim() : '') || productCode;
    const rawQty = Number(String(line[colOpenQty] ?? '0').replace(/,/g, ''));
    const openQuantity = Number.isNaN(rawQty) || rawQty < 0 ? 0 : rawQty;
    const explicitChannel =
      colChannel >= 0 ? parseDispatchChannelText(String(line[colChannel] ?? '')) : undefined;
    const looksLikePosValue =
      /\bPOS[\s\-_]*\d+/i.test(posCode) ||
      posCode.startsWith('POS') ||
      drCode.startsWith('POS');
    const resolvedChannel = explicitChannel || (looksLikePosValue ? 'POS' : undefined);
    const parsedOrderDate = colOrderDate >= 0 ? parseImportedDateCell(line[colOrderDate]) : '';
    const parsedDistChannel =
      colDistChannel >= 0 ? cleanImportTokenCell(line[colDistChannel]) : '';
    const parsedCreditBlock =
      colCreditBlock >= 0 ? normalizeCreditBlockValue(line[colCreditBlock]) : '';
    const parsedOverdueDays =
      colOverdueDays >= 0
        ? Math.max(0, Math.round(Number(String(line[colOverdueDays] ?? '0').replace(/,/g, '')) || 0))
        : 0;
    const parsedOverdueAmt =
      colOverdueAmount >= 0
        ? Math.max(0, Math.round(Number(String(line[colOverdueAmount] ?? '0').replace(/,/g, '')) || 0))
        : 0;

    if (!drCode && !salesOrder && !productCode && !posCode) continue;

    rows.push({
      id: `cln_${r}_${Math.random().toString(36).slice(2, 7)}`,
      salesOrder,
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
      creditBlock: parsedCreditBlock || undefined,
      overdueDays: parsedOverdueDays > 0 ? parsedOverdueDays : undefined,
      overdueAmount: parsedOverdueAmt > 0 ? parsedOverdueAmt : undefined,
    });
  }

  if (rows.length === 0) {
    throw new Error('No valid pending order records found after header row.');
  }

  const detectedColumns: string[] = [];
  if (colSO >= 0) detectedColumns.push('Sales Order');
  if (colDR >= 0) detectedColumns.push('DR / Sold-to');
  if (colAgency >= 0) detectedColumns.push('Agency');
  if (colRoute >= 0) detectedColumns.push('Route');
  if (colOpenQty >= 0) detectedColumns.push('Open Qty');
  if (colOrderDate >= 0) detectedColumns.push('Order Date');
  if (colDistChannel >= 0) detectedColumns.push('Dist. Channel');
  const creditBlockedRows = rows.filter(
    (r) => Boolean(r.creditBlock) || (r.overdueDays || 0) > 0 || (r.overdueAmount || 0) > 0
  ).length;
  if (creditBlockedRows > 0 || colCreditBlock >= 0) {
    detectedColumns.push(`Credit Alerts (${creditBlockedRows})`);
  }
  const posRowCount = rows.filter((r) => r.channel === 'POS' || Boolean(r.posCode)).length;
  if (posRowCount > 0 || colPosCode >= 0) detectedColumns.push(`POS (${posRowCount})`);

  return { rows, fileName: file.name, detectedColumns, posRowCount };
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
  const cDistChan = findHeaderIndex(headers, ['Distribution Channel'], 9999);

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
        const qrCol = Math.max(9, 8 + matrix.products.length);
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

export async function exportFullWorkbookExcel(params: {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  currentMatrix: DemandMatrixData | null;
  quickInput?: { vehicleNo: string; rawParties: string; routeFilter: string };
  demandMeta?: Record<string, DemandLogisticsMeta>;
  defaultBagWeightKg?: number;
  fgStock?: FgStockItem[];
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
}): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GaadiDispatch';
  wb.created = new Date();
  const bagWeightKg = params.defaultBagWeightKg || 50;

  // 1. Quick_Input (Blue tab — includes Live KPI Formulas + 20-Macro Launcher Layout)
  addQuickInputSheet(wb, params.cleanedData, params.archive, params.quickInput);

  // 2. Demand_View (Green tab) + 3. OBD_Punch_Sheet (Orange tab)
  if (params.currentMatrix) {
    const wsView = wb.addWorksheet('Demand_View');
    const curMeta = params.demandMeta?.[params.currentMatrix.demandId];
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

  // 4. Demand_Row_Wise (Deep Emerald-Teal tab)
  const rowWiseLines =
    params.archive.length > 0
      ? buildRowWiseLinesFromArchive(params.archive)
      : buildRowWiseLinesFromMatrix(params.currentMatrix, params.archive);
  addRowWiseSheet(wb, rowWiseLines);

  // 5. Product_Tally (Rose-Magenta tab — Godown Loading Tally)
  const productTallyRows = buildProductTally(params.archive, bagWeightKg);
  addProductTallySheet(wb, productTallyRows);

  // 6. Demand_Archive (Purple tab)
  addArchiveSheet(wb, params.archive);

  // 7. All_Demands_Merged (Teal tab)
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

  // 8. All_Demands_Individual (Gold tab)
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
        params.demandMeta?.[blk.demandId],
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

  // 9. Daily_Vehicle_Summary (Dark Navy tab)
  const summary = buildDailyVehicleSummary(params.archive, bagWeightKg);
  addDailySummarySheet(wb, summary);

  // 10. Remaining_Open_Balance (Crimson tab)
  const balance = buildRemainingOpenBalance(params.cleanedData, params.archive);
  addRemainingBalanceSheet(wb, balance);

  // 10B. Partial_Reduced_Materials (Amber tab — Material reductions & FG shortfalls during demand planning)
  const partialData = buildPartialReducedMaterialRows(params.cleanedData, params.archive);
  addPartialMaterialsSheet(wb, partialData.rows, partialData.materialSummaries);

  // 10C. Daily Dispatch Register Summary & Details (Teal tab)
  const register = buildDailyDispatchRegister(params.cleanedData, params.archive, bagWeightKg);
  addDispatchRegisterSummarySheet(wb, register);
  addDispatchRegisterDetailsSheet(wb, register.details);

  // 11. Route_Summary + FG_Stock_Master + Dedicated Separate Sheet per Route
  const fgList = params.fgStock || [];
  const fgMode: FgDeductionMode = params.fgDeductionMode || 'UNPUNCHED';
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

  // 12. Cleaned_Data (Steel Blue tab)
  addCleanedDataSheet(wb, params.cleanedData);

  // 13. VBA_Macro_Setup (Slate tab — 4-step .xlsm setup & 20-macro index)
  addVbaSetupGuideSheet(wb);

  const now = new Date();
  const pad = (n: number) => String(n).padStart(2, '0');
  const stamp = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(
    now.getHours()
  )}${pad(now.getMinutes())}`;
  await triggerWorkbookDownload(wb, `Dispatch_Demand_Workbook_V17_${stamp}.xlsx`);
}

/* =========================================================
   FG STOCK IMPORT / TEMPLATE & ROUTE-WISE PLAN SHEETS
   ========================================================= */

export async function parseFgStockFile(file: File): Promise<{
  items: FgStockItem[];
  fileName: string;
}> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array' });
  const targetSheetName =
    workbook.SheetNames.find((n) => n.toLowerCase().includes('fg')) || workbook.SheetNames[0];
  if (!targetSheetName) {
    throw new Error('Selected FG stock file has no worksheets.');
  }

  const sheet = workbook.Sheets[targetSheetName];
  const rawGrid = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
  if (rawGrid.length < 2) {
    throw new Error('No FG stock rows found in the selected file.');
  }

  const matCandidates = ['Material Code', 'Material', 'Product', 'Product Code', 'SKU', 'Item Code'];
  const descCandidates = ['Product Description', 'Material Description', 'Description', 'SKU Name', 'Item Name'];
  const qtyCandidates = [
    'Current FG Stock',
    'FG Stock',
    'Unrestricted',
    'Unrestricted Stock',
    'Available Stock',
    'Available Qty',
    'Closing Stock',
    'Stock Qty',
    'Stock',
    'Quantity',
    'Qty',
  ];
  const batchCandidates = ['Batch', 'Location', 'Storage Location', 'Godown', 'Plant', 'SLoc'];

  // Scan top 6 rows in case SAP MB52 / MMBE export starts with report title/blank rows
  let headerRowIdx = 0;
  for (let r = 0; r < Math.min(6, rawGrid.length); r++) {
    const rowHdrs = (rawGrid[r] as unknown[]).map((h) => String(h || '').trim());
    const hasMat = findHeaderIndex(rowHdrs, matCandidates, 9999) !== -1;
    const hasQty = findHeaderIndex(rowHdrs, qtyCandidates, 9999) !== -1;
    if (hasMat && hasQty) {
      headerRowIdx = r;
      break;
    }
  }

  const headers = (rawGrid[headerRowIdx] as unknown[]).map((h) => String(h || '').trim());
  const colMat = findHeaderIndex(headers, matCandidates, 0);
  const colDesc = findHeaderIndex(headers, descCandidates, 1);
  const colQty = findHeaderIndex(headers, qtyCandidates, 2);
  const colBatch = findHeaderIndex(headers, batchCandidates, 9999);

  if (colMat === -1 || colQty === -1) {
    throw new Error(
      'Required columns ("Material Code" and "FG Stock / Unrestricted / Qty") could not be detected. Download the FG Stock Template to verify headers.'
    );
  }

  const nowIso = new Date().toISOString();
  const agg = new Map<string, FgStockItem>();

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
    const desc = (colDesc >= 0 ? String(line[colDesc] ?? '').trim() : '') || matCode;
    const qtyNum = Number(String(line[colQty] ?? '0').replace(/,/g, ''));
    const stockQty = Number.isNaN(qtyNum) ? 0 : Math.max(0, qtyNum);
    const batch = colBatch >= 0 ? cleanImportTokenCell(line[colBatch]) : '';

    const key = normalizeSkuKey(matCode) || matCode.toUpperCase();
    const prev = agg.get(key);
    if (!prev) {
      agg.set(key, {
        id: `fg_imp_${r}_${Math.random().toString(36).slice(2, 6)}`,
        materialCode: matCode,
        productDescription: desc,
        stockQty,
        batchOrLocation: batch || undefined,
        updatedAt: nowIso,
      });
    } else {
      prev.stockQty += stockQty;
      if (!prev.productDescription && desc) prev.productDescription = desc;
      if (batch && prev.batchOrLocation && !prev.batchOrLocation.includes(batch)) {
        prev.batchOrLocation = `${prev.batchOrLocation}, ${batch}`;
      } else if (batch && !prev.batchOrLocation) {
        prev.batchOrLocation = batch;
      }
    }
  }

  const items = Array.from(agg.values());
  if (items.length === 0) {
    throw new Error('No valid FG Stock records found after the header row.');
  }

  return { items, fileName: file.name };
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
      [colSr, colVeh, colRoute, colAg, colDr, colSo, colParty, colPos, colRemark].filter(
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

export async function parseSapBillingReportFile(file: File): Promise<{
  lines: SapBillingExcelLine[];
  fileName: string;
}> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
  const firstSheet = workbook.SheetNames[0];
  if (!firstSheet) {
    throw new Error('Selected SAP file has no worksheets.');
  }
  const sheet = workbook.Sheets[firstSheet];
  const rawGrid = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
  if (rawGrid.length < 2) {
    throw new Error('No SAP OBD / Billing rows found in the uploaded file.');
  }

  let headerRowIdx = 0;
  for (let i = 0; i < Math.min(10, rawGrid.length); i++) {
    const rowText = (rawGrid[i] as unknown[]).map((c) => String(c || '').toLowerCase()).join(' ');
    if (
      (rowText.includes('delivery') ||
        rowText.includes('obd') ||
        rowText.includes('billing') ||
        rowText.includes('invoice')) &&
      (rowText.includes('sales') ||
        rowText.includes('reference') ||
        rowText.includes('material') ||
        rowText.includes('order'))
    ) {
      headerRowIdx = i;
      break;
    }
  }

  const headers = (rawGrid[headerRowIdx] as unknown[]).map((h) => String(h || '').trim());
  const colObd = findHeaderIndex(
    headers,
    [
      'Delivery',
      'Outbound Delivery',
      'SAP OBD',
      'OBD No',
      'OBD',
      'Billing Document',
      'Billing Doc',
      'Invoice No',
      'Invoice Number',
    ],
    9999
  );
  const colSo = findHeaderIndex(
    headers,
    ['Sales Order', 'Sales Document', 'Reference Document', 'Ref. Doc.', 'SO No', 'SO', 'Order No'],
    9999
  );
  const colDr = findHeaderIndex(
    headers,
    ['Sold-to Party', 'Sold-to', 'Ship-to Party', 'DR Code', 'Customer'],
    9999
  );
  const colMat = findHeaderIndex(
    headers,
    ['Material', 'Material Code', 'Product', 'Product Code', 'SKU'],
    9999
  );
  const colDesc = findHeaderIndex(
    headers,
    ['Material Description', 'Product Description', 'Description'],
    9999
  );
  const colQty = findHeaderIndex(
    headers,
    ['Delivery Quantity', 'Actual Delivery Qty', 'Billed Quantity', 'Billed Qty', 'Delivery Qty', 'Quantity', 'Qty'],
    9999
  );
  const colVeh = findHeaderIndex(
    headers,
    ['Vehicle No', 'Vehicle', 'Truck No', 'Transport ID', 'Trailer'],
    9999
  );

  if (colObd === -1 || (colSo === -1 && colDr === -1)) {
    throw new Error(
      'Required SAP columns ("Delivery / Billing Document / OBD" and "Sales Order / Reference Document") could not be detected.'
    );
  }

  const lines: SapBillingExcelLine[] = [];
  for (let r = headerRowIdx + 1; r < rawGrid.length; r++) {
    const row = rawGrid[r] as unknown[];
    if (!row || row.length === 0) continue;
    const obdNo = cleanImportTokenCell(row[colObd]).toUpperCase();
    const salesOrder = colSo >= 0 ? cleanImportTokenCell(row[colSo]).toUpperCase() : '';
    const drCode = colDr >= 0 ? cleanImportTokenCell(row[colDr]).toUpperCase() : '';
    const materialCode = colMat >= 0 ? cleanImportTokenCell(row[colMat]).toUpperCase() : '';
    const productDescription = colDesc >= 0 ? String(row[colDesc] ?? '').trim() : materialCode;
    const billedQty =
      colQty >= 0 ? Math.max(0, Number(String(row[colQty] ?? '0').replace(/,/g, '')) || 0) : 0;
    const vehicleNo = colVeh >= 0 ? cleanImportTokenCell(row[colVeh]).toUpperCase() : '';

    if (!obdNo && !salesOrder) continue;
    lines.push({
      rowNum: r + 1,
      obdNo,
      salesOrder,
      drCode,
      materialCode,
      productDescription,
      billedQty,
      vehicleNo,
    });
  }

  if (lines.length === 0) {
    throw new Error('No valid SAP delivery / billing lines found.');
  }

  return { lines, fileName: file.name };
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
  ws.mergeCells('A1:U1');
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

  rows.forEach((r, idx) => {
    const excelRowIdx = idx + 3;
    sumBags += r.totalBags;
    sumPlanMt += r.plannedMt;
    sumKantaMt += r.kantaNetMt;
    sumBase += r.baseFreight;
    sumDet += r.detentionCharge;
    sumAdj += r.freightAdjustment;
    sumNet += r.netPayable;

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
        bold: colNum === 19 || colNum === 5,
        color: {
          argb:
            colNum === 20 && r.settlementStatus === 'SETTLED'
              ? 'FF166534'
              : colNum === 20 && r.settlementStatus === 'APPROVED'
              ? 'FF1D4ED8'
              : 'FF0F172A',
        },
      };
      cell.border = THIN_BORDER;
      if (colNum === 12 || (colNum >= 15 && colNum <= 19)) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 13 || colNum === 14) {
        cell.numFmt = '0.00';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (colNum === 1 || colNum === 4 || colNum === 20) {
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
    for (let c = 1; c <= 21; c++) {
      const cell = sumRow.getCell(c);
      cell.fill = solidFill('FFE0E7FF');
      cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FF1E1B4B' } };
      cell.border = THIN_BORDER;
      if (c === 12 || (c >= 16 && c <= 19)) {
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





