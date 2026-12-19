import { jsPDF } from 'jspdf';
import QRCode from 'qrcode';
import { DemandLogisticsMeta, DemandMatrixData, WorkspaceBrandingConfig } from '../types/demand';
import {
  buildDemandDistChannelStyleMap,
  buildDemandPlantStyleMap,
  getDemandColorHexTheme,
  normalizeBadgePlantCode,
  normalizeDistChannelCode,
  splitRowPlantCodes,
} from './colorEngine';
import { getDisplayBrandName } from './documentBranding';
import {
  computeMatrixWeightSummary,
  enrichMatrixOrderMetadata,
  formatDispatchChannelLabel,
  formatDisplayDate,
  formatDisplayDateTime,
  normalizePlantCode,
  summarizeRowPlants,
} from './demandEngine';
import {
  DEMAND_FONT_FAMILY_OPTIONS,
  DemandFontFamily,
  loadDemandPrintSettings,
  normalizeDemandFontFamily,
} from './demandPrintSettings';

function toPdfAscii(input: string): string {
  return String(input || '')
    .replace(/[\u2014\u2013]/g, '-')
    .replace(/\u2192/g, '->')
    .replace(/\u2194/g, '<->')
    .replace(/\u2022/g, '*')
    .replace(/\u20B9/g, 'Rs.')
    .replace(/\u2026/g, '...')
    .replace(/\u2264/g, '<=')
    .replace(/\u2265/g, '>=')
    .replace(/\u2260/g, '!=')
    .replace(/\u2713|\u2714|\u2705/g, '[OK]')
    .replace(/\u00B1/g, '+/-')
    .replace(/[^\x20-\x7E\n\r]/g, '');
}

function argbToRgb(argb: string): [number, number, number] {
  const hex = (argb || '').replace(/^FF/i, '');
  if (hex.length !== 6) return [241, 245, 249];
  const r = parseInt(hex.slice(0, 2), 16);
  const g = parseInt(hex.slice(2, 4), 16);
  const b = parseInt(hex.slice(4, 6), 16);
  if ([r, g, b].some((n) => Number.isNaN(n))) return [241, 245, 249];
  return [r, g, b];
}

export interface DemandPdfOptions {
  obdNo?: string;
  meta?: DemandLogisticsMeta;
  defaultBagWeightKg?: number;
  qrDataUrl?: string;
  fitMode?: 'full' | 'half_page' | 'custom_scale';
  customScalePct?: number;
  orientation?: 'landscape' | 'portrait';
  marginPreset?: 'narrow' | 'normal' | 'wide';
  halfPage?: boolean;
  showCutLine?: boolean;
  fontFamily?: DemandFontFamily;
  fontScale?: number;
  showVehCol?: boolean;
  showRouteCol?: boolean;
  showAgCol?: boolean;
  showDrCol?: boolean;
  showSoCol?: boolean;
  showSoDateCol?: boolean;
  showDistChCol?: boolean;
  showPlantCode?: boolean;
  showLineItemNo?: boolean;
  showRemarkCol?: boolean;
  boldNumbers?: boolean;
  bwPrint?: boolean;
  branding?: WorkspaceBrandingConfig;
  existingDoc?: jsPDF;
}

export async function generateQrImageDataUrlSafe(text: string): Promise<string | undefined> {
  if (!text) return undefined;
  try {
    return await QRCode.toDataURL(text, {
      errorCorrectionLevel: 'M',
      margin: 1,
      width: 140,
      color: { dark: '#0f172a', light: '#ffffff' },
    });
  } catch {
    return undefined;
  }
}

interface ComputedRowLayout {
  partyLines: string[];
  remarkLines: string[];
  hasAnyLineItemInRow: boolean;
  rowH: number;
}

export function buildDemandPdfDoc(
  rawMatrix: DemandMatrixData,
  options: DemandPdfOptions = {}
): jsPDF {
  const saved = loadDemandPrintSettings();
  const matrix = enrichMatrixOrderMetadata(rawMatrix);

  const effectiveFitMode: 'full' | 'half_page' | 'custom_scale' =
    options.fitMode ??
    (options.halfPage === true
      ? 'half_page'
      : options.halfPage === false && saved.pageFitMode === 'half_page'
      ? 'full'
      : saved.pageFitMode);

  const halfPage = effectiveFitMode === 'half_page';
  const fitOnePage = effectiveFitMode === 'full' || halfPage;

  const {
    obdNo = '',
    meta,
    defaultBagWeightKg = 50,
    qrDataUrl,
    orientation = saved.orientation,
    marginPreset = saved.marginPreset,
    customScalePct = saved.customScalePct,
    showCutLine = saved.showHalfPageCutLine,
    fontFamily = saved.fontFamily,
    fontScale = Number((saved.fontSizePt / 9.8).toFixed(2)),
    showVehCol = saved.showVehCol,
    showRouteCol = saved.showRouteCol,
    showAgCol = saved.showAgCol,
    showDrCol = saved.showDrCol,
    showSoCol = saved.showSoCol,
    showSoDateCol = saved.showSoDateCol,
    showDistChCol = saved.showDistChCol,
    showPlantCode = saved.showPlantCode,
    showLineItemNo = saved.showLineItemNo,
    showRemarkCol = saved.showRemarkCol,
    boldNumbers = saved.boldDataNumbers,
    bwPrint = saved.bwHighContrast,
    branding,
  } = options;
  const useColorPrint = !bwPrint;
  const colorHexTheme = getDemandColorHexTheme(matrix.colorCode);
  const colorRowFillRgb = argbToRgb(colorHexTheme.rowFillArgb);
  const colorRowFontRgb = argbToRgb(colorHexTheme.rowFontArgb);
  const colorHdrFillRgb = argbToRgb(colorHexTheme.headerFillArgb);
  const brandTitle = getDisplayBrandName(branding);

  const resolvedFontFamily = normalizeDemandFontFamily(fontFamily);
  const pdfFontName: 'helvetica' | 'courier' | 'times' =
    DEMAND_FONT_FAMILY_OPTIONS.find((f) => f.id === resolvedFontFamily)?.pdfFont || 'helvetica';
  const fontFamilyCompactMul =
    resolvedFontFamily === 'condensed' ? 0.92 : resolvedFontFamily === 'mono' ? 0.94 : 1;

  const doc = options.existingDoc
    ? (() => {
        options.existingDoc.addPage('a4', orientation);
        return options.existingDoc;
      })()
    : new jsPDF({
        orientation,
        unit: 'mm',
        format: 'a4',
        compress: true,
      });

  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const baseMarginMm = marginPreset === 'wide' ? 12 : marginPreset === 'normal' ? 8 : 4;
  const marginX = halfPage ? Math.min(baseMarginMm, 6) : baseMarginMm;
  const topY = halfPage ? Math.min(baseMarginMm, 4.2) : baseMarginMm;
  const usableWidth = pageWidth - marginX * 2;
  const targetMaxY = halfPage ? pageHeight * 0.482 - 3 : pageHeight - Math.max(6.5, baseMarginMm * 0.6 + 3.5);
  const weight = computeMatrixWeightSummary(matrix, defaultBagWeightKg, meta?.truckCapacityMt || 0);

  const products = matrix.products;
  const colTotals: Record<string, number> = {};
  products.forEach((p) => {
    colTotals[p.key] = 0;
  });
  let grandTotal = 0;
  matrix.rows.forEach((row) => {
    products.forEach((p) => {
      const q = Number(row.quantities[p.key]) || 0;
      colTotals[p.key] += q;
      grandTotal += q;
    });
  });

  const hasAnyRemark =
    showRemarkCol &&
    matrix.rows.some(
      (r) =>
        r.multiSoCount >= 2 ||
        r.isManual ||
        (r.channel && r.channel !== 'STANDARD') ||
        Boolean(r.posCode)
    );

  const skuCount = Math.max(1, products.length);
  const customZoomFactor =
    effectiveFitMode === 'custom_scale'
      ? Math.max(0.35, Math.min(1.25, customScalePct / 100))
      : 1;
  const clampUserFontScale =
    Math.max(0.65, Math.min(1.3, fontScale)) * customZoomFactor * fontFamilyCompactMul;

  const hasMetaLine = Boolean(
    meta && (meta.driverName || meta.transporterName || meta.lrChallanNo || meta.kantaNetMt)
  );

  // Pre-compute clean display strings per row for accurate width measurement & drawing
  const rowPlantLabels = matrix.rows.map((row) => {
    const plantSummary = summarizeRowPlants(row.plantCodes, row.quantities, row.plantCode);
    const rowPlantCodes = splitRowPlantCodes(plantSummary);
    return {
      rowPlantCodes,
      text:
        rowPlantCodes.length > 0
          ? rowPlantCodes
              .map((p) => {
                // Resolved plant short codes match draw step cleanly
                return p;
              })
              .join(' / ')
          : '-',
    };
  });
  const pdfPlantStyleMap = buildDemandPlantStyleMap(matrix.rows);
  const formattedPlantDisplayList = rowPlantLabels.map((entry) =>
    entry.rowPlantCodes.length > 0
      ? entry.rowPlantCodes
          .map((p) => {
            const st = pdfPlantStyleMap.get(p);
            return st ? `${st.shortCode}:${p}` : p;
          })
          .join(' / ')
      : '-'
  );

  const rowRemarkRawList = matrix.rows.map((row) => {
    const remarks: string[] = [];
    if (row.multiSoCount >= 2) remarks.push(`${row.multiSoCount} SOs`);
    if (row.isManual) remarks.push('MANUAL');
    if ((row.channel && row.channel !== 'STANDARD') || row.posCode) {
      remarks.push(formatDispatchChannelLabel(row.channel, row.posCode));
    }
    return toPdfAscii(remarks.join(' | '));
  });

  const fitMaterialCodeCell = (
    rawCode: string,
    cellW: number,
    preferredPt: number
  ): { fontPt: number; lines: string[] } => {
    const codeStr = toPdfAscii(rawCode).trim();
    if (!codeStr) return { fontPt: preferredPt, lines: [''] };
    const innerW = Math.max(4.6, cellW - 0.8);
    doc.setFont(pdfFontName, 'bold');

    // Step 1: Keep full material code on 1 crisp line whenever cellW fits (scaling down slightly only if needed)
    const startPt = Math.min(preferredPt, 7.6);
    for (let pt = startPt; pt >= 3.1; pt -= 0.25) {
      doc.setFontSize(pt);
      if (doc.getTextWidth(codeStr) <= innerW) {
        return { fontPt: pt, lines: [codeStr] };
      }
    }

    // Step 2: Ultra-narrow SKU column -> cleanly wrap into 2 full lines without dropping characters
    for (let pt = Math.min(preferredPt, 4.4); pt >= 2.7; pt -= 0.25) {
      doc.setFontSize(pt);
      const wrapped = doc.splitTextToSize(codeStr, innerW) as string[];
      if (wrapped.length <= 2) {
        return { fontPt: pt, lines: wrapped };
      }
    }

    doc.setFontSize(2.8);
    const mid = Math.ceil(codeStr.length / 2);
    return { fontPt: 2.8, lines: [codeStr.slice(0, mid), codeStr.slice(mid)] };
  };

  interface ColumnWidthAllocation {
    wSr: number;
    wVeh: number;
    wRoute: number;
    wAg: number;
    wDr: number;
    wSo: number;
    wSoDate: number;
    wDistCh: number;
    wPlant: number;
    wParty: number;
    wSku: number;
    wTot: number;
    wRem: number;
  }

  // Content-aware, space-first column allocator:
  // 1) Measures actual single-line text widths at the active font sizes.
  // 2) If total desired single-line widths fit inside usableWidth -> expands horizontally so NO column wraps prematurely while free space remains!
  // 3) Only wraps/shrinks proportionally when content genuinely exceeds usableWidth.
  const allocateColumnWidths = (skuPt: number, bodyPt: number): ColumnWidthAllocation => {
    const padCell = 2.4;
    const padHdr = 2.6;

    const measureMaxW = (
      headerLbl: string,
      values: string[],
      fontPtHdr: number,
      fontPtBody: number,
      boldBody: boolean,
      minMm: number,
      maxMm: number
    ): number => {
      doc.setFont(pdfFontName, 'bold');
      doc.setFontSize(fontPtHdr);
      let best = doc.getTextWidth(toPdfAscii(headerLbl)) + padHdr;
      doc.setFont(pdfFontName, boldBody ? 'bold' : 'normal');
      doc.setFontSize(fontPtBody);
      for (const v of values) {
        if (!v) continue;
        const w = doc.getTextWidth(toPdfAscii(v)) + padCell;
        if (w > best) best = w;
      }
      return Math.max(minMm, Math.min(maxMm, best));
    };

    const desiredSr = measureMaxW(
      'SR',
      matrix.rows.map((_r, idx) => String(idx + 1)),
      skuPt,
      bodyPt,
      false,
      5.2,
      10
    );
    const desiredVeh = showVehCol
      ? measureMaxW(
          'Vehicle No',
          matrix.rows.map((r) => r.vehicleNo || matrix.vehicleNo || ''),
          skuPt,
          bodyPt,
          false,
          13.5,
          28
        )
      : 0;
    const desiredRoute = showRouteCol
      ? measureMaxW(
          'Route',
          matrix.rows.map((r) => r.route || ''),
          skuPt,
          bodyPt,
          false,
          7.5,
          17
        )
      : 0;
    const desiredAg = showAgCol
      ? measureMaxW(
          'AG',
          matrix.rows.map((r) => r.agNo || ''),
          skuPt,
          bodyPt,
          true,
          7.5,
          15
        )
      : 0;
    const desiredDr = showDrCol
      ? measureMaxW(
          'DR Code',
          matrix.rows.map((r) => r.drCode || ''),
          skuPt,
          bodyPt,
          false,
          12.5,
          24
        )
      : 0;
    const desiredSo = showSoCol
      ? measureMaxW(
          'Sales Order',
          matrix.rows.map((r) => r.salesOrder || ''),
          skuPt,
          bodyPt,
          false,
          15.5,
          26
        )
      : 0;
    const desiredSoDate = showSoDateCol
      ? measureMaxW(
          'SO Date',
          matrix.rows.map((r) => (r.orderDate ? formatDisplayDate(r.orderDate) : '-')),
          skuPt,
          bodyPt,
          false,
          13,
          22
        )
      : 0;
    const desiredDistCh = showDistChCol
      ? measureMaxW(
          'Dist Chl',
          matrix.rows.map((r) => r.distributionChannel || '-'),
          skuPt,
          bodyPt,
          true,
          10,
          19
        )
      : 0;
    const desiredPlant = showPlantCode
      ? measureMaxW('Plant', formattedPlantDisplayList, skuPt, bodyPt, true, 10.5, 28)
      : 0;

    const rowTotalStrings = matrix.rows.map((r) =>
      String(products.reduce((s, p) => s + (Number(r.quantities[p.key]) || 0), 0))
    );
    const desiredTot = measureMaxW(
      'TOTAL',
      [...rowTotalStrings, String(grandTotal)],
      skuPt,
      Math.max(bodyPt + 0.2, bodyPt),
      true,
      9.8,
      19
    );

    const desiredRem = hasAnyRemark
      ? measureMaxW(
          'Remark',
          [...rowRemarkRawList, `${weight.totalMt.toFixed(2)} MT`],
          skuPt,
          bodyPt,
          false,
          15,
          44
        )
      : 0;

    const desiredParty = measureMaxW(
      'Farmer / Party Name',
      ['Material Code ->', ...matrix.rows.map((r) => r.partyName || '')],
      skuPt,
      bodyPt,
      true,
      orientation === 'landscape' ? 28 : 20,
      95
    );

    // Measure SKU single-line width across code, description, totals, and sub-tags
    doc.setFont(pdfFontName, 'bold');
    doc.setFontSize(skuPt);
    let maxSkuDescW = 7.5;
    let maxSkuCodeW = 7.5;
    let maxSkuBodyW = 6.5;
    products.forEach((p) => {
      doc.setFont(pdfFontName, 'bold');
      doc.setFontSize(skuPt);
      const cw = doc.getTextWidth(toPdfAscii(p.materialCode || '')) + 2.2;
      const dw = doc.getTextWidth(toPdfAscii(p.productDescription || p.materialCode || '')) + 2.4;
      if (cw > maxSkuCodeW) maxSkuCodeW = cw;
      if (dw > maxSkuDescW) maxSkuDescW = dw;

      doc.setFontSize(Math.max(4.8, bodyPt + 0.2));
      const tw = doc.getTextWidth(String(colTotals[p.key] || 0)) + 2.0;
      if (tw > maxSkuBodyW) maxSkuBodyW = tw;

      matrix.rows.forEach((row) => {
        const q = Number(row.quantities[p.key]) || 0;
        if (q <= 0) return;
        const li = showLineItemNo ? (row.lineItemNos?.[p.key] || '').trim() : '';
        const itemPlant = showPlantCode
          ? normalizeBadgePlantCode(normalizePlantCode(row.plantCodes?.[p.key] || row.plantCode))
          : '';
        if (li || itemPlant) {
          doc.setFont(pdfFontName, 'normal');
          doc.setFontSize(Math.max(4.0, bodyPt - 1.2));
          const subStr = [li ? `#${li}` : '', itemPlant ? `U1:${itemPlant}` : '']
            .filter(Boolean)
            .join(' ');
          const sw = doc.getTextWidth(toPdfAscii(subStr)) + 1.8;
          if (sw > maxSkuBodyW) maxSkuBodyW = sw;
        }
      });
    });

    const desiredSkuSingle = Math.max(7.2, maxSkuCodeW, maxSkuDescW, maxSkuBodyW);
    const totalProtectedDesired =
      desiredSr +
      desiredVeh +
      desiredRoute +
      desiredAg +
      desiredDr +
      desiredSo +
      desiredSoDate +
      desiredDistCh +
      desiredPlant +
      desiredTot;

    const totalAllSingleLineDesired =
      totalProtectedDesired + desiredParty + desiredRem + desiredSkuSingle * skuCount;

    // Case A: Everything fits on 1 single line with room to spare!
    // Give EVERY column its exact unwrapped width first, then distribute surplus horizontally to Party, SKUs & Remark.
    if (totalAllSingleLineDesired <= usableWidth) {
      const surplus = usableWidth - totalAllSingleLineDesired;
      const remShare = desiredRem > 0 ? Math.min(10, surplus * 0.1) : 0;
      const afterRemSurplus = surplus - remShare;
      // Bias extra breathing room toward Party & SKUs cleanly without distorting the sheet
      const partyWeight = Math.max(20, desiredParty);
      const skuWeight = Math.max(12, desiredSkuSingle) * skuCount;
      const totalFlexWeight = partyWeight + skuWeight;
      const partyExtra = afterRemSurplus * (partyWeight / totalFlexWeight);
      const skuExtraEach = (afterRemSurplus - partyExtra) / skuCount;

      return {
        wSr: desiredSr,
        wVeh: desiredVeh,
        wRoute: desiredRoute,
        wAg: desiredAg,
        wDr: desiredDr,
        wSo: desiredSo,
        wSoDate: desiredSoDate,
        wDistCh: desiredDistCh,
        wPlant: desiredPlant,
        wParty: desiredParty + partyExtra,
        wSku: desiredSkuSingle + skuExtraEach,
        wTot: desiredTot,
        wRem: desiredRem + remShare,
      };
    }

    // Case B: Tighter page width -> keep fixed IDs compact cleanly, allocate remaining space proportionally across Party + SKUs + Remark
    let wSr = desiredSr;
    let wVeh = desiredVeh;
    let wRoute = desiredRoute;
    let wAg = desiredAg;
    let wDr = desiredDr;
    let wSo = desiredSo;
    let wSoDate = desiredSoDate;
    let wDistCh = desiredDistCh;
    let wPlant = desiredPlant;
    let wTot = desiredTot;

    const minPartyFloor = orientation === 'landscape' ? 24 : 18;
    const minSkuFloor = skuCount > 16 ? 5.2 : 6.0;
    const minRemFloor = desiredRem > 0 ? 12.5 : 0;
    const minFlexNeeded = minPartyFloor + minSkuFloor * skuCount + minRemFloor;

    const protectedSum = wSr + wVeh + wRoute + wAg + wDr + wSo + wSoDate + wDistCh + wPlant + wTot;
    const availableForFlexRaw = usableWidth - protectedSum;

    if (availableForFlexRaw < minFlexNeeded && protectedSum > 0) {
      const maxProtectedBudget = Math.max(20, usableWidth - minFlexNeeded);
      const pRatio = Math.max(0.7, maxProtectedBudget / protectedSum);
      wSr = Math.max(5.0, wSr * pRatio);
      if (wVeh > 0) wVeh = Math.max(12.5, wVeh * pRatio);
      if (wRoute > 0) wRoute = Math.max(7.2, wRoute * pRatio);
      if (wAg > 0) wAg = Math.max(7.0, wAg * pRatio);
      if (wDr > 0) wDr = Math.max(11.5, wDr * pRatio);
      if (wSo > 0) wSo = Math.max(14.5, wSo * pRatio);
      if (wSoDate > 0) wSoDate = Math.max(12.0, wSoDate * pRatio);
      if (wDistCh > 0) wDistCh = Math.max(9.0, wDistCh * pRatio);
      if (wPlant > 0) wPlant = Math.max(9.0, wPlant * pRatio);
      wTot = Math.max(9.0, wTot * pRatio);
    }

    const updatedProtectedSum =
      wSr + wVeh + wRoute + wAg + wDr + wSo + wSoDate + wDistCh + wPlant + wTot;
    const flexBudget = Math.max(minFlexNeeded, usableWidth - updatedProtectedSum);

    // Proportional water-filling between Party, SKUs, and Remark based on real content desire
    let wRem = desiredRem > 0 ? Math.max(minRemFloor, Math.min(desiredRem, flexBudget * 0.12)) : 0;
    const partyAndSkuBudget = flexBudget - wRem;

    // Never cap Party tightly when SKUs already fit, AND never bloat Party when SKUs need width to avoid 4-line wrapping!
    const idealPartyCap = Math.min(desiredParty, partyAndSkuBudget * (skuCount <= 4 ? 0.36 : 0.28));
    const idealSkuTotal = desiredSkuSingle * skuCount;

    let wSku: number;
    let wParty: number;
    if (idealSkuTotal + minPartyFloor <= partyAndSkuBudget) {
      // SKUs can stay 100% unwrapped or nearly unwrapped! Give SKUs what they need, give Party the rest (up to desired + spare)
      wSku = Math.min(desiredSkuSingle, Math.max(minSkuFloor, idealSkuTotal / skuCount));
      const leftoverForParty = partyAndSkuBudget - wSku * skuCount;
      if (leftoverForParty <= desiredParty) {
        wParty = leftoverForParty;
      } else {
        // Extra leftover width after Party already fits on 1 line -> share cleanly with SKUs
        const extraAfterParty = leftoverForParty - desiredParty;
        wParty = desiredParty + extraAfterParty * 0.45;
        wSku += (extraAfterParty * 0.55) / skuCount;
      }
    } else {
      // Both Party & SKUs need proportional budget
      const partyDesireRatio = Math.max(
        minPartyFloor,
        Math.min(idealPartyCap, desiredParty)
      );
      const rawPartyShare =
        partyAndSkuBudget * (partyDesireRatio / (partyDesireRatio + idealSkuTotal));
      wParty = Math.max(minPartyFloor, Math.min(partyAndSkuBudget - minSkuFloor * skuCount, rawPartyShare));
      wSku = Math.max(minSkuFloor, (partyAndSkuBudget - wParty) / skuCount);
    }

    // Final normalization guarantee so sum === usableWidth within 0.01mm
    const finalTotal =
      wSr + wVeh + wRoute + wAg + wDr + wSo + wSoDate + wDistCh + wPlant + wParty + wSku * skuCount + wTot + wRem;
    if (Math.abs(finalTotal - usableWidth) > 0.05 && finalTotal > 0) {
      wParty = Math.max(12, wParty + (usableWidth - finalTotal));
    }

    return {
      wSr,
      wVeh,
      wRoute,
      wAg,
      wDr,
      wSo,
      wSoDate,
      wDistCh,
      wPlant,
      wParty,
      wSku,
      wTot,
      wRem,
    };
  };

  // Compute complete vertical layout at a given vertical compression multiplier `vComp` (1.0 = full natural)
  const measureLayout = (vComp: number) => {
    const baseSkuPt =
      (skuCount > 16 ? 5.6 : skuCount > 11 ? 6.4 : skuCount > 7 ? 7.0 : 7.8) * clampUserFontScale;
    const baseBodyPt =
      (skuCount > 16 ? 6.0 : skuCount > 11 ? 6.7 : 7.5) * clampUserFontScale;

    const fontShrink = vComp < 0.92 ? Math.max(0.58, Math.pow(vComp, 0.56)) : 1;
    const skuFontPt = Math.max(4.2, baseSkuPt * fontShrink);
    const bodyFontPt = Math.max(4.4, baseBodyPt * fontShrink);

    // Re-allocate column widths dynamically for this font size!
    // Smaller fonts when compressing vertically allow even more text to stay on 1 line horizontally!
    const colsW = allocateColumnWidths(skuFontPt, bodyFontPt);

    const bannerRawH = hasMetaLine ? 18.5 : 14;
    const bannerH = Math.max(9.0, bannerRawH * (halfPage ? Math.min(0.76, vComp + 0.08) : Math.max(0.64, vComp)));
    const bannerGap = Math.max(1.0, (halfPage ? 1.4 : 2.3) * Math.max(0.55, vComp));

    const matLayouts = products.map((p) => fitMaterialCodeCell(p.materialCode, colsW.wSku, skuFontPt));
    const maxMatLines = Math.max(1, ...matLayouts.map((m) => m.lines.length));
    const matH =
      maxMatLines >= 2
        ? Math.max(5.2, (halfPage ? 5.6 : 7.2) * Math.max(0.66, vComp))
        : Math.max(3.3, (halfPage ? 3.9 : 5.1) * Math.max(0.62, vComp));

    doc.setFont(pdfFontName, 'bold');
    doc.setFontSize(skuFontPt);
    const descLinesByProd = products.map((p) => {
      const wrapped = doc.splitTextToSize(
        toPdfAscii(p.productDescription || p.materialCode),
        Math.max(4, colsW.wSku - 1.4)
      ) as string[];
      return wrapped.length > 0 ? wrapped : [toPdfAscii(p.productDescription || p.materialCode)];
    });
    const maxDescLines = Math.max(1, ...descLinesByProd.map((arr) => arr.length));
    const descStep = Math.max(1.7, skuFontPt * 0.41);
    const descH = Math.max(4.2, maxDescLines * descStep + Math.max(1.0, 2.0 * vComp));

    const lineStep = Math.max(1.75, bodyFontPt * 0.42);
    const cellPadY = Math.max(0.75, (halfPage ? 0.95 : 1.8) * Math.max(0.45, vComp));
    const minRowH = Math.max(2.8, 5.4 * vComp * customZoomFactor);

    const rowLayouts: ComputedRowLayout[] = matrix.rows.map((row, idx) => {
      doc.setFont(pdfFontName, 'bold');
      doc.setFontSize(bodyFontPt);
      const partyText = toPdfAscii(row.partyName || '');
      const partyWrapped = doc.splitTextToSize(
        partyText,
        Math.max(12, colsW.wParty - 2.0)
      ) as string[];
      const partyLines = partyWrapped.length > 0 ? partyWrapped : [''];

      doc.setFont(pdfFontName, 'normal');
      doc.setFontSize(bodyFontPt);
      const remarkStr = rowRemarkRawList[idx] || '';
      const remarkLines =
        colsW.wRem > 0 && remarkStr
          ? (doc.splitTextToSize(remarkStr, Math.max(8, colsW.wRem - 1.8)) as string[])
          : [];

      const plantStr = formattedPlantDisplayList[idx] || '-';
      const plantLinesCount =
        colsW.wPlant > 0 && plantStr
          ? (doc.splitTextToSize(toPdfAscii(plantStr), Math.max(6, colsW.wPlant - 1.6)) as string[]).length
          : 1;

      const hasAnyLineItemInRow = products.some((p) => {
        if ((Number(row.quantities[p.key]) || 0) <= 0) return false;
        const hasLi = showLineItemNo && Boolean((row.lineItemNos?.[p.key] || '').trim());
        const hasPlant =
          showPlantCode && Boolean(normalizePlantCode(row.plantCodes?.[p.key] || row.plantCode));
        return hasLi || hasPlant;
      });
      const maxLines = Math.max(
        1,
        partyLines.length,
        remarkLines.length,
        plantLinesCount,
        hasAnyLineItemInRow ? 2 : 1
      );
      const rowH = Math.max(minRowH, maxLines * lineStep + cellPadY);
      return { partyLines, remarkLines, hasAnyLineItemInRow, rowH };
    });

    const totRowH = Math.max(
      3.5,
      (halfPage ? 4.5 : 6.4) * Math.max(0.58, vComp) * Math.min(1.15, customZoomFactor)
    );
    const rowsHeightSum = rowLayouts.reduce((s, r) => s + r.rowH, 0);
    const stampAllowance =
      branding?.showStampOnDemand && (branding.stampDataUrl || branding.signatureDataUrl)
        ? 14 * Math.max(0.65, vComp)
        : 0;
    const projectedBottomY =
      topY + bannerH + bannerGap + matH + descH + rowsHeightSum + totRowH + stampAllowance;

    return {
      vComp,
      colsW,
      skuFontPt,
      bodyFontPt,
      bannerH,
      bannerGap,
      matH,
      matLayouts,
      descLinesByProd,
      maxDescLines,
      descStep,
      descH,
      lineStep,
      rowLayouts,
      totRowH,
      projectedBottomY,
    };
  };

  // Initial pass & exact 1-page A4 auto-fit solver (mirrors Print A4 force-fit logic)
  let layout = measureLayout(halfPage ? 0.8 : 1.0);
  if (fitOnePage) {
    let iter = 0;
    while (layout.projectedBottomY > targetMaxY && iter < 10 && layout.vComp > 0.30) {
      const usableSpan = Math.max(20, targetMaxY - topY);
      const currentSpan = Math.max(20, layout.projectedBottomY - topY);
      const ratio = usableSpan / currentSpan;
      const nextComp = Math.max(0.30, layout.vComp * ratio * 0.96);
      if (Math.abs(nextComp - layout.vComp) < 0.01) {
        layout = measureLayout(Math.max(0.30, layout.vComp - 0.04));
      } else {
        layout = measureLayout(nextComp);
      }
      iter += 1;
    }
  }

  const {
    wSr,
    wVeh,
    wRoute,
    wAg,
    wDr,
    wSo,
    wSoDate,
    wDistCh,
    wPlant,
    wParty,
    wSku,
    wTot,
    wRem,
  } = layout.colsW;

  const drawHeaderBanner = (): number => {
    let y = topY;
    const bannerH = layout.bannerH;
    const compactBanner = bannerH < 13.5;
    const hasQr = Boolean(qrDataUrl);
    const qrBoxMm = hasQr ? Math.min(19, bannerH - 0.8) : 0;
    const textBoxW = hasQr ? usableWidth - qrBoxMm - 3 : usableWidth;

    const bannerFillRgb: [number, number, number] = useColorPrint
      ? colorRowFillRgb
      : [241, 245, 249];
    const bannerTitleRgb: [number, number, number] = useColorPrint
      ? colorRowFontRgb
      : [15, 23, 42];
    const bannerSubRgb: [number, number, number] = useColorPrint
      ? colorRowFontRgb
      : [51, 65, 85];

    doc.setFillColor(bannerFillRgb[0], bannerFillRgb[1], bannerFillRgb[2]);
    doc.setDrawColor(148, 163, 184);
    doc.rect(marginX, y, usableWidth, bannerH, 'FD');

    doc.setFont(pdfFontName, 'bold');
    doc.setFontSize(compactBanner ? 8.8 : 10.8);
    doc.setTextColor(bannerTitleRgb[0], bannerTitleRgb[1], bannerTitleRgb[2]);
    const titleStr = toPdfAscii(
      `VEHICLE DEMAND SHEET - ${matrix.vehicleNo || 'ALL'} (${matrix.colorCode || 'CLR'})`
    );
    doc.text(titleStr, marginX + 2.5, y + bannerH * (hasMetaLine ? 0.27 : 0.36), {
      maxWidth: textBoxW - 5,
    });

    doc.setFont(pdfFontName, 'normal');
    doc.setFontSize(compactBanner ? 6.4 : 7.7);
    doc.setTextColor(bannerSubRgb[0], bannerSubRgb[1], bannerSubRgb[2]);
    const channelLbl =
      matrix.planChannel && (matrix.planChannel !== 'STANDARD' || matrix.posCode)
        ? ` | Plan: ${formatDispatchChannelLabel(matrix.planChannel, matrix.posCode)}`
        : '';
    const obdStr = obdNo.trim() ? ` | SAP OBD: ${obdNo.trim()}` : '';
    const line1 = toPdfAscii(
      `Demand ID: ${matrix.demandId} | Route: ${matrix.route || 'ALL'}${channelLbl} | Date: ${formatDisplayDateTime(matrix.dateTime)} | Parties: ${matrix.rows.length} | Total: ${grandTotal} units (${weight.totalMt.toFixed(2)} MT)${obdStr}`
    );
    doc.text(line1, marginX + 2.5, y + bannerH * (hasMetaLine ? 0.56 : 0.76), {
      maxWidth: textBoxW - 5,
    });

    if (hasMetaLine && meta) {
      const parts: string[] = [];
      if (meta.driverName) {
        parts.push(`Driver: ${meta.driverName}${meta.driverMobile ? ` (${meta.driverMobile})` : ''}`);
      } else if (meta.driverMobile) {
        parts.push(`Driver Mob: ${meta.driverMobile}`);
      }
      if (meta.transporterName) parts.push(`Transporter: ${meta.transporterName}`);
      if (meta.lrChallanNo) parts.push(`LR/Gate Pass: ${meta.lrChallanNo}`);
      if (meta.kantaNetMt && meta.kantaNetMt > 0) parts.push(`Kanta Net: ${meta.kantaNetMt.toFixed(2)} MT`);
      if (meta.remarks) parts.push(`Note: ${meta.remarks}`);
      if (parts.length > 0) {
        doc.setFontSize(compactBanner ? 6.0 : 7.1);
        doc.text(toPdfAscii(parts.join(' | ')), marginX + 2.5, y + bannerH * 0.85, {
          maxWidth: textBoxW - 5,
        });
      }
    }

    if (hasQr && qrDataUrl) {
      try {
        doc.setFillColor(255, 255, 255);
        doc.rect(marginX + usableWidth - qrBoxMm - 1.5, y + 0.4, qrBoxMm, qrBoxMm - 0.4, 'F');
        doc.addImage(
          qrDataUrl,
          'PNG',
          marginX + usableWidth - qrBoxMm - 1.1,
          y + 0.6,
          qrBoxMm - 0.8,
          qrBoxMm - 0.8
        );
      } catch {
        // Ignore invalid QR dataUrl
      }
    }

    y += bannerH + layout.bannerGap;
    return y;
  };

  const drawTableHeaders = (startY: number): number => {
    let y = startY;
    let x = marginX;

    doc.setFont(pdfFontName, 'bold');
    doc.setFontSize(layout.skuFontPt);
    const matH = layout.matH;
    const preMatW = wSr + wVeh + wRoute + wAg + wDr + wSo + wSoDate + wDistCh + wPlant;
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(100, 116, 139);
    doc.rect(x, y, preMatW, matH, 'FD');
    x += preMatW;

    doc.rect(x, y, wParty, matH, 'FD');
    doc.setTextColor(71, 85, 105);
    doc.text('Material Code ->', x + wParty - 1.2, y + matH * 0.68, { align: 'right' });
    x += wParty;

    products.forEach((p, idx) => {
      doc.setFillColor(241, 245, 249);
      doc.rect(x, y, wSku, matH, 'FD');
      doc.setTextColor(30, 41, 59);
      const fitted = layout.matLayouts[idx] || fitMaterialCodeCell(p.materialCode, wSku, layout.skuFontPt);
      doc.setFont(pdfFontName, 'bold');
      doc.setFontSize(fitted.fontPt);
      if (fitted.lines.length <= 1) {
        const lineText = fitted.lines[0] || toPdfAscii(p.materialCode);
        const baselineY = y + matH / 2 + fitted.fontPt * 0.13;
        doc.text(lineText, x + wSku / 2, baselineY, {
          align: 'center',
        });
      } else {
        const step = Math.max(1.85, fitted.fontPt * 0.42);
        const blockH = fitted.lines.length * step;
        const firstLineY = y + (matH - blockH) / 2 + step * 0.72;
        fitted.lines.forEach((ln, lIdx) => {
          doc.text(ln, x + wSku / 2, firstLineY + lIdx * step, {
            align: 'center',
          });
        });
      }
      x += wSku;
    });

    doc.setFont(pdfFontName, 'bold');
    doc.setFontSize(layout.skuFontPt);
    doc.setFillColor(248, 250, 252);
    doc.rect(x, y, wTot, matH, 'FD');
    x += wTot;
    if (wRem > 0) {
      doc.rect(x, y, wRem, matH, 'FD');
    }
    y += matH;

    doc.setFont(pdfFontName, 'bold');
    doc.setFontSize(layout.skuFontPt);
    const descH = layout.descH;
    const descStep = layout.descStep;

    x = marginX;
    const staticCols: Array<{ label: string; w: number; align: 'center' | 'left' | 'right' }> = [
      { label: 'SR', w: wSr, align: 'center' },
      ...(wVeh > 0 ? [{ label: 'Vehicle No', w: wVeh, align: 'left' as const }] : []),
      ...(wRoute > 0 ? [{ label: 'Route', w: wRoute, align: 'center' as const }] : []),
      ...(wAg > 0 ? [{ label: 'AG', w: wAg, align: 'center' as const }] : []),
      ...(wDr > 0 ? [{ label: 'DR Code', w: wDr, align: 'left' as const }] : []),
      ...(wSo > 0 ? [{ label: 'Sales Order', w: wSo, align: 'left' as const }] : []),
      ...(wSoDate > 0 ? [{ label: 'SO Date', w: wSoDate, align: 'center' as const }] : []),
      ...(wDistCh > 0 ? [{ label: 'Dist Chl', w: wDistCh, align: 'center' as const }] : []),
      ...(wPlant > 0 ? [{ label: 'Plant', w: wPlant, align: 'center' as const }] : []),
      { label: 'Farmer / Party Name', w: wParty, align: 'left' },
    ];

    const hdr2FillRgb: [number, number, number] = useColorPrint
      ? colorHdrFillRgb
      : [226, 232, 240];
    const hdr2TextRgb: [number, number, number] = useColorPrint
      ? [255, 255, 255]
      : [15, 23, 42];

    staticCols.forEach((col) => {
      doc.setFillColor(hdr2FillRgb[0], hdr2FillRgb[1], hdr2FillRgb[2]);
      doc.rect(x, y, col.w, descH, 'FD');
      doc.setTextColor(hdr2TextRgb[0], hdr2TextRgb[1], hdr2TextRgb[2]);
      const tx =
        col.align === 'center' ? x + col.w / 2 : col.align === 'right' ? x + col.w - 1.0 : x + 1.0;
      doc.text(col.label, tx, y + descH / 2 + 0.8, {
        align: col.align,
        maxWidth: Math.max(4, col.w - 1.4),
      });
      x += col.w;
    });

    products.forEach((_p, idx) => {
      doc.setFillColor(hdr2FillRgb[0], hdr2FillRgb[1], hdr2FillRgb[2]);
      doc.rect(x, y, wSku, descH, 'FD');
      doc.setTextColor(hdr2TextRgb[0], hdr2TextRgb[1], hdr2TextRgb[2]);
      const lines = layout.descLinesByProd[idx];
      const textBlockH = lines.length * descStep;
      const startTextY = y + Math.max(1.8, (descH - textBlockH) / 2 + descStep * 0.65);
      lines.forEach((ln, lIdx) => {
        doc.text(ln, x + wSku / 2, startTextY + lIdx * descStep, {
          align: 'center',
          maxWidth: Math.max(4, wSku - 0.8),
        });
      });
      x += wSku;
    });

    doc.setFillColor(hdr2FillRgb[0], hdr2FillRgb[1], hdr2FillRgb[2]);
    doc.rect(x, y, wTot, descH, 'FD');
    doc.setTextColor(hdr2TextRgb[0], hdr2TextRgb[1], hdr2TextRgb[2]);
    doc.text('TOTAL', x + wTot / 2, y + descH / 2 + 0.8, { align: 'center' });
    x += wTot;

    if (wRem > 0) {
      doc.setFillColor(hdr2FillRgb[0], hdr2FillRgb[1], hdr2FillRgb[2]);
      doc.rect(x, y, wRem, descH, 'FD');
      doc.setTextColor(hdr2TextRgb[0], hdr2TextRgb[1], hdr2TextRgb[2]);
      doc.text('Remark', x + 1.0, y + descH / 2 + 0.8);
    }

    return y + descH;
  };

  let curY = drawHeaderBanner();
  curY = drawTableHeaders(curY);
  let pageNo = 1;

  const drawFooter = (pNo: number) => {
    doc.setFont(pdfFontName, 'normal');
    doc.setFontSize(halfPage ? 6.1 : 6.8);
    doc.setTextColor(100, 116, 139);
    const footerY = halfPage ? Math.min(curY + 3.2, pageHeight * 0.492) : pageHeight - 2.6;
    doc.text(
      toPdfAscii(
        `${brandTitle} - ${matrix.vehicleNo} (${matrix.colorCode}) | Demand ${matrix.demandId}${
          halfPage ? ' | HALF-PAGE 50% A4 AUTO-FIT' : fitOnePage ? ' | 1-PAGE A4 AUTO-FIT' : ''
        }`
      ),
      marginX,
      footerY
    );
    doc.text(`Page ${pNo}`, pageWidth - marginX, footerY, { align: 'right' });

    if (halfPage && showCutLine && pNo === 1) {
      const cutY = pageHeight * 0.5;
      doc.setDrawColor(100, 116, 139);
      doc.setLineDashPattern([2, 1.5], 0);
      doc.line(marginX, cutY, pageWidth - marginX, cutY);
      doc.setLineDashPattern([], 0);
      doc.setFontSize(6.4);
      doc.text('--- CUT / FOLD HALF A4 SHEET ---', pageWidth / 2, cutY + 2.8, {
        align: 'center',
      });
    }
  };

  const lineStep = layout.lineStep;
  const plantStyleMap = buildDemandPlantStyleMap(matrix.rows);
  const distStyleMap = buildDemandDistChannelStyleMap(matrix.rows);

  matrix.rows.forEach((row, rIdx) => {
    const rLayout = layout.rowLayouts[rIdx];
    const rowH = rLayout.rowH;

    // Only paginate in Custom Scale mode; Full 1-Page & Half-Page force-fit cleanly onto Page 1
    if (!fitOnePage && curY + rowH > targetMaxY) {
      drawFooter(pageNo);
      doc.addPage();
      pageNo += 1;
      curY = drawTableHeaders(topY);
    }

    let x = marginX;
    const isAlt = rIdx % 2 === 1;
    const fillRgb: [number, number, number] = useColorPrint
      ? isAlt
        ? colorRowFillRgb
        : [255, 255, 255]
      : isAlt
      ? [248, 250, 252]
      : [255, 255, 255];

    const drawCell = (
      w: number,
      txt: string | string[],
      align: 'center' | 'left' | 'right',
      bold = false,
      subLineTag?: string,
      cellColors?: {
        fillRgb?: [number, number, number];
        textRgb?: [number, number, number];
        subTagTextRgb?: [number, number, number];
      }
    ) => {
      const cFill = cellColors?.fillRgb || fillRgb;
      const cText = cellColors?.textRgb || (useColorPrint ? colorRowFontRgb : [15, 23, 42]);
      doc.setFillColor(cFill[0], cFill[1], cFill[2]);
      doc.setDrawColor(148, 163, 184);
      doc.rect(x, curY, w, rowH, 'FD');
      doc.setFont(pdfFontName, bold ? 'bold' : 'normal');
      doc.setFontSize(layout.bodyFontPt);
      doc.setTextColor(cText[0], cText[1], cText[2]);
      const innerCellW = Math.max(3.5, w - 1.6);
      const rawArr = Array.isArray(txt) ? txt : [txt];
      const arr = rawArr.flatMap((item) => {
        const clean = toPdfAscii(item);
        if (!clean) return [''];
        const split = doc.splitTextToSize(clean, innerCellW) as string[];
        return split.length > 0 ? split : [clean];
      });
      const hasSub = Boolean(subLineTag);
      const totalLines = arr.length + (hasSub ? 1 : 0);
      const blockH = totalLines * lineStep;
      const startTxtY = curY + Math.max(1.9, (rowH - blockH) / 2 + lineStep * 0.72);
      arr.forEach((cleanLn, i) => {
        const tx = align === 'center' ? x + w / 2 : align === 'right' ? x + w - 1.0 : x + 1.0;
        doc.text(cleanLn, tx, startTxtY + i * lineStep, {
          align,
          maxWidth: innerCellW + 0.4,
        });
      });
      if (hasSub && subLineTag) {
        const subRgb = cellColors?.subTagTextRgb || [71, 85, 105];
        doc.setFont(pdfFontName, 'normal');
        doc.setFontSize(Math.max(4.0, layout.bodyFontPt - 1.2));
        doc.setTextColor(subRgb[0], subRgb[1], subRgb[2]);
        const tx = align === 'center' ? x + w / 2 : align === 'right' ? x + w - 1.0 : x + 1.0;
        doc.text(toPdfAscii(subLineTag), tx, startTxtY + arr.length * lineStep, {
          align,
          maxWidth: Math.max(3.5, w - 1.2),
        });
      }
      x += w;
    };

    drawCell(wSr, String(rIdx + 1), 'center');
    if (wVeh > 0) drawCell(wVeh, row.vehicleNo || matrix.vehicleNo || '', 'left');
    if (wRoute > 0) drawCell(wRoute, row.route || '', 'center');
    if (wAg > 0) drawCell(wAg, row.agNo || '', 'center', Boolean(row.agNo));
    if (wDr > 0) drawCell(wDr, row.drCode || '', 'left');
    if (wSo > 0) drawCell(wSo, row.salesOrder || '', 'left');
    if (wSoDate > 0) {
      drawCell(wSoDate, row.orderDate ? formatDisplayDate(row.orderDate) : '-', 'center');
    }
    if (wDistCh > 0) {
      const distCode = normalizeDistChannelCode(row.distributionChannel);
      const distStyle = distCode ? distStyleMap.get(distCode) : undefined;
      drawCell(
        wDistCh,
        row.distributionChannel || '-',
        'center',
        Boolean(distStyle),
        undefined,
        useColorPrint && distStyle
          ? { fillRgb: distStyle.rgbFill, textRgb: distStyle.rgbText }
          : undefined
      );
    }
    if (wPlant > 0) {
      const plantSummary = summarizeRowPlants(row.plantCodes, row.quantities, row.plantCode);
      const rowPlantCodes = splitRowPlantCodes(plantSummary);
      const formattedPlants =
        rowPlantCodes.length > 0
          ? rowPlantCodes
              .map((p) => {
                const st = plantStyleMap.get(p);
                return st ? `${st.shortCode}:${p}` : p;
              })
              .join(' / ')
          : '-';
      const firstPlantStyle = rowPlantCodes.length > 0 ? plantStyleMap.get(rowPlantCodes[0]) : undefined;
      drawCell(
        wPlant,
        formattedPlants,
        'center',
        true,
        undefined,
        useColorPrint && firstPlantStyle
          ? { fillRgb: firstPlantStyle.rgbFill, textRgb: firstPlantStyle.rgbText }
          : undefined
      );
    }
    drawCell(wParty, rLayout.partyLines, 'left', true);

    let rowSum = 0;
    products.forEach((p) => {
      const q = Number(row.quantities[p.key]) || 0;
      rowSum += q;
      const li = showLineItemNo ? (row.lineItemNos?.[p.key] || '').trim() : '';
      const itemPlant = showPlantCode
        ? normalizeBadgePlantCode(normalizePlantCode(row.plantCodes?.[p.key] || row.plantCode))
        : '';
      const itemPlantStyle =
        itemPlant && !itemPlant.includes('/') ? plantStyleMap.get(itemPlant) : undefined;
      const subParts: string[] = [];
      if (q > 0 && li) subParts.push(`#${li}`);
      if (q > 0 && itemPlant) {
        subParts.push(itemPlantStyle ? `${itemPlantStyle.shortCode}:${itemPlant}` : `P:${itemPlant}`);
      }
      const subTag = subParts.length > 0 ? subParts.join(' ') : undefined;
      drawCell(
        wSku,
        q > 0 ? String(q) : '',
        'center',
        q > 0 && boldNumbers,
        subTag,
        useColorPrint && itemPlantStyle ? { subTagTextRgb: itemPlantStyle.rgbText } : undefined
      );
    });

    drawCell(wTot, String(rowSum), 'right', true);
    if (wRem > 0) {
      drawCell(wRem, rLayout.remarkLines.length > 0 ? rLayout.remarkLines : '', 'left');
    }

    curY += rowH;
  });

  const totRowH = layout.totRowH;
  if (!fitOnePage && curY + totRowH > targetMaxY) {
    drawFooter(pageNo);
    doc.addPage();
    pageNo += 1;
    curY = drawTableHeaders(topY);
  }

  let fx = marginX;
  const labelW = wSr + wVeh + wRoute + wAg + wDr + wSo + wSoDate + wDistCh + wPlant + wParty;
  const totFillRgb: [number, number, number] = useColorPrint ? colorRowFillRgb : [226, 232, 240];
  const totTextRgb: [number, number, number] = useColorPrint ? colorRowFontRgb : [15, 23, 42];
  doc.setFillColor(totFillRgb[0], totFillRgb[1], totFillRgb[2]);
  doc.setDrawColor(71, 85, 105);
  doc.rect(fx, curY, labelW, totRowH, 'FD');
  doc.setFont(pdfFontName, 'bold');
  doc.setFontSize(Math.max(4.8, layout.bodyFontPt + 0.2));
  doc.setTextColor(totTextRgb[0], totTextRgb[1], totTextRgb[2]);
  const totBaselineY = curY + Math.max(2.3, totRowH * 0.68);
  doc.text(`TOTAL (${matrix.rows.length} PARTIES)`, fx + labelW - 1.8, totBaselineY, {
    align: 'right',
  });
  fx += labelW;

  products.forEach((p) => {
    doc.setFillColor(totFillRgb[0], totFillRgb[1], totFillRgb[2]);
    doc.rect(fx, curY, wSku, totRowH, 'FD');
    const cTot = colTotals[p.key] || 0;
    doc.text(cTot > 0 ? String(cTot) : '0', fx + wSku / 2, totBaselineY, {
      align: 'center',
    });
    fx += wSku;
  });

  const totGrandFillRgb: [number, number, number] = useColorPrint ? colorRowFillRgb : [203, 213, 225];
  doc.setFillColor(totGrandFillRgb[0], totGrandFillRgb[1], totGrandFillRgb[2]);
  doc.rect(fx, curY, wTot, totRowH, 'FD');
  doc.text(String(grandTotal), fx + wTot - 1.2, totBaselineY, { align: 'right' });
  fx += wTot;

  if (wRem > 0) {
    doc.setFillColor(totFillRgb[0], totFillRgb[1], totFillRgb[2]);
    doc.rect(fx, curY, wRem, totRowH, 'FD');
    doc.text(`${weight.totalMt.toFixed(2)} MT`, fx + 1.2, totBaselineY);
  }

  if (
    branding?.showStampOnDemand &&
    (branding.stampDataUrl || branding.signatureDataUrl)
  ) {
    const afterTotY = curY + totRowH;
    const availH = (halfPage ? pageHeight * 0.48 : pageHeight - 6) - afterTotY;
    if (availH >= 15) {
      const boxH = Math.min(22, availH - 2);
      const rightEdge = pageWidth - marginX;
      let cursorX = rightEdge;
      if (branding.signatureDataUrl) {
        const sigW = Math.min(28, boxH * 2.1);
        const sigH = Math.min(11, boxH * 0.55);
        cursorX -= sigW;
        try {
          const fmt = branding.signatureDataUrl.startsWith('data:image/jpeg') ? 'JPEG' : 'PNG';
          doc.addImage(branding.signatureDataUrl, fmt, cursorX, afterTotY + 2, sigW, sigH, undefined, 'FAST');
        } catch {
          // ignore
        }
        doc.setFont(pdfFontName, 'bold');
        doc.setFontSize(6.2);
        doc.setTextColor(15, 23, 42);
        doc.text(
          toPdfAscii(
            branding.signatoryName.trim() ||
              branding.signatoryDesignation.trim() ||
              'Authorized Signatory'
          ),
          rightEdge,
          afterTotY + boxH - 1.5,
          { align: 'right' }
        );
      }
      if (branding.stampDataUrl) {
        const isRect = branding.stampStyle?.shape === 'rect';
        const stH = Math.min(isRect ? 13 : 17, boxH - 1);
        const stW = isRect ? stH * 2.1 : stH;
        cursorX -= stW + 3;
        try {
          const fmt = branding.stampDataUrl.startsWith('data:image/jpeg') ? 'JPEG' : 'PNG';
          doc.addImage(branding.stampDataUrl, fmt, cursorX, afterTotY + 1.5, stW, stH, undefined, 'FAST');
        } catch {
          // ignore
        }
      }
    }
  }

  drawFooter(pageNo);
  return doc;
}

export function buildDemandPdfFileName(matrix: DemandMatrixData): string {
  const safeVeh = (matrix.vehicleNo || 'TRUCK').replace(/[^A-Za-z0-9_-]/g, '_');
  const safeColor = (matrix.colorCode || 'CLR').replace(/[^A-Za-z0-9_-]/g, '_');
  return `Demand_${safeVeh}_${safeColor}_${matrix.demandId}.pdf`;
}

export function downloadDemandPdf(matrix: DemandMatrixData, options: DemandPdfOptions = {}): void {
  const doc = buildDemandPdfDoc(matrix, options);
  doc.save(buildDemandPdfFileName(matrix));
}

export function createDemandPdfBlobUrl(
  matrix: DemandMatrixData,
  options: DemandPdfOptions = {}
): string {
  const doc = buildDemandPdfDoc(matrix, options);
  const blob = doc.output('blob');
  return URL.createObjectURL(blob);
}
