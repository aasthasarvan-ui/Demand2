import { jsPDF } from 'jspdf';
import QRCode from 'qrcode';
import { DemandLogisticsMeta, DemandMatrixData, WorkspaceBrandingConfig } from '../types/demand';
import {
  buildDemandDistChannelStyleMap,
  buildDemandPlantStyleMap,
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
    branding,
  } = options;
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

  let wSr = 6.5;
  let wVeh = showVehCol ? 17.5 : 0;
  let wRoute = showRouteCol ? 10 : 0;
  let wAg = showAgCol ? 9.5 : 0;
  let wDr = showDrCol ? 15.5 : 0;
  let wSo = showSoCol ? 19.5 : 0;
  let wSoDate = showSoDateCol ? 16 : 0;
  let wDistCh = showDistChCol ? 13 : 0;
  let wPlant = showPlantCode ? 12.5 : 0;
  let wTot = 11.5;
  let wRem = hasAnyRemark ? 19 : 0;
  const wPartyMin = orientation === 'landscape' ? 30 : 21;
  const wPartyDefault = orientation === 'landscape' ? 40 : 27;

  const skuCount = Math.max(1, products.length);
  const minDesiredSkuTotal = skuCount * (orientation === 'landscape' ? 9.5 : 7.5);
  let nonSkuBase =
    wSr + wVeh + wRoute + wAg + wDr + wSo + wSoDate + wDistCh + wPlant + wPartyDefault + wTot + wRem;

  // Compress fixed text columns smoothly if a wide SKU count needs horizontal breathing room
  if (usableWidth - nonSkuBase < minDesiredSkuTotal) {
    const targetNonSkuMax = Math.max(
      wSr + wPartyMin + wTot + 10,
      usableWidth - skuCount * (orientation === 'landscape' ? 8.2 : 6.4)
    );
    if (nonSkuBase > targetNonSkuMax && nonSkuBase > 0) {
      const hRatio = Math.max(0.68, targetNonSkuMax / nonSkuBase);
      wSr = Math.max(5.2, wSr * hRatio);
      if (wVeh > 0) wVeh = Math.max(13, wVeh * hRatio);
      if (wRoute > 0) wRoute = Math.max(7.5, wRoute * hRatio);
      if (wAg > 0) wAg = Math.max(7.5, wAg * hRatio);
      if (wDr > 0) wDr = Math.max(12.5, wDr * hRatio);
      if (wSo > 0) wSo = Math.max(15.5, wSo * hRatio);
      if (wSoDate > 0) wSoDate = Math.max(13, wSoDate * hRatio);
      if (wDistCh > 0) wDistCh = Math.max(9.5, wDistCh * hRatio);
      if (wPlant > 0) wPlant = Math.max(9.5, wPlant * hRatio);
      if (wRem > 0) wRem = Math.max(14, wRem * hRatio);
      wTot = Math.max(9.5, wTot * hRatio);
      nonSkuBase =
        wSr + wVeh + wRoute + wAg + wDr + wSo + wSoDate + wDistCh + wPlant + wPartyDefault * hRatio + wTot + wRem;
    }
  }

  const fixedMinusPartyAndSkus =
    wSr + wVeh + wRoute + wAg + wDr + wSo + wSoDate + wDistCh + wPlant + wTot + wRem;
  const rawRemainingForSkus = Math.max(skuCount * 5.6, usableWidth - fixedMinusPartyAndSkus - wPartyMin);
  const wSku = Math.max(5.6, Math.min(26, rawRemainingForSkus / skuCount));
  const usedSkuTotal = wSku * skuCount;
  const wParty = Math.max(wPartyMin, usableWidth - (fixedMinusPartyAndSkus + usedSkuTotal));

  const customZoomFactor =
    effectiveFitMode === 'custom_scale'
      ? Math.max(0.35, Math.min(1.25, customScalePct / 100))
      : 1;
  const clampUserFontScale =
    Math.max(0.65, Math.min(1.3, fontScale)) * customZoomFactor * fontFamilyCompactMul;

  const hasMetaLine = Boolean(
    meta && (meta.driverName || meta.transporterName || meta.lrChallanNo || meta.kantaNetMt)
  );

  const fitMaterialCodeCell = (
    rawCode: string,
    cellW: number,
    preferredPt: number
  ): { fontPt: number; lines: string[] } => {
    const codeStr = toPdfAscii(rawCode).trim();
    if (!codeStr) return { fontPt: preferredPt, lines: [''] };
    const innerW = Math.max(4.6, cellW - 0.7);
    doc.setFont(pdfFontName, 'bold');

    // Step 1: Try keeping full material code on 1 crisp line by scaling font size down smoothly
    const startPt = Math.min(preferredPt, 7.2);
    for (let pt = startPt; pt >= 3.1; pt -= 0.25) {
      doc.setFontSize(pt);
      if (doc.getTextWidth(codeStr) <= innerW) {
        return { fontPt: pt, lines: [codeStr] };
      }
    }

    // Step 2: Very narrow SKU column with extra-long code -> cleanly wrap into 2 full lines (never drop characters)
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

  // Compute complete vertical layout at a given vertical compression multiplier `vComp` (1.0 = full natural)
  const measureLayout = (vComp: number) => {
    const baseSkuPt =
      (skuCount > 16 ? 5.4 : skuCount > 11 ? 6.2 : skuCount > 7 ? 6.8 : 7.5) * clampUserFontScale;
    const baseBodyPt =
      (skuCount > 16 ? 5.8 : skuCount > 11 ? 6.5 : 7.3) * clampUserFontScale;

    const fontShrink = vComp < 0.92 ? Math.max(0.6, Math.pow(vComp, 0.55)) : 1;
    const skuFontPt = Math.max(4.4, baseSkuPt * fontShrink);
    const bodyFontPt = Math.max(4.6, baseBodyPt * fontShrink);

    const bannerRawH = hasMetaLine ? 18.5 : 14;
    const bannerH = Math.max(9.2, bannerRawH * (halfPage ? Math.min(0.76, vComp + 0.08) : Math.max(0.66, vComp)));
    const bannerGap = Math.max(1.0, (halfPage ? 1.4 : 2.3) * Math.max(0.55, vComp));

    const matLayouts = products.map((p) => fitMaterialCodeCell(p.materialCode, wSku, skuFontPt));
    const maxMatLines = Math.max(1, ...matLayouts.map((m) => m.lines.length));
    const matH =
      maxMatLines >= 2
        ? Math.max(5.4, (halfPage ? 5.8 : 7.4) * Math.max(0.68, vComp))
        : Math.max(3.4, (halfPage ? 4.0 : 5.2) * Math.max(0.62, vComp));

    doc.setFont(pdfFontName, 'bold');
    doc.setFontSize(skuFontPt);
    const maxDescLineCount = vComp < 0.6 ? 2 : halfPage ? 3 : 4;
    const descLinesByProd = products.map((p) => {
      const wrapped = doc.splitTextToSize(
        toPdfAscii(p.productDescription || p.materialCode),
        Math.max(4, wSku - 1.2)
      ) as string[];
      return wrapped.slice(0, maxDescLineCount);
    });
    const maxDescLines = Math.max(1, ...descLinesByProd.map((arr) => arr.length));
    const descStep = Math.max(1.75, (halfPage ? 2.25 : 2.85) * Math.max(0.62, vComp));
    const descH = Math.max(4.2, maxDescLines * descStep + Math.max(0.9, 2.0 * vComp));

    const lineStep = Math.max(1.8, (halfPage ? 2.25 : 2.95) * Math.max(0.6, vComp));
    const cellPadY = Math.max(0.75, (halfPage ? 1.0 : 1.9) * Math.max(0.45, vComp));
    const minRowH = Math.max(2.9, 5.8 * vComp * customZoomFactor);

    doc.setFont(pdfFontName, 'normal');
    doc.setFontSize(bodyFontPt);
    const maxPartyLines = vComp < 0.58 || halfPage ? 2 : 3;

    const rowLayouts: ComputedRowLayout[] = matrix.rows.map((row) => {
      const partyText = toPdfAscii(row.partyName || '');
      const partyLines = (
        doc.splitTextToSize(partyText, Math.max(12, wParty - 2.0)) as string[]
      ).slice(0, maxPartyLines);

      const remarks: string[] = [];
      if (row.multiSoCount >= 2) remarks.push(`${row.multiSoCount} SOs`);
      if (row.isManual) remarks.push('MANUAL');
      if ((row.channel && row.channel !== 'STANDARD') || row.posCode) {
        remarks.push(formatDispatchChannelLabel(row.channel, row.posCode));
      }
      const remarkStr = toPdfAscii(remarks.join(' | '));
      const remarkLines =
        wRem > 0 && remarkStr
          ? (doc.splitTextToSize(remarkStr, Math.max(8, wRem - 1.8)) as string[]).slice(0, 2)
          : [];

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
        hasAnyLineItemInRow ? 2 : 1
      );
      const rowH = Math.max(minRowH, maxLines * lineStep + cellPadY);
      return { partyLines, remarkLines, hasAnyLineItemInRow, rowH };
    });

    const totRowH = Math.max(3.6, (halfPage ? 4.6 : 6.5) * Math.max(0.6, vComp) * Math.min(1.15, customZoomFactor));
    const rowsHeightSum = rowLayouts.reduce((s, r) => s + r.rowH, 0);
    const projectedBottomY = topY + bannerH + bannerGap + matH + descH + rowsHeightSum + totRowH;

    return {
      vComp,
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
    while (layout.projectedBottomY > targetMaxY && iter < 8 && layout.vComp > 0.34) {
      const usableSpan = Math.max(20, targetMaxY - topY);
      const currentSpan = Math.max(20, layout.projectedBottomY - topY);
      const ratio = usableSpan / currentSpan;
      const nextComp = Math.max(0.34, layout.vComp * ratio * 0.96);
      if (Math.abs(nextComp - layout.vComp) < 0.01) {
        layout = measureLayout(Math.max(0.34, layout.vComp - 0.04));
      } else {
        layout = measureLayout(nextComp);
      }
      iter += 1;
    }
  }

  const drawHeaderBanner = (): number => {
    let y = topY;
    const bannerH = layout.bannerH;
    const compactBanner = bannerH < 13.5;
    const hasQr = Boolean(qrDataUrl);
    const qrBoxMm = hasQr ? Math.min(19, bannerH - 0.8) : 0;
    const textBoxW = hasQr ? usableWidth - qrBoxMm - 3 : usableWidth;

    doc.setFillColor(241, 245, 249);
    doc.setDrawColor(148, 163, 184);
    doc.rect(marginX, y, usableWidth, bannerH, 'FD');

    doc.setFont(pdfFontName, 'bold');
    doc.setFontSize(compactBanner ? 8.8 : 10.8);
    doc.setTextColor(15, 23, 42);
    const titleStr = toPdfAscii(
      `VEHICLE DEMAND SHEET - ${matrix.vehicleNo || 'ALL'} (${matrix.colorCode || 'CLR'})`
    );
    doc.text(titleStr, marginX + 2.5, y + bannerH * (hasMetaLine ? 0.27 : 0.36), {
      maxWidth: textBoxW - 5,
    });

    doc.setFont(pdfFontName, 'normal');
    doc.setFontSize(compactBanner ? 6.4 : 7.7);
    doc.setTextColor(51, 65, 85);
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

    staticCols.forEach((col) => {
      doc.setFillColor(226, 232, 240);
      doc.rect(x, y, col.w, descH, 'FD');
      doc.setTextColor(15, 23, 42);
      const tx =
        col.align === 'center' ? x + col.w / 2 : col.align === 'right' ? x + col.w - 1.0 : x + 1.0;
      doc.text(col.label, tx, y + descH / 2 + 0.8, {
        align: col.align,
        maxWidth: Math.max(4, col.w - 1.4),
      });
      x += col.w;
    });

    products.forEach((_p, idx) => {
      doc.setFillColor(226, 232, 240);
      doc.rect(x, y, wSku, descH, 'FD');
      doc.setTextColor(15, 23, 42);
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

    doc.setFillColor(226, 232, 240);
    doc.rect(x, y, wTot, descH, 'FD');
    doc.text('TOTAL', x + wTot / 2, y + descH / 2 + 0.8, { align: 'center' });
    x += wTot;

    if (wRem > 0) {
      doc.setFillColor(226, 232, 240);
      doc.rect(x, y, wRem, descH, 'FD');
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
    const fillRgb: [number, number, number] = isAlt ? [248, 250, 252] : [255, 255, 255];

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
      const cText = cellColors?.textRgb || [15, 23, 42];
      doc.setFillColor(cFill[0], cFill[1], cFill[2]);
      doc.setDrawColor(148, 163, 184);
      doc.rect(x, curY, w, rowH, 'FD');
      doc.setFont(pdfFontName, bold ? 'bold' : 'normal');
      doc.setFontSize(layout.bodyFontPt);
      doc.setTextColor(cText[0], cText[1], cText[2]);
      const arr = Array.isArray(txt) ? txt : [txt];
      const hasSub = Boolean(subLineTag);
      const totalLines = arr.length + (hasSub ? 1 : 0);
      const blockH = totalLines * lineStep;
      const startTxtY = curY + Math.max(1.9, (rowH - blockH) / 2 + lineStep * 0.72);
      arr.forEach((ln, i) => {
        const cleanLn = toPdfAscii(ln);
        const tx = align === 'center' ? x + w / 2 : align === 'right' ? x + w - 1.0 : x + 1.0;
        doc.text(cleanLn, tx, startTxtY + i * lineStep, {
          align,
          maxWidth: Math.max(3.5, w - 1.4),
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
        distStyle ? { fillRgb: distStyle.rgbFill, textRgb: distStyle.rgbText } : undefined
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
        firstPlantStyle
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
        itemPlantStyle ? { subTagTextRgb: itemPlantStyle.rgbText } : undefined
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
  doc.setFillColor(226, 232, 240);
  doc.setDrawColor(71, 85, 105);
  doc.rect(fx, curY, labelW, totRowH, 'FD');
  doc.setFont(pdfFontName, 'bold');
  doc.setFontSize(Math.max(4.8, layout.bodyFontPt + 0.2));
  doc.setTextColor(15, 23, 42);
  const totBaselineY = curY + Math.max(2.3, totRowH * 0.68);
  doc.text(`TOTAL (${matrix.rows.length} PARTIES)`, fx + labelW - 1.8, totBaselineY, {
    align: 'right',
  });
  fx += labelW;

  products.forEach((p) => {
    doc.setFillColor(226, 232, 240);
    doc.rect(fx, curY, wSku, totRowH, 'FD');
    const cTot = colTotals[p.key] || 0;
    doc.text(cTot > 0 ? String(cTot) : '0', fx + wSku / 2, totBaselineY, {
      align: 'center',
    });
    fx += wSku;
  });

  doc.setFillColor(203, 213, 225);
  doc.rect(fx, curY, wTot, totRowH, 'FD');
  doc.text(String(grandTotal), fx + wTot - 1.2, totBaselineY, { align: 'right' });
  fx += wTot;

  if (wRem > 0) {
    doc.setFillColor(226, 232, 240);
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
