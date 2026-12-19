import { jsPDF } from 'jspdf';
import {
  ArchiveRecord,
  DemandLogisticsMeta,
  DemandMatrixData,
  WorkspaceBrandingConfig,
} from '../types/demand';
import { formatDisplayDate, parseUnitWeightKg } from './demandEngine';
import { getDisplayBrandName } from './documentBranding';

export interface DeliverySlipSkuLine {
  materialCode: string;
  description: string;
  bags: number;
  mt: number;
}

export interface PartyDeliverySlipItem {
  stopNo: number;
  agNo: string;
  drCode: string;
  posCode: string;
  partyName: string;
  salesOrder: string;
  route: string;
  sapObdNo: string;
  totalBags: number;
  totalMt: number;
  skus: DeliverySlipSkuLine[];
}

function toPdfAscii(input: string): string {
  return String(input || '')
    .replace(/[\u2014\u2013]/g, '-')
    .replace(/\u2192/g, '->')
    .replace(/\u20B9/g, 'Rs.')
    .replace(/\u2022/g, '*')
    .replace(/\u2026/g, '...')
    .replace(/[^\x20-\x7E\n\r]/g, '');
}

export function buildPartyDeliverySlipItems(params: {
  matrix: DemandMatrixData;
  archive: ArchiveRecord[];
  defaultBagWeightKg?: number;
}): PartyDeliverySlipItem[] {
  const { matrix, archive, defaultBagWeightKg = 50 } = params;

  const obdByDr = new Map<string, string>();
  let demandFallbackObd = '';
  for (const rec of archive) {
    if (rec.demandId !== matrix.demandId) continue;
    const obd = (rec.sapObdNo || '').trim();
    if (!obd) continue;
    if (!demandFallbackObd) demandFallbackObd = obd;
    const dr = (rec.drCode || '').trim().toUpperCase();
    const ag = (rec.agNo || '').trim().toUpperCase();
    if (dr && !obdByDr.has(dr)) obdByDr.set(dr, obd);
    if (ag && !obdByDr.has(`AG:${ag}`)) obdByDr.set(`AG:${ag}`, obd);
  }

  const items: PartyDeliverySlipItem[] = [];
  matrix.rows.forEach((row) => {
    const skus: DeliverySlipSkuLine[] = [];
    let totalBags = 0;
    let totalKg = 0;
    for (const p of matrix.products) {
      const bags = Number(row.quantities[p.key]) || 0;
      if (bags <= 0) continue;
      const { kg: uKg } = parseUnitWeightKg(p.productDescription, defaultBagWeightKg);
      const lineKg = bags * uKg;
      totalBags += bags;
      totalKg += lineKg;
      skus.push({
        materialCode: p.materialCode,
        description: p.productDescription || p.materialCode,
        bags,
        mt: lineKg / 1000,
      });
    }
    if (totalBags <= 0) return;
    const drUp = (row.drCode || '').trim().toUpperCase();
    const agUp = (row.agNo || '').trim().toUpperCase();
    const matchedObd =
      (drUp && obdByDr.get(drUp)) ||
      (agUp && obdByDr.get(`AG:${agUp}`)) ||
      demandFallbackObd;

    items.push({
      stopNo: items.length + 1,
      agNo: row.agNo || '',
      drCode: row.drCode || '',
      posCode: row.posCode || '',
      partyName: row.partyName || row.drCode || row.agNo || 'Party',
      salesOrder: row.salesOrder || '',
      route: row.route || matrix.route || '',
      sapObdNo: matchedObd || '',
      totalBags,
      totalMt: totalKg / 1000,
      skus,
    });
  });

  return items;
}

export function downloadDeliveryProofSlipsPdf(params: {
  matrix: DemandMatrixData;
  archive: ArchiveRecord[];
  logisticsMeta?: DemandLogisticsMeta;
  defaultBagWeightKg?: number;
  branding?: WorkspaceBrandingConfig;
  layoutMode?: 'auto_one_page' | 'two_col' | 'single_col';
}): number {
  const {
    matrix,
    archive,
    logisticsMeta,
    defaultBagWeightKg = 50,
    branding,
    layoutMode = 'auto_one_page',
  } = params;

  const slips = buildPartyDeliverySlipItems({
    matrix,
    archive,
    defaultBagWeightKg,
  });
  if (slips.length === 0) return 0;

  const firmTitle = toPdfAscii(
    (branding?.companyLegalName || '').trim() || getDisplayBrandName(branding)
  );
  const dateStr = toPdfAscii(formatDisplayDate(matrix.dateTime));
  const totalCount = slips.length;

  const cols =
    layoutMode === 'single_col'
      ? 1
      : layoutMode === 'two_col'
      ? 2
      : slips.length <= 2
      ? 1
      : 2;

  const useLandscape =
    layoutMode === 'auto_one_page' && slips.length >= 5 && slips.length <= 9 && cols === 2;

  const doc = new jsPDF({
    orientation: useLandscape ? 'landscape' : 'portrait',
    unit: 'mm',
    format: 'a4',
    compress: true,
  });

  const pageW = doc.internal.pageSize.getWidth();
  const pageH = doc.internal.pageSize.getHeight();
  const margin = 8;
  const colGap = cols === 2 ? 6 : 0;
  const rowGap = 5;
  const cardW = (pageW - margin * 2 - colGap * (cols - 1)) / cols;

  // Estimate natural card height based on max SKUs
  const maxSkuRows = Math.max(...slips.map((s) => s.skus.length), 1);
  let skuFontSize = 7.4;
  let lineH = 3.8;
  let headerBlockH = 21;
  let footerBlockH = 17;

  let rowsPerPage: number;
  if (layoutMode === 'auto_one_page') {
    const neededRows = Math.ceil(slips.length / cols);
    rowsPerPage = Math.max(1, neededRows);
  } else {
    rowsPerPage = cols === 1 ? Math.min(3, slips.length) : 3;
  }

  const availH = pageH - margin * 2 - rowGap * Math.max(0, rowsPerPage - 1);
  let cardH = Math.floor(availH / rowsPerPage);

  // If auto_one_page compresses tightly for many parties, tighten spacing smoothly
  if (layoutMode === 'auto_one_page') {
    const naturalNeed = headerBlockH + footerBlockH + Math.min(maxSkuRows, 10) * 4.0 + 7;
    if (cardH < naturalNeed) {
      skuFontSize = cardH < 52 ? 6.2 : 6.8;
      lineH = cardH < 52 ? 3.0 : 3.4;
      headerBlockH = cardH < 52 ? 17 : 19;
      footerBlockH = cardH < 52 ? 13 : 15;
    }
  } else {
    cardH = Math.min(cardH, Math.max(66, Math.floor(availH / Math.max(1, rowsPerPage))));
  }

  // Fallback minimum cardH so text never becomes unreadable (>10 slips cleanly paginate)
  const minReadableCardH = 46;
  if (cardH < minReadableCardH) {
    rowsPerPage = Math.max(1, Math.floor(availH / (minReadableCardH + rowGap)));
    cardH = Math.floor((pageH - margin * 2 - rowGap * (rowsPerPage - 1)) / rowsPerPage);
  }

  const slipsPerPage = cols * rowsPerPage;

  const drawSlipCard = (slip: PartyDeliverySlipItem, x: number, y: number, w: number, h: number) => {
    // Outer solid card border
    doc.setDrawColor(40, 48, 60);
    doc.setLineWidth(0.35);
    doc.setLineDashPattern([], 0);
    doc.rect(x, y, w, h);

    // Top banner strip
    const bannerH = 5.5;
    doc.setFillColor(241, 245, 249);
    doc.rect(x, y, w, bannerH, 'F');
    doc.setDrawColor(148, 163, 184);
    doc.setLineWidth(0.2);
    doc.line(x, y + bannerH, x + w, y + bannerH);

    doc.setTextColor(15, 23, 42);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.4);
    doc.text(`${firmTitle} | DELIVERY PROOF`, x + 2, y + 3.8);

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.4);
    doc.text(`STOP ${slip.stopNo}/${totalCount}`, x + w - 2, y + 3.8, { align: 'right' });

    // Meta line 1: Vehicle + Demand + Date
    let cy = y + bannerH + 3.8;
    doc.setFontSize(7.8);
    doc.setFont('helvetica', 'bold');
    const vehText = toPdfAscii(`${matrix.vehicleNo || '-'} (${matrix.colorCode || '-'})`);
    doc.text(vehText, x + 2, cy);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.0);
    doc.text(
      toPdfAscii(`ID: ${matrix.demandId} | ${dateStr}`),
      x + w - 2,
      cy,
      { align: 'right' }
    );

    // Party Info
    cy += 4.0;
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.2);
    const partyTitle = doc.splitTextToSize(toPdfAscii(slip.partyName), w - 4);
    doc.text(partyTitle[0] || '', x + 2, cy);

    cy += 3.6;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.9);
    doc.setTextColor(51, 65, 85);
    const codeParts = [
      slip.agNo ? `AG ${slip.agNo}` : '',
      slip.drCode ? `DR ${slip.drCode}` : '',
      slip.posCode ? `POS ${slip.posCode}` : '',
      slip.route ? `Rt ${slip.route}` : '',
    ].filter(Boolean);
    const refParts = [
      slip.salesOrder ? `SO ${slip.salesOrder}` : '',
      slip.sapObdNo ? `OBD ${slip.sapObdNo}` : '',
      logisticsMeta?.lrChallanNo ? `LR ${logisticsMeta.lrChallanNo}` : '',
    ].filter(Boolean);
    doc.text(
      toPdfAscii([...codeParts, ...refParts].join(' | ')),
      x + 2,
      cy,
      { maxWidth: w - 4 }
    );

    // Material Table
    const tableTop = cy + 2.2;
    const footerHeight = cardH < 54 ? 12.5 : 15;
    const tableBottom = y + h - footerHeight;
    const tblHeaderH = 4.2;

    doc.setFillColor(248, 250, 252);
    doc.rect(x + 2, tableTop, w - 4, tblHeaderH, 'F');
    doc.setDrawColor(148, 163, 184);
    doc.line(x + 2, tableTop, x + w - 2, tableTop);
    doc.line(x + 2, tableTop + tblHeaderH, x + w - 2, tableTop + tblHeaderH);

    doc.setTextColor(15, 23, 42);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(6.8);
    doc.text('SKU / Material', x + 3, tableTop + 3.0);
    doc.text('Bags', x + w - 16, tableTop + 3.0, { align: 'right' });
    doc.text('MT', x + w - 3, tableTop + 3.0, { align: 'right' });

    let ry = tableTop + tblHeaderH + lineH;
    const maxBodyY = tableBottom - 4.4;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(skuFontSize);

    let shownCount = 0;
    for (let i = 0; i < slip.skus.length; i++) {
      const sk = slip.skus[i];
      if (ry > maxBodyY) {
        const remaining = slip.skus.length - shownCount;
        if (remaining > 0) {
          doc.setFont('helvetica', 'italic');
          doc.setFontSize(6.4);
          doc.text(`+ ${remaining} more SKU(s)...`, x + 3, ry - 0.5);
        }
        break;
      }
      const desc = toPdfAscii(sk.description);
      const maxDescW = w - 26;
      const truncated = doc.splitTextToSize(desc, maxDescW)[0] || desc;
      doc.setTextColor(15, 23, 42);
      doc.text(truncated, x + 3, ry - 0.6);
      doc.text(String(sk.bags), x + w - 16, ry - 0.6, { align: 'right' });
      doc.text(sk.mt.toFixed(2), x + w - 3, ry - 0.6, { align: 'right' });
      doc.setDrawColor(226, 232, 240);
      doc.setLineWidth(0.15);
      doc.line(x + 2, ry + 0.5, x + w - 2, ry + 0.5);
      ry += lineH;
      shownCount += 1;
    }

    // Total Bar above Signature Box
    const totY = tableBottom - 3.8;
    doc.setFillColor(241, 245, 249);
    doc.rect(x + 2, totY, w - 4, 4.2, 'F');
    doc.setDrawColor(100, 116, 139);
    doc.setLineWidth(0.2);
    doc.line(x + 2, totY, x + w - 2, totY);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.2);
    doc.setTextColor(15, 23, 42);
    doc.text('TOTAL LOAD', x + 3, totY + 3.0);
    doc.text(`${slip.totalBags} Bags`, x + w - 16, totY + 3.0, { align: 'right' });
    doc.text(`${slip.totalMt.toFixed(2)} MT`, x + w - 3, totY + 3.0, { align: 'right' });

    // Receiver Sign & Shortage Remarks Box
    const sigTop = y + h - footerHeight + 1.4;
    const boxMid = x + w * 0.52;
    doc.setDrawColor(148, 163, 184);
    doc.setLineWidth(0.2);
    doc.line(x + 2, sigTop, x + w - 2, sigTop);
    doc.line(boxMid, sigTop, boxMid, y + h - 1.5);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.3);
    doc.setTextColor(71, 85, 105);
    doc.text('Shortage / Cut / Remarks:', x + 3, sigTop + 3.0);
    doc.text('Receiver Stamp & Sign:', boxMid + 2, sigTop + 3.0);
    doc.setFontSize(6.0);
    doc.text('Date / Time: ____________', boxMid + 2, y + h - 2.3);
  };

  for (let i = 0; i < slips.length; i++) {
    const idxInPage = i % slipsPerPage;
    if (i > 0 && idxInPage === 0) {
      doc.addPage();
    }
    const r = Math.floor(idxInPage / cols);
    const c = idxInPage % cols;
    const x = margin + c * (cardW + colGap);
    const y = margin + r * (cardH + rowGap);

    drawSlipCard(slips[i], x, y, cardW, cardH);

    // Draw dashed cut-lines between rows & columns on this page
    doc.setDrawColor(100, 116, 139);
    doc.setLineWidth(0.25);
    doc.setLineDashPattern([1.8, 1.8], 0);
    if (c === 0 && cols === 2 && idxInPage + 1 < Math.min(slipsPerPage, slips.length - (i - idxInPage))) {
      const cutX = margin + cardW + colGap / 2;
      doc.line(cutX, y, cutX, y + cardH);
    }
    if (c === 0 && r < rowsPerPage - 1 && i + cols < slips.length) {
      const cutY = y + cardH + rowGap / 2;
      doc.line(margin, cutY, pageW - margin, cutY);
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(5.5);
      doc.setTextColor(100, 116, 139);
      doc.text('--- CUT ALONG DASHED LINE ---', pageW / 2, cutY + 1.0, { align: 'center' });
    }
  }

  doc.setLineDashPattern([], 0);
  const safeVeh = (matrix.vehicleNo || matrix.demandId).replace(/[^A-Za-z0-9_-]/g, '_');
  doc.save(`Delivery_Slips_${safeVeh}_${matrix.demandId}.pdf`);
  return slips.length;
}
