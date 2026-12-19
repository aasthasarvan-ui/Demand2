import { jsPDF } from 'jspdf';
import {
  ArchiveRecord,
  DailyPlanVsBillingReport,
  DayCloseRecord,
  DemandLogisticsMeta,
  DemandMatrixData,
  ShortNameAliases,
  WorkspaceBrandingConfig,
} from '../types/demand';
import {
  buildDemandDistChannelStyleMap,
  buildDemandPlantStyleMap,
  normalizeBadgePlantCode,
  normalizeDistChannelCode,
} from './colorEngine';
import {
  computeMatrixWeightSummary,
  enrichMatrixOrderMetadata,
  formatDisplayDate,
  formatDisplayDateTime,
  getDemandMetaEntry,
  normalizePlantCode,
} from './demandEngine';
import { buildDemandPdfDoc, generateQrImageDataUrlSafe } from './demandPdf';
import { loadDemandPrintSettings } from './demandPrintSettings';
import { generateDemandDownloadQr } from './demandQr';
import { getMaterialShortLabel, getPartyShortLabel } from './dispatchExtras';
import { getDisplayBrandName } from './documentBranding';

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
    .replace(/[^\x20-\x7E\n\r]/g, '');
}

/* =========================================================
   #4 MULTI-DEMAND BATCH PRINT (COMBINED DEMAND SHEETS PDF)
   ========================================================= */

export async function buildBatchDemandsPdfDoc(params: {
  matrices: DemandMatrixData[];
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  defaultBagWeightKg?: number;
  branding?: WorkspaceBrandingConfig;
  bwPrint?: boolean;
}): Promise<jsPDF> {
  const {
    matrices,
    archive,
    demandMeta,
    defaultBagWeightKg = 50,
    branding,
    bwPrint = loadDemandPrintSettings().bwHighContrast,
  } = params;
  if (matrices.length === 0) {
    return new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
  }

  let combinedDoc: jsPDF | undefined;
  for (let i = 0; i < matrices.length; i++) {
    const raw = matrices[i];
    const idUp = raw.demandId.trim().toUpperCase();
    const obdNo =
      archive.find((r) => r.demandId.trim().toUpperCase() === idUp && r.sapObdNo?.trim())
        ?.sapObdNo || '';
    const meta = getDemandMetaEntry(demandMeta, raw.demandId);
    let qrDataUrl: string | undefined;
    try {
      const qr = await generateDemandDownloadQr({ matrix: raw, obdNo, logisticsMeta: meta });
      qrDataUrl = qr.dataUrl;
    } catch {
      qrDataUrl = await generateQrImageDataUrlSafe(`${raw.demandId}|${raw.vehicleNo}`);
    }

    combinedDoc = buildDemandPdfDoc(raw, {
      obdNo,
      meta,
      defaultBagWeightKg,
      qrDataUrl,
      bwPrint,
      branding,
      existingDoc: combinedDoc,
    });
  }

  return combinedDoc!;
}

export async function exportBatchDemandsPdf(params: {
  matrices: DemandMatrixData[];
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  defaultBagWeightKg?: number;
  branding?: WorkspaceBrandingConfig;
  bwPrint?: boolean;
}): Promise<void> {
  const doc = await buildBatchDemandsPdfDoc(params);
  const stamp = new Date().toISOString().slice(0, 10);
  doc.save(`Batch_Demands_${params.matrices.length}Trucks_${stamp}.pdf`);
}

/* =========================================================
   #4 MULTI-DEMAND BATCH 80MM THERMAL SLIPS PDF
   ========================================================= */

export async function buildBatchThermalSlipsPdfDoc(params: {
  matrices: DemandMatrixData[];
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  defaultBagWeightKg?: number;
  branding?: WorkspaceBrandingConfig;
  shortNameAliases?: ShortNameAliases;
}): Promise<jsPDF> {
  const {
    matrices,
    archive,
    demandMeta,
    defaultBagWeightKg = 50,
    branding,
    shortNameAliases,
  } = params;
  const pageW = 80;
  if (matrices.length === 0) {
    return new jsPDF({ orientation: 'portrait', unit: 'mm', format: [pageW, 155] });
  }
  const estimateSlipHeight = (mat: DemandMatrixData, meta?: DemandLogisticsMeta): number => {
    const activeProds = mat.products.filter((p) =>
      mat.rows.some((r) => (Number(r.quantities[p.key]) || 0) > 0)
    );
    let extraMetaLines = 4;
    if (meta?.driverName) extraMetaLines += 1;
    if (meta?.lrChallanNo) extraMetaLines += 1;
    if (meta?.freightAmount && meta.freightAmount > 0) extraMetaLines += 1;
    const needed =
      26 +
      extraMetaLines * 4 +
      10 +
      mat.rows.length * 3.6 +
      8 +
      activeProds.length * 3.6 +
      26;
    return Math.max(155, Math.min(340, Math.ceil(needed)));
  };

  const firstEnriched = enrichMatrixOrderMetadata(matrices[0]);
  const firstMeta = getDemandMetaEntry(demandMeta, firstEnriched.demandId);
  const firstPageH = estimateSlipHeight(firstEnriched, firstMeta);

  const doc = new jsPDF({
    orientation: 'portrait',
    unit: 'mm',
    format: [pageW, firstPageH],
    compress: true,
  });

  const brandName = toPdfAscii(getDisplayBrandName(branding).toUpperCase());

  for (let idx = 0; idx < matrices.length; idx++) {
    const matrix = idx === 0 ? firstEnriched : enrichMatrixOrderMetadata(matrices[idx]);
    const meta = idx === 0 ? firstMeta : getDemandMetaEntry(demandMeta, matrix.demandId);
    const slipH = idx === 0 ? firstPageH : estimateSlipHeight(matrix, meta);
    if (idx > 0) doc.addPage([pageW, slipH], 'portrait');

    const idUp = matrix.demandId.trim().toUpperCase();
    const obdNo =
      archive.find((r) => r.demandId.trim().toUpperCase() === idUp && r.sapObdNo?.trim())
        ?.sapObdNo || '';
    const weight = computeMatrixWeightSummary(
      matrix,
      defaultBagWeightKg,
      meta?.truckCapacityMt || 0
    );

    let qrUrl = '';
    try {
      const qr = await generateDemandDownloadQr({ matrix, obdNo, logisticsMeta: meta });
      if (qr.dataUrl && qr.dataUrl.startsWith('data:image/png')) {
        qrUrl = qr.dataUrl;
      }
    } catch {
      qrUrl = '';
    }
    if (!qrUrl) {
      try {
        const fallbackUrl = await generateQrImageDataUrlSafe(
          `${matrix.demandId}|${matrix.vehicleNo}|${weight.totalBags}B`
        );
        if (fallbackUrl && fallbackUrl.startsWith('data:image/png')) {
          qrUrl = fallbackUrl;
        }
      } catch {
        qrUrl = '';
      }
    }

    let y = 6;
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9.5);
    doc.setTextColor(15, 23, 42);
    doc.text(`${brandName} GATE SLIP`, pageW / 2, y, { align: 'center' });
    y += 4;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.2);
    doc.text(toPdfAscii(formatDisplayDateTime(matrix.dateTime)), pageW / 2, y, {
      align: 'center',
    });
    y += 2.5;
    doc.setDrawColor(100, 116, 139);
    doc.line(4, y, pageW - 4, y);
    y += 4;

    const infoRows: Array<[string, string]> = [
      ['Truck:', matrix.vehicleNo],
      ['Demand:', `${matrix.demandId} (${matrix.colorCode})`],
      ['Route:', matrix.route || 'ALL'],
      ['SAP OBD:', obdNo || 'PENDING PUNCH'],
    ];
    if (meta?.driverName) {
      infoRows.push([
        'Driver:',
        `${meta.driverName}${meta.driverMobile ? ` (${meta.driverMobile})` : ''}`,
      ]);
    }
    if (meta?.lrChallanNo) {
      infoRows.push(['LR / GP:', meta.lrChallanNo]);
    }
    if (meta?.freightAmount && meta.freightAmount > 0) {
      infoRows.push(['Freight:', `Rs.${meta.freightAmount.toLocaleString()}`]);
    }

    doc.setFontSize(7.5);
    infoRows.forEach(([lbl, val]) => {
      doc.setFont('helvetica', 'bold');
      doc.text(lbl, 4, y);
      doc.setFont('helvetica', 'normal');
      const wrapped = doc.splitTextToSize(toPdfAscii(val), pageW - 24);
      doc.text(wrapped, 20, y);
      y += wrapped.length * 3.4;
    });

    y += 1.5;
    doc.setFillColor(241, 245, 249);
    doc.rect(4, y, pageW - 8, 7, 'F');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.5);
    doc.text(`${weight.totalBags} BAGS`, 7, y + 4.8);
    doc.text(`${weight.totalMt.toFixed(2)} MT`, pageW - 7, y + 4.8, { align: 'right' });
    y += 10;

    // Party-wise summary
    doc.setFontSize(7);
    doc.setFont('helvetica', 'bold');
    doc.text('PARTIES & QTY', 4, y);
    y += 3.2;
    doc.setFont('helvetica', 'normal');
    matrix.rows.forEach((row) => {
      if (y > slipH - 36) return;
      const rQty = matrix.products.reduce((s, p) => s + (Number(row.quantities[p.key]) || 0), 0);
      const nick = getPartyShortLabel(row.drCode, row.agNo, shortNameAliases);
      const partyLabel = nick
        ? `${row.drCode || row.agNo} [${nick}] ${row.partyName}`
        : `${row.drCode || row.agNo} ${row.partyName}`;
      const shortLine = doc.splitTextToSize(toPdfAscii(partyLabel.trim()), pageW - 20)[0] || '';
      doc.text(shortLine, 4, y);
      doc.text(`${rQty}b`, pageW - 4, y, { align: 'right' });
      y += 3.3;
    });

    y += 2;
    doc.setFont('helvetica', 'bold');
    doc.text('SKU SUMMARY', 4, y);
    y += 3.2;
    doc.setFont('helvetica', 'normal');
    matrix.products.forEach((p) => {
      if (y > slipH - 25) return;
      const qty = matrix.rows.reduce((s, r) => s + (Number(r.quantities[p.key]) || 0), 0);
      if (qty <= 0) return;
      const matShort = getMaterialShortLabel(p.materialCode, shortNameAliases);
      const label = matShort
        ? `[${matShort}] ${p.productDescription || p.materialCode}`
        : `${p.materialCode} ${p.productDescription}`;
      const lines = doc.splitTextToSize(toPdfAscii(label.trim()), pageW - 18);
      doc.text(lines[0] || '', 4, y);
      doc.text(`${qty}`, pageW - 4, y, { align: 'right' });
      y += 3.3;
    });

    if (qrUrl && y <= slipH - 21) {
      try {
        doc.addImage(qrUrl, 'PNG', pageW / 2 - 9, slipH - 22, 18, 18, undefined, 'FAST');
      } catch {
        // ignore QR embed error
      }
    }
  }

  return doc;
}

export async function exportBatchThermalSlipsPdf(params: {
  matrices: DemandMatrixData[];
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  defaultBagWeightKg?: number;
  branding?: WorkspaceBrandingConfig;
  shortNameAliases?: ShortNameAliases;
}): Promise<void> {
  if (params.matrices.length === 0) return;
  const doc = await buildBatchThermalSlipsPdfDoc(params);
  const stamp = new Date().toISOString().slice(0, 10);
  doc.save(`Batch_80mm_Slips_${params.matrices.length}Trucks_${stamp}.pdf`);
}

/* =========================================================
   C. SHIFT-END 1-PAGE MANAGER EXECUTIVE SUMMARY PDF
   ========================================================= */

export function exportManagerShiftSummaryPdf(params: {
  dateIso: string;
  report: DailyPlanVsBillingReport;
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  dayClose?: DayCloseRecord | null;
  yesterdayClearedBags: number;
  yesterdayClearedCount: number;
  defaultBagWeightKg?: number;
  branding?: WorkspaceBrandingConfig;
}): void {
  const {
    dateIso,
    report,
    archive,
    demandMeta,
    dayClose,
    yesterdayClearedBags,
    yesterdayClearedCount,
    branding,
  } = params;

  const doc = new jsPDF({
    orientation: 'portrait',
    unit: 'mm',
    format: 'a4',
    compress: true,
  });

  const pageW = doc.internal.pageSize.getWidth();
  const marginX = 12;
  const usableW = pageW - marginX * 2;
  let y = 12;

  const brandName = toPdfAscii(getDisplayBrandName(branding).toUpperCase());
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13);
  doc.setTextColor(15, 23, 42);
  doc.text(`${brandName} - SHIFT DISPATCH & BILLING SUMMARY`, marginX, y);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.5);
  doc.setTextColor(71, 85, 105);
  doc.text(
    `Date: ${dateIso === 'ALL' ? 'All Dates' : formatDisplayDate(dateIso)} (${dateIso})   |   Generated: ${formatDisplayDateTime(new Date().toISOString())}`,
    marginX,
    y + 5
  );
  y += 9;
  doc.setDrawColor(30, 58, 138);
  doc.setLineWidth(0.5);
  doc.line(marginX, y, pageW - marginX, y);
  doc.setLineWidth(0.2);
  y += 6;

  // Compute day breakdown
  const dayArchive =
    dateIso === 'ALL'
      ? archive
      : archive.filter((r) => (r.dateTime || '').slice(0, 10) === dateIso);
  const plantStyleMap = buildDemandPlantStyleMap(
    dayArchive.map((r) => ({ plantCode: normalizePlantCode(r.plantCode) }))
  );
  const distStyleMap = buildDemandDistChannelStyleMap(
    dayArchive.map((r) => ({ distributionChannel: normalizeDistChannelCode(r.distributionChannel) }))
  );

  const plantTotals = new Map<string, number>();
  const distTotals = new Map<string, number>();
  for (const r of dayArchive) {
    const p = normalizeBadgePlantCode(normalizePlantCode(r.plantCode)) || 'UNSPECIFIED';
    plantTotals.set(p, (plantTotals.get(p) || 0) + (Number(r.qty) || 0));
    const d = normalizeDistChannelCode(r.distributionChannel) || 'UNSPECIFIED';
    distTotals.set(d, (distTotals.get(d) || 0) + (Number(r.qty) || 0));
  }

  let postponedBags = 0;
  let postponedCount = 0;
  let totalFreight = 0;
  for (const r of report.rows) {
    totalFreight += Number(r.freightAmount) || 0;
    const meta = getDemandMetaEntry(demandMeta, r.demandId);
    if (
      meta?.carryForwardStatus === 'POSTPONED_HOLD' ||
      meta?.carryForwardStatus === 'CARRY_FORWARD'
    ) {
      postponedBags += r.plannedBags;
      postponedCount += 1;
    }
  }

  const hardCopyTarget = dayClose?.hardCopyTargetBags || 0;
  const hardCopyGap = hardCopyTarget > 0 ? Math.max(0, hardCopyTarget - report.totalPlannedBags) : 0;
  const billingShort = Math.max(0, report.totalPlannedBags - report.totalActualBilledBags);

  // KPI Grid (2 rows x 3 cols)
  const kpis: Array<[string, string, string]> = [
    [
      'Hard-Copy Target / App Plan',
      hardCopyTarget > 0
        ? `${hardCopyTarget.toLocaleString()} -> ${report.totalPlannedBags.toLocaleString()} b`
        : `${report.totalPlannedBags.toLocaleString()} Bags`,
      hardCopyGap > 0
        ? `Entry Gap: ${hardCopyGap.toLocaleString()} b (${report.totalDemands} trucks)`
        : `${report.totalPlannedMt.toFixed(2)} MT (${report.totalDemands} trucks)`,
    ],
    [
      'Actual SAP Billed (OBD)',
      `${report.totalActualBilledBags.toLocaleString()} Bags`,
      `${report.totalActualBilledMt.toFixed(2)} MT · ${report.punchedDemands}/${report.totalDemands} punched (${report.billingEfficiencyPct}%)`,
    ],
    [
      'Postponed / Short Carry-Fwd',
      `${(postponedBags + report.totalVariantShortBags + hardCopyGap).toLocaleString()} Bags`,
      `Postponed: ${postponedBags}b (${postponedCount}) · Short/Cut: ${billingShort}b`,
    ],
    [
      'Yesterday Backlog Cleared',
      `${yesterdayClearedBags.toLocaleString()} Bags`,
      `${yesterdayClearedCount} old carry-forward truck(s) billed`,
    ],
    [
      'Total Estimated Freight',
      `Rs.${Math.round(totalFreight).toLocaleString('en-IN')}`,
      `Total Kanta Net: ${report.totalKantaNetMt.toFixed(2)} MT`,
    ],
    [
      'Variant Shortages',
      `${report.totalVariantShortBags.toLocaleString()} Bags`,
      `${report.skuShorts.filter((s) => s.shortVsOrderBags > 0).length} affected SKU(s)`,
    ],
  ];

  const cardW = (usableW - 6) / 3;
  const cardH = 17;
  kpis.forEach(([title, mainVal, subVal], idx) => {
    const col = idx % 3;
    const row = Math.floor(idx / 3);
    const x = marginX + col * (cardW + 3);
    const cy = y + row * (cardH + 3);
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(203, 213, 225);
    doc.rect(x, cy, cardW, cardH, 'FD');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.2);
    doc.setTextColor(71, 85, 105);
    doc.text(toPdfAscii(title), x + 2.5, cy + 4.2);
    doc.setFontSize(10);
    doc.setTextColor(15, 23, 42);
    doc.text(toPdfAscii(mainVal), x + 2.5, cy + 10);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.6);
    doc.setTextColor(71, 85, 105);
    doc.text(toPdfAscii(subVal), x + 2.5, cy + 14.5, { maxWidth: cardW - 5 });
  });

  y += cardH * 2 + 8;

  // Plant & Dist Channel Split
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.5);
  doc.setTextColor(15, 23, 42);
  doc.text('PLANT & DISTRIBUTION CHANNEL BREAKDOWN', marginX, y);
  y += 4;
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.8);
  const plantStr =
    Array.from(plantTotals.entries())
      .map(([p, q]) => {
        const st = plantStyleMap.get(p);
        return `${st ? `${st.shortCode}:${p}` : p}: ${q.toLocaleString()} b`;
      })
      .join('   |   ') || 'No Plant breakdown';
  const distStr =
    Array.from(distTotals.entries())
      .map(([d, q]) => {
        const st = distStyleMap.get(d);
        return `${st ? `DC ${st.code}` : d}: ${q.toLocaleString()} b`;
      })
      .join('   |   ') || 'No Dist. Channel breakdown';
  doc.text(`Plants: ${toPdfAscii(plantStr)}`, marginX, y, { maxWidth: usableW });
  y += 4.5;
  doc.text(`Dist. Channels: ${toPdfAscii(distStr)}`, marginX, y, { maxWidth: usableW });
  y += 7;

  // Truck-wise table
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.5);
  doc.text(`TRUCK-WISE DISPATCH & VARIANCE (${report.rows.length} DEMANDS)`, marginX, y);
  y += 3;

  const cols: Array<{ lbl: string; w: number; align?: 'left' | 'right' }> = [
    { lbl: 'Demand / Truck', w: 46 },
    { lbl: 'Route', w: 18 },
    { lbl: 'OBD / Status', w: 32 },
    { lbl: 'Plan (b)', w: 18, align: 'right' },
    { lbl: 'Billed (b)', w: 18, align: 'right' },
    { lbl: 'Diff', w: 14, align: 'right' },
    { lbl: 'Reason / Remark', w: usableW - 146 },
  ];

  doc.setFillColor(30, 58, 138);
  doc.setTextColor(255, 255, 255);
  doc.setFontSize(7);
  let cx = marginX;
  cols.forEach((c) => {
    doc.rect(cx, y, c.w, 6, 'F');
    doc.text(c.lbl, c.align === 'right' ? cx + c.w - 1.5 : cx + 1.5, y + 4.2, {
      align: c.align || 'left',
    });
    cx += c.w;
  });
  y += 6;

  doc.setFont('helvetica', 'normal');
  doc.setTextColor(15, 23, 42);
  const maxRows = 22;
  report.rows.slice(0, maxRows).forEach((r, idx) => {
    if (y > 268) return;
    if (idx % 2 === 1) {
      doc.setFillColor(248, 250, 252);
      doc.rect(marginX, y, usableW, 5.5, 'F');
    }
    const meta = getDemandMetaEntry(demandMeta, r.demandId);
    const cfTag =
      meta?.carryForwardStatus === 'POSTPONED_HOLD'
        ? '[HOLD/CF] '
        : meta?.carryForwardStatus === 'CLEARED_NEXT_DAY'
        ? '[CF-OK] '
        : '';
    const cells = [
      `${r.vehicleNo} (${r.colorCode})`,
      r.route || '-',
      r.sapObdNo || (meta?.carryForwardStatus === 'POSTPONED_HOLD' ? 'POSTPONED' : 'OPEN'),
      String(r.plannedBags),
      String(r.actualBilledBags),
      String(r.varianceBags),
      `${cfTag}${r.varianceReason || r.inferredReason || ''}`,
    ];
    let rx = marginX;
    doc.setFontSize(6.8);
    cells.forEach((val, ci) => {
      const c = cols[ci];
      doc.setDrawColor(226, 232, 240);
      doc.rect(rx, y, c.w, 5.5);
      const clipped = doc.splitTextToSize(toPdfAscii(val), c.w - 2.5)[0] || '';
      doc.text(clipped, c.align === 'right' ? rx + c.w - 1.5 : rx + 1.5, y + 3.8, {
        align: c.align || 'left',
      });
      rx += c.w;
    });
    y += 5.5;
  });

  if (report.rows.length > maxRows) {
    doc.setFontSize(7);
    doc.setTextColor(100, 116, 139);
    doc.text(
      `+ ${report.rows.length - maxRows} more demand(s) included in Excel export.`,
      marginX,
      y + 4
    );
    y += 6;
  }

  if (dayClose?.note) {
    y += 3;
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.5);
    doc.setTextColor(15, 23, 42);
    doc.text(`Shift Note: ${toPdfAscii(dayClose.note)}`, marginX, Math.min(282, y), {
      maxWidth: usableW,
    });
  }

  doc.save(`Shift_Manager_Summary_${dateIso}.pdf`);
}
