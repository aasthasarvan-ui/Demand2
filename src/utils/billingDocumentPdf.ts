import { jsPDF } from 'jspdf';
import { WorkspaceBrandingConfig } from '../types/demand';
import { getDisplayBrandName, numberToIndianRupeesWords } from './documentBranding';

export type BillingDocKind = 'DELIVERY_CHALLAN' | 'TAX_INVOICE';
export type TaxSupplyType = 'EXEMPT' | 'INTRA_CGST_SGST' | 'INTER_IGST';

export interface BillingDocLineItem {
  sno: number;
  materialCode: string;
  description: string;
  hsnCode: string;
  bags: number;
  mt: number;
  rateUnit: 'BAG' | 'MT';
  rate: number;
  discountPct: number;
  gstPct: number;
  taxableValue: number;
  cgstAmt: number;
  sgstAmt: number;
  igstAmt: number;
  lineTotal: number;
}

export interface BillingDocumentPayload {
  docKind: BillingDocKind;
  docNo: string;
  docDate: string;
  demandId: string;
  colorCode: string;
  vehicleNo: string;
  route: string;
  sapObdNo: string;
  salesOrderRef: string;
  lrGatePassNo: string;
  ewayBillNo: string;
  transporterName: string;
  driverName: string;
  driverMobile: string;
  buyerName: string;
  buyerAddress: string;
  buyerGstin: string;
  buyerCode: string;
  placeOfSupply: string;
  taxSupplyType: TaxSupplyType;
  showAmountsOnChallan: boolean;
  freightCharges: number;
  roundOff: number;
  notes: string;
  items: BillingDocLineItem[];
  totalBags: number;
  totalMt: number;
  totalTaxable: number;
  totalCgst: number;
  totalSgst: number;
  totalIgst: number;
  grandTotal: number;
  branding: WorkspaceBrandingConfig;
  qrDataUrl?: string;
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

function fmtInr(n: number): string {
  const val = Number.isFinite(n) ? n : 0;
  return val.toLocaleString('en-IN', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

function embedDataUrlSafe(
  doc: jsPDF,
  dataUrl: string,
  x: number,
  y: number,
  w: number,
  h: number
) {
  if (!dataUrl || !dataUrl.startsWith('data:image/')) return;
  try {
    const fmt = dataUrl.startsWith('data:image/jpeg') || dataUrl.startsWith('data:image/jpg')
      ? 'JPEG'
      : 'PNG';
    doc.addImage(dataUrl, fmt, x, y, w, h, undefined, 'FAST');
  } catch {
    // ignore invalid image data
  }
}

function renderBillingDocumentOnJsPdf(
  doc: jsPDF,
  payload: BillingDocumentPayload
): { startPage: number; endPage: number } {
  const startPage = doc.getNumberOfPages();
  const pageW = 210;
  const pageH = 297;
  const mx = 10;
  const usableW = pageW - mx * 2;
  const { branding } = payload;
  const brandTitle = getDisplayBrandName(branding);
  const sellerName = (branding.companyLegalName || '').trim() || brandTitle;
  const isChallan = payload.docKind === 'DELIVERY_CHALLAN';
  const showRates = !isChallan || payload.showAmountsOnChallan;
  const isGstActive = payload.taxSupplyType !== 'EXEMPT';

  let y = 10;

  // Outer Frame Border
  doc.setDrawColor(15, 23, 42);
  doc.setLineWidth(0.35);

  // Header Banner
  doc.setFillColor(241, 245, 249);
  doc.rect(mx, y, usableW, 24, 'FD');

  doc.setTextColor(15, 23, 42);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13);
  doc.text(toPdfAscii(sellerName.toUpperCase()), mx + 3, y + 6);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.6);
  const sellerSubLines: string[] = [];
  if (branding.tagline.trim()) sellerSubLines.push(branding.tagline.trim());
  if (branding.address.trim()) sellerSubLines.push(branding.address.trim());
  const contactLine = [
    branding.gstin.trim() ? `GSTIN: ${branding.gstin.trim()}` : '',
    branding.phone.trim() ? `Ph: ${branding.phone.trim()}` : '',
    branding.email.trim() ? `Email: ${branding.email.trim()}` : '',
  ]
    .filter(Boolean)
    .join(' | ');
  if (contactLine) sellerSubLines.push(contactLine);

  const wrappedSeller = doc.splitTextToSize(
    toPdfAscii(sellerSubLines.join('\n')),
    usableW - 62
  );
  doc.text(wrappedSeller.slice(0, 3), mx + 3, y + 10.5);

  // Right Document Title Badge
  doc.setFillColor(15, 23, 42);
  doc.rect(pageW - mx - 56, y + 2, 54, 9, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.text(
    isChallan ? 'DELIVERY CHALLAN' : isGstActive ? 'TAX INVOICE' : 'BILLING INVOICE',
    pageW - mx - 29,
    y + 7.7,
    { align: 'center' }
  );

  doc.setTextColor(15, 23, 42);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.2);
  doc.text(toPdfAscii(`No: ${payload.docNo}`), pageW - mx - 3, y + 15.2, { align: 'right' });
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.8);
  doc.text(toPdfAscii(`Date: ${payload.docDate}`), pageW - mx - 3, y + 19.6, {
    align: 'right',
  });
  doc.setFontSize(7);
  doc.setTextColor(71, 85, 105);
  doc.text(
    isChallan ? 'Rule 55 / Dispatch Supply Copy' : 'Original for Recipient',
    pageW - mx - 3,
    y + 22.8,
    { align: 'right' }
  );

  y += 26;

  // Buyer + Dispatch Meta Two-Column Box
  const boxH = 29;
  const halfW = usableW / 2;
  doc.setDrawColor(100, 116, 139);
  doc.setLineWidth(0.25);
  doc.rect(mx, y, halfW, boxH);
  doc.rect(mx + halfW, y, halfW, boxH);

  // Left: Bill To / Ship To
  doc.setTextColor(71, 85, 105);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.2);
  doc.text('BILL TO / CONSIGNEE DETAILS', mx + 2.5, y + 4.2);

  doc.setTextColor(15, 23, 42);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9);
  doc.text(toPdfAscii(payload.buyerName || 'Consolidated Dispatch Party'), mx + 2.5, y + 9);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.6);
  const buyerLines: string[] = [];
  if (payload.buyerCode.trim()) buyerLines.push(`Party Code: ${payload.buyerCode.trim()}`);
  if (payload.buyerAddress.trim()) buyerLines.push(payload.buyerAddress.trim());
  if (payload.buyerGstin.trim()) buyerLines.push(`Buyer GSTIN: ${payload.buyerGstin.trim()}`);
  if (payload.placeOfSupply.trim()) {
    buyerLines.push(`Place of Supply: ${payload.placeOfSupply.trim()}`);
  }
  const wrappedBuyer = doc.splitTextToSize(toPdfAscii(buyerLines.join('\n')), halfW - 5);
  doc.text(wrappedBuyer.slice(0, 4), mx + 2.5, y + 13.5);

  // Right: Transport & SAP Details
  const rx = mx + halfW + 2.5;
  doc.setTextColor(71, 85, 105);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.2);
  doc.text('DISPATCH & TRANSPORT DETAILS', rx, y + 4.2);

  doc.setTextColor(15, 23, 42);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.6);
  const metaPairs: Array<[string, string]> = [
    ['Vehicle No', `${payload.vehicleNo || '-'} (${payload.colorCode || '-'})`],
    ['Demand / Route', `${payload.demandId || '-'} | ${payload.route || 'ALL'}`],
    ['SAP OBD / SO', `${payload.sapObdNo || 'PENDING'} | ${payload.salesOrderRef || '-'}`],
    ['LR / Gate Pass', payload.lrGatePassNo || '-'],
    ['E-Way Bill No', payload.ewayBillNo || '-'],
    ['Transporter', payload.transporterName || '-'],
  ];
  let my = y + 8.6;
  for (const [label, val] of metaPairs) {
    doc.setFont('helvetica', 'bold');
    doc.text(toPdfAscii(`${label}:`), rx, my);
    doc.setFont('helvetica', 'normal');
    doc.text(toPdfAscii(val), rx + 24, my, { maxWidth: halfW - 28 });
    my += 3.5;
  }

  y += boxH + 3;

  // Itemized Table Column Definitions
  const cols = showRates
    ? isGstActive
      ? [
          { key: 'sno', label: '#', w: 8, align: 'center' as const },
          { key: 'desc', label: 'Material / SKU Description', w: 58, align: 'left' as const },
          { key: 'hsn', label: 'HSN', w: 16, align: 'center' as const },
          { key: 'bags', label: 'Bags', w: 14, align: 'right' as const },
          { key: 'mt', label: 'Wt (MT)', w: 16, align: 'right' as const },
          { key: 'rate', label: 'Rate (Rs.)', w: 21, align: 'right' as const },
          { key: 'taxable', label: 'Taxable', w: 23, align: 'right' as const },
          { key: 'gst', label: 'GST %', w: 12, align: 'right' as const },
          { key: 'total', label: 'Amount', w: 22, align: 'right' as const },
        ]
      : [
          { key: 'sno', label: '#', w: 8, align: 'center' as const },
          { key: 'desc', label: 'Material / SKU Description', w: 74, align: 'left' as const },
          { key: 'hsn', label: 'HSN', w: 18, align: 'center' as const },
          { key: 'bags', label: 'Bags', w: 16, align: 'right' as const },
          { key: 'mt', label: 'Wt (MT)', w: 18, align: 'right' as const },
          { key: 'rate', label: 'Rate (Rs.)', w: 26, align: 'right' as const },
          { key: 'total', label: 'Amount (Rs.)', w: 30, align: 'right' as const },
        ]
    : [
        { key: 'sno', label: '#', w: 10, align: 'center' as const },
        { key: 'code', label: 'SKU Code', w: 32, align: 'left' as const },
        { key: 'desc', label: 'Material / Product Description', w: 94, align: 'left' as const },
        { key: 'hsn', label: 'HSN', w: 20, align: 'center' as const },
        { key: 'bags', label: 'Qty (Bags)', w: 17, align: 'right' as const },
        { key: 'mt', label: 'Weight (MT)', w: 17, align: 'right' as const },
      ];

  const drawTableHeader = (startY: number) => {
    doc.setFillColor(15, 23, 42);
    doc.setDrawColor(15, 23, 42);
    doc.rect(mx, startY, usableW, 7, 'F');
    doc.setTextColor(255, 255, 255);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.4);
    let cx = mx;
    for (const c of cols) {
      const tx =
        c.align === 'center'
          ? cx + c.w / 2
          : c.align === 'right'
          ? cx + c.w - 1.5
          : cx + 1.5;
      doc.text(c.label, tx, startY + 4.7, { align: c.align === 'left' ? 'left' : c.align });
      cx += c.w;
    }
    return startY + 7;
  };

  y = drawTableHeader(y);

  payload.items.forEach((item, idx) => {
    const descCol = cols.find((c) => c.key === 'desc')!;
    const descText = `${item.description}${item.materialCode ? ` [${item.materialCode}]` : ''}`;
    const descLines = doc.splitTextToSize(toPdfAscii(descText), descCol.w - 3) as string[];
    const rowH = Math.max(6.5, descLines.length * 3.4 + 2.6);

    if (y + rowH > pageH - 68) {
      doc.addPage();
      y = drawTableHeader(12);
    }

    if (idx % 2 === 1) {
      doc.setFillColor(248, 250, 252);
    } else {
      doc.setFillColor(255, 255, 255);
    }
    doc.setDrawColor(203, 213, 225);
    doc.rect(mx, y, usableW, rowH, 'FD');

    let cx = mx;
    doc.setTextColor(15, 23, 42);
    for (const c of cols) {
      if (cx > mx) {
        doc.line(cx, y, cx, y + rowH);
      }
      doc.setFont('helvetica', c.key === 'total' || c.key === 'bags' ? 'bold' : 'normal');
      doc.setFontSize(7.4);
      const midY = y + rowH / 2 + 1.1;

      if (c.key === 'desc') {
        const startTextY = y + Math.max(3.6, (rowH - descLines.length * 3.4) / 2 + 2.4);
        descLines.forEach((ln, li) => {
          doc.text(ln, cx + 1.5, startTextY + li * 3.4);
        });
      } else {
        let cellText = '';
        if (c.key === 'sno') cellText = String(item.sno);
        else if (c.key === 'code') cellText = item.materialCode || '-';
        else if (c.key === 'hsn') cellText = item.hsnCode || '-';
        else if (c.key === 'bags') cellText = String(item.bags);
        else if (c.key === 'mt') cellText = item.mt.toFixed(2);
        else if (c.key === 'rate') cellText = `${fmtInr(item.rate)}/${item.rateUnit === 'MT' ? 'MT' : 'B'}`;
        else if (c.key === 'taxable') cellText = fmtInr(item.taxableValue);
        else if (c.key === 'gst') cellText = `${item.gstPct}%`;
        else if (c.key === 'total') cellText = fmtInr(item.lineTotal);

        const tx =
          c.align === 'center'
            ? cx + c.w / 2
            : c.align === 'right'
            ? cx + c.w - 1.5
            : cx + 1.5;
        doc.text(toPdfAscii(cellText), tx, midY, {
          align: c.align === 'left' ? 'left' : c.align,
        });
      }
      cx += c.w;
    }

    y += rowH;
  });

  // Totals Footer Strip inside Table
  doc.setFillColor(241, 245, 249);
  doc.setDrawColor(15, 23, 42);
  doc.rect(mx, y, usableW, 7.2, 'FD');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.8);
  doc.setTextColor(15, 23, 42);
  doc.text('TOTAL QUANTITY & WEIGHT', mx + 3, y + 4.8);

  let cxTot = mx;
  for (const c of cols) {
    if (c.key === 'bags') {
      doc.text(String(payload.totalBags), cxTot + c.w - 1.5, y + 4.8, { align: 'right' });
    } else if (c.key === 'mt') {
      doc.text(`${payload.totalMt.toFixed(2)} MT`, cxTot + c.w - 1.5, y + 4.8, { align: 'right' });
    } else if (c.key === 'taxable') {
      doc.text(fmtInr(payload.totalTaxable), cxTot + c.w - 1.5, y + 4.8, { align: 'right' });
    } else if (c.key === 'total') {
      doc.text(fmtInr(payload.totalTaxable + payload.totalCgst + payload.totalSgst + payload.totalIgst), cxTot + c.w - 1.5, y + 4.8, { align: 'right' });
    }
    cxTot += c.w;
  }
  y += 10;

  if (y > pageH - 64) {
    doc.addPage();
    y = 14;
  }

  // Summary + Amount in Words + Tax Breakup
  if (showRates) {
    const leftBoxW = usableW * 0.56;
    const rightBoxW = usableW - leftBoxW;
    const summaryH = 33;

    doc.setDrawColor(148, 163, 184);
    doc.rect(mx, y, leftBoxW, summaryH);
    doc.rect(mx + leftBoxW, y, rightBoxW, summaryH);

    // Amount in words + Bank details
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.2);
    doc.setTextColor(71, 85, 105);
    doc.text('AMOUNT CHARGEABLE (IN WORDS)', mx + 2.5, y + 4.2);

    doc.setTextColor(15, 23, 42);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8);
    const wordsLines = doc.splitTextToSize(
      toPdfAscii(numberToIndianRupeesWords(payload.grandTotal)),
      leftBoxW - 5
    );
    doc.text(wordsLines.slice(0, 2), mx + 2.5, y + 8.5);

    const bankDetails: string[] = [];
    if (branding.bankName.trim() || branding.bankAccountNo.trim()) {
      bankDetails.push(
        `Bank: ${branding.bankName.trim() || '-'} | A/c: ${branding.bankAccountNo.trim() || '-'}`
      );
    }
    if (branding.bankIfsc.trim() || branding.upiId.trim()) {
      bankDetails.push(
        `IFSC: ${branding.bankIfsc.trim() || '-'} | UPI: ${branding.upiId.trim() || '-'}`
      );
    }
    if (bankDetails.length > 0) {
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.1);
      doc.setTextColor(51, 65, 85);
      doc.text(toPdfAscii(bankDetails.join('\n')), mx + 2.5, y + 19);
    }

    // Right financial totals
    const rxSum = mx + leftBoxW + 3;
    const rxVal = pageW - mx - 2.5;
    let sy = y + 5;
    const addFinRow = (label: string, val: string, bold = false) => {
      doc.setFont('helvetica', bold ? 'bold' : 'normal');
      doc.setFontSize(bold ? 8.8 : 7.6);
      doc.setTextColor(15, 23, 42);
      doc.text(toPdfAscii(label), rxSum, sy);
      doc.text(toPdfAscii(val), rxVal, sy, { align: 'right' });
      sy += bold ? 5.2 : 4.2;
    };

    addFinRow('Taxable Value', `Rs. ${fmtInr(payload.totalTaxable)}`);
    if (payload.taxSupplyType === 'INTRA_CGST_SGST') {
      addFinRow('CGST', `Rs. ${fmtInr(payload.totalCgst)}`);
      addFinRow('SGST', `Rs. ${fmtInr(payload.totalSgst)}`);
    } else if (payload.taxSupplyType === 'INTER_IGST') {
      addFinRow('IGST', `Rs. ${fmtInr(payload.totalIgst)}`);
    }
    if (payload.freightCharges !== 0) {
      addFinRow('Freight / Loading', `Rs. ${fmtInr(payload.freightCharges)}`);
    }
    if (payload.roundOff !== 0) {
      addFinRow('Round Off', `Rs. ${fmtInr(payload.roundOff)}`);
    }
    doc.setDrawColor(15, 23, 42);
    doc.line(mx + leftBoxW + 2, sy - 2.6, pageW - mx - 2, sy - 2.6);
    addFinRow('GRAND TOTAL', `Rs. ${fmtInr(payload.grandTotal)}`, true);

    y += summaryH + 3;
  }

  // Declaration + Signatory + Digital Stamp Block
  const signH = 34;
  if (y + signH > pageH - 12) {
    doc.addPage();
    y = 14;
  }

  doc.setDrawColor(148, 163, 184);
  doc.rect(mx, y, usableW, signH);
  const splitX = mx + usableW * 0.56;
  doc.line(splitX, y, splitX, y + signH);

  // Left: Notes & Driver / Receiver Ack
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.2);
  doc.setTextColor(71, 85, 105);
  doc.text('DECLARATION & RECEIVER ACKNOWLEDGEMENT', mx + 2.5, y + 4.4);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.1);
  doc.setTextColor(51, 65, 85);
  const notesText =
    payload.notes.trim() ||
    'Goods dispatched in good condition as per approved demand schedule. Subject to local jurisdiction.';
  const noteLines = doc.splitTextToSize(toPdfAscii(notesText), usableW * 0.56 - 5);
  doc.text(noteLines.slice(0, 3), mx + 2.5, y + 8.6);
  doc.text('Receiver / Driver Signature: _______________________', mx + 2.5, y + signH - 3.5);

  // Right: Company Auth + Digital Stamp + Digital Signature
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.4);
  doc.setTextColor(15, 23, 42);
  doc.text(toPdfAscii(`For ${sellerName}`), pageW - mx - 3, y + 4.8, { align: 'right' });

  const allowStamp = isChallan ? branding.showStampOnChallan : branding.showStampOnBilling;
  if (allowStamp && branding.stampDataUrl) {
    const isRect = branding.stampStyle?.shape === 'rect';
    embedDataUrlSafe(
      doc,
      branding.stampDataUrl,
      splitX + 4,
      y + 6.5,
      isRect ? 28 : 22,
      isRect ? 14 : 22
    );
  }
  if (allowStamp && branding.signatureDataUrl) {
    embedDataUrlSafe(doc, branding.signatureDataUrl, pageW - mx - 38, y + 8, 34, 14);
  }

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.3);
  doc.setTextColor(15, 23, 42);
  const sigPerson = branding.signatoryName.trim();
  const sigRole = branding.signatoryDesignation.trim() || 'Authorized Signatory';
  doc.text(
    toPdfAscii(sigPerson ? `${sigPerson} (${sigRole})` : sigRole),
    pageW - mx - 3,
    y + signH - 3.5,
    { align: 'right' }
  );

  const endPage = doc.getNumberOfPages();
  return { startPage, endPage };
}

function drawBatchFooters(
  doc: jsPDF,
  ranges: Array<{ startPage: number; endPage: number; payload: BillingDocumentPayload }>
) {
  const pageW = 210;
  const pageH = 297;
  const mx = 10;
  const totalPages = doc.getNumberOfPages();

  for (const r of ranges) {
    const brandTitle = getDisplayBrandName(r.payload.branding);
    for (let p = r.startPage; p <= r.endPage; p++) {
      doc.setPage(p);
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7);
      doc.setTextColor(100, 116, 139);
      doc.text(
        toPdfAscii(
          `${brandTitle} - ${r.payload.docNo} | ${r.payload.buyerName || 'Dispatch'} | Vehicle ${r.payload.vehicleNo}`
        ),
        mx,
        pageH - 4
      );
      doc.text(`Page ${p} of ${totalPages}`, pageW - mx, pageH - 4, { align: 'right' });
    }
  }
}

export function buildBillingDocumentPdf(payload: BillingDocumentPayload): jsPDF {
  const doc = new jsPDF({
    orientation: 'portrait',
    unit: 'mm',
    format: 'a4',
    compress: true,
  });
  const { startPage, endPage } = renderBillingDocumentOnJsPdf(doc, payload);
  drawBatchFooters(doc, [{ startPage, endPage, payload }]);
  return doc;
}

export function buildBatchBillingDocumentsPdf(payloads: BillingDocumentPayload[]): jsPDF {
  const doc = new jsPDF({
    orientation: 'portrait',
    unit: 'mm',
    format: 'a4',
    compress: true,
  });
  const ranges: Array<{ startPage: number; endPage: number; payload: BillingDocumentPayload }> = [];
  payloads.forEach((p, idx) => {
    if (idx > 0) {
      doc.addPage();
    }
    const { startPage, endPage } = renderBillingDocumentOnJsPdf(doc, p);
    ranges.push({ startPage, endPage, payload: p });
  });
  if (ranges.length > 0) {
    drawBatchFooters(doc, ranges);
  }
  return doc;
}

export function downloadBillingDocumentPdf(payload: BillingDocumentPayload): string {
  const doc = buildBillingDocumentPdf(payload);
  const safeNo = (payload.docNo || 'DOC').replace(/[^a-zA-Z0-9_-]/g, '_');
  const safeVeh = (payload.vehicleNo || 'TRUCK').replace(/[^a-zA-Z0-9_-]/g, '_');
  const fileName = `${safeNo}_${safeVeh}.pdf`;
  doc.save(fileName);
  return fileName;
}

export function downloadBatchBillingDocumentsPdf(payloads: BillingDocumentPayload[]): string {
  if (payloads.length <= 1 && payloads[0]) {
    return downloadBillingDocumentPdf(payloads[0]);
  }
  const doc = buildBatchBillingDocumentsPdf(payloads);
  const first = payloads[0];
  const isChallan = first?.docKind === 'DELIVERY_CHALLAN';
  const safeVeh = (first?.vehicleNo || 'TRUCK').replace(/[^a-zA-Z0-9_-]/g, '_');
  const fileName = `${isChallan ? 'All_Parties_Challans' : 'All_Parties_Invoices'}_${safeVeh}_${payloads.length}docs.pdf`;
  doc.save(fileName);
  return fileName;
}
