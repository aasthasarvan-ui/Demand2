import React, { useCallback, useEffect, useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  Building2,
  ChevronDown,
  ChevronUp,
  Download,
  FileText,
  Printer,
  Receipt,
  Save,
  Stamp,
  Truck,
  Users,
  X,
} from 'lucide-react';
import {
  ArchiveRecord,
  BillingSkuRateEntry,
  CleanedOrderRow,
  DemandLogisticsMeta,
  DemandMatrixData,
  DemandMatrixRow,
  PartyBillingDetailEntry,
  WorkspaceBrandingConfig,
} from '../types/demand';
import {
  buildDemandMatrixFromArchiveIds,
  enrichMatrixOrderMetadata,
  getDemandMetaEntry,
  getDistinctDemandSummaries,
  normalizeSkuKey,
  parseUnitWeightKg,
} from '../utils/demandEngine';
import {
  DEFAULT_BRAND_NAME,
  getDisplayBrandName,
  normalizePartyBillingKey,
  numberToIndianRupeesWords,
} from '../utils/documentBranding';
import {
  BillingDocKind,
  BillingDocLineItem,
  BillingDocumentPayload,
  downloadBatchBillingDocumentsPdf,
  TaxSupplyType,
} from '../utils/billingDocumentPdf';

type PartyScopeMode = 'WHOLE' | 'SINGLE' | 'ALL_SEPARATE';

interface DeliveryBillingDocModalProps {
  open: boolean;
  onClose: () => void;
  activeMatrix: DemandMatrixData | null;
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  defaultBagWeightKg: number;
  branding: WorkspaceBrandingConfig;
  onSaveBranding?: (next: WorkspaceBrandingConfig) => void;
  savedSkuRates: Record<string, BillingSkuRateEntry>;
  onSaveSkuRates: (nextRates: Record<string, BillingSkuRateEntry>) => void;
  partyBillingDetails?: Record<string, PartyBillingDetailEntry>;
  onSavePartyBillingDetails?: (nextDetails: Record<string, PartyBillingDetailEntry>) => void;
  onAdvanceDocSequence?: (docKind: BillingDocKind, count?: number) => void;
  onOpenBrandStudio?: () => void;
  notify: (type: 'success' | 'info' | 'warning' | 'error', title: string, detail?: string) => void;
}

interface EditableSkuPricing {
  hsnCode: string;
  rate: number;
  rateUnit: 'BAG' | 'MT';
  discountPct: number;
  gstPct: number;
  fromOrderFile?: boolean;
  manuallyEdited?: boolean;
}

interface PartyRowDraft {
  address: string;
  gstin: string;
  placeOfSupply: string;
  ewayBillNo: string;
}

function todayFormatted(): string {
  const d = new Date();
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const yyyy = d.getFullYear();
  return `${dd}/${mm}/${yyyy}`;
}

function fmtInr(n: number): string {
  return (Number.isFinite(n) ? n : 0).toLocaleString('en-IN', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

export const DeliveryBillingDocModal: React.FC<DeliveryBillingDocModalProps> = ({
  open,
  onClose,
  activeMatrix,
  archive,
  cleanedData,
  demandMeta,
  defaultBagWeightKg,
  branding,
  onSaveBranding,
  savedSkuRates,
  onSaveSkuRates,
  partyBillingDetails = {},
  onSavePartyBillingDetails,
  onAdvanceDocSequence,
  onOpenBrandStudio,
  notify,
}) => {
  const demandOptions = useMemo(() => {
    return getDistinctDemandSummaries(archive).slice().reverse();
  }, [archive]);

  const [selectedDemandId, setSelectedDemandId] = useState<string>('ACTIVE');
  const [scopeMode, setScopeMode] = useState<PartyScopeMode>('WHOLE');
  const [selectedStopIndex, setSelectedStopIndex] = useState<number>(0);
  const [docKind, setDocKind] = useState<BillingDocKind>('DELIVERY_CHALLAN');
  const [taxSupplyType, setTaxSupplyType] = useState<TaxSupplyType>('EXEMPT');
  const [showAmountsOnChallan, setShowAmountsOnChallan] = useState<boolean>(true);
  const [bwPrint, setBwPrint] = useState<boolean>(false);

  // Inline Firm / Company Name & Address Quick Editor
  const [showFirmEditor, setShowFirmEditor] = useState<boolean>(false);
  const [firmAppName, setFirmAppName] = useState<string>(branding.appName || DEFAULT_BRAND_NAME);
  const [firmLegalName, setFirmLegalName] = useState<string>(branding.companyLegalName || '');
  const [firmGstin, setFirmGstin] = useState<string>(branding.gstin || '');
  const [firmPhone, setFirmPhone] = useState<string>(branding.phone || '');
  const [firmEmail, setFirmEmail] = useState<string>(branding.email || '');
  const [firmAddress, setFirmAddress] = useState<string>(branding.address || '');

  // Single / Consolidated Buyer Fields
  const [docNo, setDocNo] = useState<string>('');
  const [docDate, setDocDate] = useState<string>(() => todayFormatted());
  const [buyerName, setBuyerName] = useState<string>('');
  const [buyerCode, setBuyerCode] = useState<string>('');
  const [buyerAddress, setBuyerAddress] = useState<string>('');
  const [buyerGstin, setBuyerGstin] = useState<string>('');
  const [placeOfSupply, setPlaceOfSupply] = useState<string>('');
  const [ewayBillNo, setEwayBillNo] = useState<string>('');
  const [lrGatePassNo, setLrGatePassNo] = useState<string>('');
  const [freightCharges, setFreightCharges] = useState<number>(0);
  const [notes, setNotes] = useState<string>(
    'Goods dispatched in sound condition against approved dispatch demand schedule.'
  );
  const [skuPricingMap, setSkuPricingMap] = useState<Record<string, EditableSkuPricing>>({});
  const [partyDraftMap, setPartyDraftMap] = useState<Record<string, PartyRowDraft>>({});

  useEffect(() => {
    if (!open) return;
    setFirmAppName(branding.appName || DEFAULT_BRAND_NAME);
    setFirmLegalName(branding.companyLegalName || '');
    setFirmGstin(branding.gstin || '');
    setFirmPhone(branding.phone || '');
    setFirmEmail(branding.email || '');
    setFirmAddress(branding.address || '');
    if (!branding.companyLegalName.trim() || !branding.address.trim()) {
      setShowFirmEditor(true);
    }
  }, [
    open,
    branding.appName,
    branding.companyLegalName,
    branding.gstin,
    branding.phone,
    branding.email,
    branding.address,
  ]);

  useEffect(() => {
    if (!open) return;
    document.body.classList.add('gd-printing-modal', 'gd-print-portrait');
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => {
      window.removeEventListener('keydown', onKeyDown);
      document.body.classList.remove('gd-printing-modal', 'gd-print-portrait');
    };
  }, [open, onClose]);

  const targetMatrix = useMemo(() => {
    if (!open) return null;
    if (selectedDemandId === 'ACTIVE' && activeMatrix && !activeMatrix.isMultiDemand) {
      return enrichMatrixOrderMetadata(activeMatrix, cleanedData, archive);
    }
    const fallbackId =
      selectedDemandId !== 'ACTIVE'
        ? selectedDemandId
        : activeMatrix && !activeMatrix.isMultiDemand
        ? activeMatrix.demandId
        : demandOptions[0]?.demandId || '';
    if (!fallbackId) return null;
    const mat = buildDemandMatrixFromArchiveIds(archive, [fallbackId]);
    return mat ? enrichMatrixOrderMetadata(mat, cleanedData, archive) : null;
  }, [open, selectedDemandId, activeMatrix, archive, cleanedData, demandOptions]);

  const targetMeta = useMemo(
    () => (targetMatrix ? getDemandMetaEntry(demandMeta, targetMatrix.demandId) : undefined),
    [demandMeta, targetMatrix]
  );

  const sapObdNo = useMemo(() => {
    if (!targetMatrix) return '';
    const idUp = targetMatrix.demandId.trim().toUpperCase();
    return (
      archive.find((r) => r.demandId.trim().toUpperCase() === idUp && r.sapObdNo?.trim())
        ?.sapObdNo || ''
    );
  }, [targetMatrix, archive]);

  // Seed per-party draft addresses/GSTINs from saved partyBillingDetails
  useEffect(() => {
    if (!open || !targetMatrix) return;
    setPartyDraftMap((prev) => {
      const next: Record<string, PartyRowDraft> = { ...prev };
      for (const row of targetMatrix.rows) {
        const key = normalizePartyBillingKey(row);
        const saved = partyBillingDetails[key];
        if (!next[key]) {
          next[key] = {
            address: saved?.address || '',
            gstin: saved?.gstin || '',
            placeOfSupply: saved?.placeOfSupply || row.route || targetMatrix.route || '',
            ewayBillNo: '',
          };
        }
      }
      return next;
    });
  }, [open, targetMatrix, partyBillingDetails]);

  // Reset stop & buyer fields only when modal opens or demand/scope/stop selection changes
  useEffect(() => {
    if (!open || !targetMatrix) return;
    const safeStopIdx =
      selectedStopIndex >= 0 && selectedStopIndex < targetMatrix.rows.length
        ? selectedStopIndex
        : 0;
    if (safeStopIdx !== selectedStopIndex) {
      setSelectedStopIndex(0);
    }
    if (scopeMode === 'SINGLE' && targetMatrix.rows[safeStopIdx]) {
      const stopRow = targetMatrix.rows[safeStopIdx];
      const key = normalizePartyBillingKey(stopRow);
      const saved = partyBillingDetails[key];
      const draft = partyDraftMap[key];
      setBuyerName(stopRow.partyName || 'Consignee');
      setBuyerCode(
        [stopRow.agNo ? `AG ${stopRow.agNo}` : '', stopRow.drCode].filter(Boolean).join(' / ')
      );
      setBuyerAddress(draft?.address ?? saved?.address ?? '');
      setBuyerGstin(draft?.gstin ?? saved?.gstin ?? '');
      setPlaceOfSupply(
        draft?.placeOfSupply ?? saved?.placeOfSupply ?? stopRow.route ?? targetMatrix.route ?? ''
      );
      setEwayBillNo(draft?.ewayBillNo ?? '');
    } else if (scopeMode === 'WHOLE') {
      const partyCount = targetMatrix.rows.length;
      const firstParty = targetMatrix.rows[0]?.partyName || 'Dispatch Consignee';
      const firstSaved =
        partyCount === 1 && targetMatrix.rows[0]
          ? partyBillingDetails[normalizePartyBillingKey(targetMatrix.rows[0])]
          : undefined;
      setBuyerName(
        partyCount <= 1 ? firstParty : `Consolidated Dispatch (${partyCount} Parties)`
      );
      setBuyerCode(
        partyCount <= 1
          ? targetMatrix.rows[0]?.drCode || ''
          : targetMatrix.rows
              .slice(0, 3)
              .map((r) => r.drCode)
              .filter(Boolean)
              .join(', ')
      );
      setBuyerAddress(firstSaved?.address || '');
      setBuyerGstin(firstSaved?.gstin || '');
      setPlaceOfSupply(firstSaved?.placeOfSupply || targetMatrix.route || '');
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, targetMatrix?.demandId, scopeMode, selectedStopIndex]);

  useEffect(() => {
    if (!open || !targetMatrix) return;
    setLrGatePassNo(targetMeta?.lrChallanNo || '');
  }, [open, targetMatrix?.demandId, targetMeta?.lrChallanNo]);

  // Sync doc number prefix & next seq whenever docKind or modal opens
  useEffect(() => {
    if (!open) return;
    if (docKind === 'DELIVERY_CHALLAN') {
      setDocNo(`${branding.challanPrefix || 'DC-'}${branding.nextChallanSeq || 1001}`);
    } else {
      setDocNo(`${branding.invoicePrefix || 'INV-'}${branding.nextInvoiceSeq || 1001}`);
    }
  }, [
    open,
    docKind,
    branding.challanPrefix,
    branding.nextChallanSeq,
    branding.invoicePrefix,
    branding.nextInvoiceSeq,
  ]);

  const fileRateBySku = useMemo(() => {
    const out = new Map<string, { rate: number; unit: 'BAG' | 'MT' }>();
    if (!targetMatrix) return out;
    const candidateRows =
      scopeMode === 'SINGLE' && targetMatrix.rows[selectedStopIndex]
        ? [targetMatrix.rows[selectedStopIndex]]
        : targetMatrix.rows;
    for (const prod of targetMatrix.products) {
      const skuKey = normalizeSkuKey(prod.materialCode || prod.key);
      for (const row of candidateRows) {
        const r = Number(row.unitRates?.[prod.key]) || 0;
        if (r > 0) {
          out.set(skuKey, { rate: r, unit: row.rateUnits?.[prod.key] || 'BAG' });
          break;
        }
      }
      if (!out.has(skuKey)) {
        const matchClean = cleanedData.find(
          (c) => normalizeSkuKey(c.productCode) === skuKey && (Number(c.unitRate) || 0) > 0
        );
        if (matchClean && matchClean.unitRate) {
          out.set(skuKey, {
            rate: matchClean.unitRate,
            unit: matchClean.rateUnit || 'BAG',
          });
        } else {
          const matchArch = archive.find(
            (a) => normalizeSkuKey(a.materialCode) === skuKey && (Number(a.unitRate) || 0) > 0
          );
          if (matchArch && matchArch.unitRate) {
            out.set(skuKey, {
              rate: matchArch.unitRate,
              unit: matchArch.rateUnit || 'BAG',
            });
          }
        }
      }
    }
    return out;
  }, [targetMatrix, scopeMode, selectedStopIndex, cleanedData, archive]);

  // Reset manual edits when switching demand or closing modal
  useEffect(() => {
    if (!open) {
      setSkuPricingMap({});
      return;
    }
    setSkuPricingMap({});
  }, [open, targetMatrix?.demandId]);

  // Seed SKU pricing map from Open Qty file Rate column first, then savedSkuRates
  useEffect(() => {
    if (!open || !targetMatrix) return;
    setSkuPricingMap((prev) => {
      const next: Record<string, EditableSkuPricing> = { ...prev };
      for (const prod of targetMatrix.products) {
        const key = normalizeSkuKey(prod.materialCode || prod.key);
        const existing = prev[key];
        const saved = savedSkuRates[key];
        const fileRate = fileRateBySku.get(key);
        if (existing && existing.manuallyEdited) {
          next[key] = existing;
          continue;
        }
        const hasFileRate = Boolean(fileRate && fileRate.rate > 0);
        next[key] = {
          hsnCode: existing?.hsnCode || saved?.hsnCode || '2309',
          rate: hasFileRate ? fileRate!.rate : saved?.rate ?? 0,
          rateUnit: hasFileRate ? fileRate!.unit : saved?.rateUnit || 'BAG',
          discountPct: existing?.discountPct ?? 0,
          gstPct: existing?.gstPct ?? saved?.gstPct ?? 0,
          fromOrderFile: hasFileRate,
          manuallyEdited: false,
        };
      }
      return next;
    });
  }, [open, targetMatrix, fileRateBySku, savedSkuRates]);

  const buildItemsAndTotals = useCallback(
    (rows: DemandMatrixRow[], applyFreight: number) => {
      if (!targetMatrix) {
        return {
          items: [] as BillingDocLineItem[],
          totalBags: 0,
          totalMt: 0,
          totalTaxable: 0,
          totalCgst: 0,
          totalSgst: 0,
          totalIgst: 0,
          roundOff: 0,
          grandTotal: 0,
        };
      }
      const list: BillingDocLineItem[] = [];
      let sno = 1;
      for (const prod of targetMatrix.products) {
        let bags = 0;
        for (const row of rows) {
          bags += Number(row.quantities[prod.key]) || 0;
        }
        if (bags <= 0) continue;

        const { kg } = parseUnitWeightKg(prod.productDescription, defaultBagWeightKg);
        const mt = (bags * kg) / 1000;
        const key = normalizeSkuKey(prod.materialCode || prod.key);
        const pricing = skuPricingMap[key] || {
          hsnCode: '2309',
          rate: 0,
          rateUnit: 'BAG' as const,
          discountPct: 0,
          gstPct: 0,
        };
        const singleRowRate =
          rows.length === 1 && !pricing.manuallyEdited
            ? Number(rows[0].unitRates?.[prod.key]) || 0
            : 0;
        const resolvedRate =
          singleRowRate > 0 ? singleRowRate : Number(pricing.rate) || 0;
        const resolvedRateUnit: 'BAG' | 'MT' =
          singleRowRate > 0
            ? rows[0].rateUnits?.[prod.key] || pricing.rateUnit
            : pricing.rateUnit;
        const baseUnits = resolvedRateUnit === 'MT' ? mt : bags;
        const gross = baseUnits * resolvedRate;
        const disc =
          gross * (Math.max(0, Math.min(100, Number(pricing.discountPct) || 0)) / 100);
        const taxable = Math.max(0, gross - disc);
        const effGst =
          taxSupplyType === 'EXEMPT' ? 0 : Math.max(0, Number(pricing.gstPct) || 0);
        const gstAmt = taxable * (effGst / 100);
        const cgstAmt = taxSupplyType === 'INTRA_CGST_SGST' ? gstAmt / 2 : 0;
        const sgstAmt = taxSupplyType === 'INTRA_CGST_SGST' ? gstAmt / 2 : 0;
        const igstAmt = taxSupplyType === 'INTER_IGST' ? gstAmt : 0;

        list.push({
          sno: sno++,
          materialCode: prod.materialCode || prod.key,
          description: prod.productDescription,
          hsnCode: pricing.hsnCode || '2309',
          bags,
          mt,
          rateUnit: resolvedRateUnit,
          rate: resolvedRate,
          discountPct: Number(pricing.discountPct) || 0,
          gstPct: effGst,
          taxableValue: taxable,
          cgstAmt,
          sgstAmt,
          igstAmt,
          lineTotal: taxable + cgstAmt + sgstAmt + igstAmt,
        });
      }

      let totalBags = 0;
      let totalMt = 0;
      let totalTaxable = 0;
      let totalCgst = 0;
      let totalSgst = 0;
      let totalIgst = 0;
      for (const item of list) {
        totalBags += item.bags;
        totalMt += item.mt;
        totalTaxable += item.taxableValue;
        totalCgst += item.cgstAmt;
        totalSgst += item.sgstAmt;
        totalIgst += item.igstAmt;
      }
      const subGrand =
        totalTaxable + totalCgst + totalSgst + totalIgst + (Number(applyFreight) || 0);
      const rounded = Math.round(subGrand);
      const roundOff = Number((rounded - subGrand).toFixed(2));
      return {
        items: list,
        totalBags,
        totalMt,
        totalTaxable,
        totalCgst,
        totalSgst,
        totalIgst,
        roundOff,
        grandTotal: rounded,
      };
    },
    [targetMatrix, defaultBagWeightKg, skuPricingMap, taxSupplyType]
  );

  // Active items for SKU pricing editor table (always mirrors selected scope or whole truck)
  const editorItems = useMemo(() => {
    if (!targetMatrix) return [];
    const rows =
      scopeMode === 'SINGLE' && targetMatrix.rows[selectedStopIndex]
        ? [targetMatrix.rows[selectedStopIndex]]
        : targetMatrix.rows;
    return buildItemsAndTotals(rows, freightCharges).items;
  }, [targetMatrix, scopeMode, selectedStopIndex, buildItemsAndTotals, freightCharges]);

  // Build final list of rendered A4 documents (1 for Whole/Single, N for All Parties Separate)
  const renderedDocuments = useMemo<BillingDocumentPayload[]>(() => {
    if (!targetMatrix) return [];
    const isChallan = docKind === 'DELIVERY_CHALLAN';
    const prefix = isChallan ? branding.challanPrefix || 'DC-' : branding.invoicePrefix || 'INV-';
    const baseSeq = isChallan ? branding.nextChallanSeq || 1001 : branding.nextInvoiceSeq || 1001;

    if (scopeMode === 'ALL_SEPARATE') {
      const docs: BillingDocumentPayload[] = [];
      targetMatrix.rows.forEach((row, idx) => {
        const calc = buildItemsAndTotals([row], 0);
        if (calc.items.length === 0) return;
        const key = normalizePartyBillingKey(row);
        const draft = partyDraftMap[key];
        const saved = partyBillingDetails[key];
        const docNumber = `${prefix}${baseSeq + docs.length}`;
        docs.push({
          docKind,
          docNo: docNumber,
          docDate: docDate.trim() || todayFormatted(),
          demandId: targetMatrix.demandId || '-',
          colorCode: targetMatrix.colorCode || '-',
          vehicleNo: targetMatrix.vehicleNo || '-',
          route: row.route || targetMatrix.route || 'ALL',
          sapObdNo,
          salesOrderRef: row.salesOrder || '',
          lrGatePassNo: lrGatePassNo || '',
          ewayBillNo: draft?.ewayBillNo || ewayBillNo || '',
          transporterName: targetMeta?.transporterName || '',
          driverName: targetMeta?.driverName || '',
          driverMobile: targetMeta?.driverMobile || '',
          buyerName: row.partyName || `Party Stop #${idx + 1}`,
          buyerAddress: draft?.address ?? saved?.address ?? '',
          buyerGstin: draft?.gstin ?? saved?.gstin ?? '',
          buyerCode: [row.agNo ? `AG ${row.agNo}` : '', row.drCode].filter(Boolean).join(' / '),
          placeOfSupply: draft?.placeOfSupply ?? saved?.placeOfSupply ?? row.route ?? targetMatrix.route ?? '',
          taxSupplyType,
          showAmountsOnChallan,
          freightCharges: 0,
          roundOff: calc.roundOff,
          notes,
          items: calc.items,
          totalBags: calc.totalBags,
          totalMt: calc.totalMt,
          totalTaxable: calc.totalTaxable,
          totalCgst: calc.totalCgst,
          totalSgst: calc.totalSgst,
          totalIgst: calc.totalIgst,
          grandTotal: calc.grandTotal,
          branding,
        });
      });
      return docs;
    }

    const rows =
      scopeMode === 'SINGLE' && targetMatrix.rows[selectedStopIndex]
        ? [targetMatrix.rows[selectedStopIndex]]
        : targetMatrix.rows;
    const calc = buildItemsAndTotals(rows, freightCharges);
    const salesOrdersRef = (
      scopeMode === 'SINGLE' && targetMatrix.rows[selectedStopIndex]
        ? [targetMatrix.rows[selectedStopIndex].salesOrder]
        : Array.from(new Set(targetMatrix.rows.map((r) => r.salesOrder).filter(Boolean)))
    )
      .filter(Boolean)
      .join(', ');

    return [
      {
        docKind,
        docNo: docNo.trim() || `${prefix}${baseSeq}`,
        docDate: docDate.trim() || todayFormatted(),
        demandId: targetMatrix.demandId || '-',
        colorCode: targetMatrix.colorCode || '-',
        vehicleNo: targetMatrix.vehicleNo || '-',
        route: targetMatrix.route || 'ALL',
        sapObdNo,
        salesOrderRef: salesOrdersRef,
        lrGatePassNo,
        ewayBillNo,
        transporterName: targetMeta?.transporterName || '',
        driverName: targetMeta?.driverName || '',
        driverMobile: targetMeta?.driverMobile || '',
        buyerName,
        buyerAddress,
        buyerGstin,
        buyerCode,
        placeOfSupply,
        taxSupplyType,
        showAmountsOnChallan,
        freightCharges: Number(freightCharges) || 0,
        roundOff: calc.roundOff,
        notes,
        items: calc.items,
        totalBags: calc.totalBags,
        totalMt: calc.totalMt,
        totalTaxable: calc.totalTaxable,
        totalCgst: calc.totalCgst,
        totalSgst: calc.totalSgst,
        totalIgst: calc.totalIgst,
        grandTotal: calc.grandTotal,
        branding,
      },
    ];
  }, [
    targetMatrix,
    docKind,
    branding,
    scopeMode,
    buildItemsAndTotals,
    partyDraftMap,
    partyBillingDetails,
    docDate,
    sapObdNo,
    lrGatePassNo,
    ewayBillNo,
    targetMeta,
    taxSupplyType,
    showAmountsOnChallan,
    notes,
    selectedStopIndex,
    freightCharges,
    docNo,
    buyerName,
    buyerAddress,
    buyerGstin,
    buyerCode,
    placeOfSupply,
  ]);

  if (!open) return null;

  const brandTitle = getDisplayBrandName(branding);
  const sellerName = (branding.companyLegalName || '').trim() || brandTitle;
  const isChallan = docKind === 'DELIVERY_CHALLAN';
  const showRatesInPreview = !isChallan || showAmountsOnChallan;
  const allowStampHere = isChallan ? branding.showStampOnChallan : branding.showStampOnBilling;
  const hasValidDocs = renderedDocuments.some((d) => d.items.length > 0);

  const handleSaveFirmQuickProfile = () => {
    if (!onSaveBranding) return;
    const cleanApp = firmAppName.trim() || DEFAULT_BRAND_NAME;
    const nextBranding: WorkspaceBrandingConfig = {
      ...branding,
      appName: cleanApp,
      companyLegalName: firmLegalName.trim(),
      gstin: firmGstin.trim().toUpperCase(),
      phone: firmPhone.trim(),
      email: firmEmail.trim(),
      address: firmAddress.trim(),
    };
    onSaveBranding(nextBranding);
    setShowFirmEditor(false);
    notify(
      'success',
      'Company & App Profile Saved',
      `${nextBranding.companyLegalName || cleanApp} details synced across Challan, Invoice & App.`
    );
  };

  const handleSaveMasterRates = () => {
    const merged: Record<string, BillingSkuRateEntry> = { ...savedSkuRates };
    for (const [k, v] of Object.entries(skuPricingMap)) {
      merged[k] = {
        rate: Number(v.rate) || 0,
        rateUnit: v.rateUnit,
        hsnCode: v.hsnCode || '2309',
        gstPct: Number(v.gstPct) || 0,
      };
    }
    onSaveSkuRates(merged);
    notify(
      'success',
      'SKU Billing Rates Saved',
      'Agli baar Challan / Billing kholne par yeh HSN, Unit Rate aur GST % auto-fill ho jayenge.'
    );
  };

  const handleSavePartyDetailsToMaster = () => {
    if (!onSavePartyBillingDetails) return;
    const nextMerged: Record<string, PartyBillingDetailEntry> = { ...partyBillingDetails };
    if (scopeMode === 'SINGLE' && targetMatrix?.rows[selectedStopIndex]) {
      const row = targetMatrix.rows[selectedStopIndex];
      const key = normalizePartyBillingKey(row);
      nextMerged[key] = {
        address: buyerAddress.trim(),
        gstin: buyerGstin.trim().toUpperCase(),
        placeOfSupply: placeOfSupply.trim(),
      };
    } else if (targetMatrix) {
      for (const row of targetMatrix.rows) {
        const key = normalizePartyBillingKey(row);
        const draft = partyDraftMap[key];
        if (draft) {
          nextMerged[key] = {
            address: draft.address.trim(),
            gstin: draft.gstin.trim().toUpperCase(),
            placeOfSupply: draft.placeOfSupply.trim(),
          };
        }
      }
    }
    onSavePartyBillingDetails(nextMerged);
    notify(
      'success',
      'Party Billing Addresses Saved',
      'Party Address, GSTIN aur Place of Supply cloud & local master me save ho gaya hai.'
    );
  };

  const handleDownloadPdf = () => {
    if (!targetMatrix || !hasValidDocs) {
      notify('warning', 'No Items Found', 'Pehle koi valid Demand select karein.');
      return;
    }
    const validDocs = renderedDocuments.filter((d) => d.items.length > 0);
    const fname = downloadBatchBillingDocumentsPdf(validDocs);
    onAdvanceDocSequence?.(docKind, validDocs.length);
    notify(
      'success',
      validDocs.length > 1 ? `All ${validDocs.length} Party Docs Downloaded` : 'Document PDF Downloaded',
      `${fname} saved successfully.`
    );
  };

  const handlePrintA4 = () => {
    if (!targetMatrix || !hasValidDocs) return;
    const validCount = renderedDocuments.filter((d) => d.items.length > 0).length;
    window.print();
    onAdvanceDocSequence?.(docKind, validCount);
  };

  const updateSkuField = (skuKey: string, patch: Partial<EditableSkuPricing>) => {
    const editedRate = 'rate' in patch || 'rateUnit' in patch;
    setSkuPricingMap((prev) => ({
      ...prev,
      [skuKey]: {
        ...(prev[skuKey] || {
          hsnCode: '2309',
          rate: 0,
          rateUnit: 'BAG',
          discountPct: 0,
          gstPct: 0,
        }),
        ...patch,
        ...(editedRate ? { manuallyEdited: true, fromOrderFile: false } : {}),
      },
    }));
  };

  const handleReloadRatesFromOrderFile = () => {
    if (!targetMatrix) return;
    setSkuPricingMap((prev) => {
      const next: Record<string, EditableSkuPricing> = { ...prev };
      for (const prod of targetMatrix.products) {
        const key = normalizeSkuKey(prod.materialCode || prod.key);
        const fileRate = fileRateBySku.get(key);
        const saved = savedSkuRates[key];
        const prevEntry = prev[key];
        const hasFile = Boolean(fileRate && fileRate.rate > 0);
        next[key] = {
          hsnCode: prevEntry?.hsnCode || saved?.hsnCode || '2309',
          rate: hasFile ? fileRate!.rate : saved?.rate ?? 0,
          rateUnit: hasFile ? fileRate!.unit : saved?.rateUnit || 'BAG',
          discountPct: prevEntry?.discountPct ?? 0,
          gstPct: prevEntry?.gstPct ?? saved?.gstPct ?? 0,
          fromOrderFile: hasFile,
          manuallyEdited: false,
        };
      }
      return next;
    });
    notify(
      'success',
      'Open Qty File Rates Loaded',
      `${fileRateBySku.size} SKU rate(s) synced from Pending Order file.`
    );
  };

  const updatePartyDraftField = (partyKey: string, patch: Partial<PartyRowDraft>) => {
    setPartyDraftMap((prev) => ({
      ...prev,
      [partyKey]: {
        ...(prev[partyKey] || {
          address: '',
          gstin: '',
          placeOfSupply: '',
          ewayBillNo: '',
        }),
        ...patch,
      },
    }));
  };

  const modalContent = (
    <div
      className="gd-print-modal-root fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-4"
      onClick={onClose}
    >
      <div
        className="gd-print-modal-dialog bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-6xl max-h-[94vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Top Control Bar */}
        <div className="no-print px-5 py-3 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2 shrink-0">
          <div className="flex items-center gap-2 min-w-0">
            <Receipt className="w-4 h-4 text-blue-700 shrink-0" />
            <div className="min-w-0">
              <h2 className="text-sm font-bold text-slate-900 truncate">
                Delivery Challan &amp; Billing Document Studio
              </h2>
              <p className="text-[11px] text-slate-500 truncate">
                Seller: <strong>{sellerName}</strong>
                {branding.address.trim() ? ` · ${branding.address.trim()}` : ' · Address not set yet'}
              </p>
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            {onSaveBranding && (
              <button
                type="button"
                onClick={() => setShowFirmEditor((v) => !v)}
                className={`inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold rounded-md border ${
                  !branding.companyLegalName.trim() || !branding.address.trim()
                    ? 'text-amber-950 bg-amber-50 border-amber-300 hover:bg-amber-100'
                    : 'text-slate-800 bg-white border-slate-300 hover:bg-slate-100'
                }`}
              >
                <Building2 className="w-3.5 h-3.5 text-blue-700" />
                Firm Name &amp; Address
                {showFirmEditor ? (
                  <ChevronUp className="w-3 h-3" />
                ) : (
                  <ChevronDown className="w-3 h-3" />
                )}
              </button>
            )}
            {onOpenBrandStudio && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenBrandStudio();
                }}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded-md"
              >
                <Stamp className="w-3.5 h-3.5" />
                Stamp &amp; Sign Studio
              </button>
            )}
            <button
              type="button"
              onClick={() => setBwPrint((v) => !v)}
              className={`px-2.5 py-1.5 text-xs font-semibold rounded-md border ${
                bwPrint
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-white text-slate-700 border-slate-300'
              }`}
            >
              {bwPrint ? 'B&W Laser' : 'Color'}
            </button>
            <button
              type="button"
              onClick={handlePrintA4}
              disabled={!targetMatrix || !hasValidDocs}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-900 bg-white border border-slate-300 hover:bg-slate-100 rounded-md disabled:opacity-45"
            >
              <Printer className="w-3.5 h-3.5" />
              {renderedDocuments.length > 1
                ? `Print All ${renderedDocuments.length} Docs`
                : 'Print A4'}
            </button>
            <button
              type="button"
              onClick={handleDownloadPdf}
              disabled={!targetMatrix || !hasValidDocs}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-45"
            >
              <Download className="w-3.5 h-3.5" />
              {renderedDocuments.length > 1
                ? `Download All ${renderedDocuments.length} PDFs`
                : 'Download A4 PDF'}
            </button>
            <button
              type="button"
              onClick={onClose}
              aria-label="Close Delivery Challan and Billing Studio"
              className="p-1.5 text-slate-400 hover:text-slate-800 rounded"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Scrollable Workspace + Printable A4 Sheets */}
        <div className="gd-print-modal-scroll flex-1 overflow-y-auto p-4 sm:p-5 bg-slate-100 space-y-4">
          {/* Quick Inline Company Name & Address Setup Drawer */}
          {showFirmEditor && onSaveBranding && (
            <div className="no-print bg-blue-50/90 border border-blue-200 rounded-lg p-3.5 space-y-2.5 text-xs">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="font-bold text-slate-900 flex items-center gap-1.5">
                  <Building2 className="w-4 h-4 text-blue-700" />
                  Company / Firm Name, App Name &amp; Address Setup (Auto-Syncs Everywhere)
                </div>
                <button
                  type="button"
                  onClick={handleSaveFirmQuickProfile}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
                >
                  <Save className="w-3.5 h-3.5" />
                  Save Firm &amp; Address
                </button>
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2.5">
                <div>
                  <label className="block font-semibold text-slate-700 mb-0.5">
                    App Header Name
                  </label>
                  <input
                    type="text"
                    value={firmAppName}
                    onChange={(e) => setFirmAppName(e.target.value)}
                    placeholder="e.g. Shree Agro Dispatch"
                    className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded font-semibold"
                  />
                </div>
                <div className="lg:col-span-2">
                  <label className="block font-semibold text-slate-700 mb-0.5">
                    Company / Mill Legal Name (Challan &amp; Invoice Header)
                  </label>
                  <input
                    type="text"
                    value={firmLegalName}
                    onChange={(e) => setFirmLegalName(e.target.value)}
                    placeholder="e.g. Shree Agro Feeds Pvt. Ltd."
                    className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded font-semibold"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-0.5">Seller GSTIN</label>
                  <input
                    type="text"
                    value={firmGstin}
                    onChange={(e) => setFirmGstin(e.target.value.toUpperCase())}
                    placeholder="07AABCU9603R1ZM"
                    className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded font-mono uppercase"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-0.5">Firm Phone</label>
                  <input
                    type="text"
                    value={firmPhone}
                    onChange={(e) => setFirmPhone(e.target.value)}
                    placeholder="+91 98XXXXXXXX"
                    className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded font-mono"
                  />
                </div>
                <div className="lg:col-span-3">
                  <label className="block font-semibold text-slate-700 mb-0.5">
                    Company / Plant Full Address
                  </label>
                  <input
                    type="text"
                    value={firmAddress}
                    onChange={(e) => setFirmAddress(e.target.value)}
                    placeholder="Plot No, Industrial Area, City, State, PIN Code"
                    className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded"
                  />
                </div>
                <div className="lg:col-span-2">
                  <label className="block font-semibold text-slate-700 mb-0.5">Firm Email</label>
                  <input
                    type="email"
                    value={firmEmail}
                    onChange={(e) => setFirmEmail(e.target.value)}
                    placeholder="dispatch@firm.in"
                    className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded"
                  />
                </div>
              </div>
            </div>
          )}

          {!targetMatrix ? (
            <div className="no-print bg-white border border-slate-200 rounded-lg p-10 text-center space-y-2">
              <Truck className="w-8 h-8 text-slate-400 mx-auto" />
              <div className="text-sm font-bold text-slate-800">No Dispatch Demand Available</div>
              <p className="text-xs text-slate-500 max-w-md mx-auto">
                Delivery Challan ya Billing Document generate karne ke liye pehle Quick Input se ek
                Demand plan karein ya Archive se demand load karein.
              </p>
            </div>
          ) : (
            <>
              {/* Configuration Controls (Hidden during Print) */}
              <div className="no-print bg-white border border-slate-200 rounded-lg p-4 space-y-3 text-xs">
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      Document Type
                    </label>
                    <div className="grid grid-cols-2 gap-1 p-0.5 bg-slate-100 rounded-md border border-slate-200">
                      <button
                        type="button"
                        onClick={() => setDocKind('DELIVERY_CHALLAN')}
                        className={`px-2 py-1.5 rounded text-[11px] font-semibold transition-colors ${
                          docKind === 'DELIVERY_CHALLAN'
                            ? 'bg-white text-slate-900 shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Delivery Challan
                      </button>
                      <button
                        type="button"
                        onClick={() => setDocKind('TAX_INVOICE')}
                        className={`px-2 py-1.5 rounded text-[11px] font-semibold transition-colors ${
                          docKind === 'TAX_INVOICE'
                            ? 'bg-white text-slate-900 shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Tax / Bill Invoice
                      </button>
                    </div>
                  </div>

                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      Select Truck / Demand
                    </label>
                    <select
                      value={selectedDemandId}
                      onChange={(e) => {
                        setSelectedDemandId(e.target.value);
                        setSelectedStopIndex(0);
                      }}
                      className="w-full px-2.5 py-1.5 border border-slate-300 rounded-md bg-white font-medium"
                    >
                      {activeMatrix && !activeMatrix.isMultiDemand && (
                        <option value="ACTIVE">
                          Active: {activeMatrix.vehicleNo} ({activeMatrix.colorCode}) ·{' '}
                          {activeMatrix.demandId}
                        </option>
                      )}
                      {demandOptions.map((d) => (
                        <option key={d.demandId} value={d.demandId}>
                          {d.vehicleNo} ({d.colorCode}) · {d.demandId} · {d.totalQty} Bags
                        </option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      Party Invoice / Challan Mode
                    </label>
                    <div className="grid grid-cols-3 gap-1 p-0.5 bg-slate-100 rounded-md border border-slate-200">
                      <button
                        type="button"
                        onClick={() => setScopeMode('WHOLE')}
                        className={`px-1.5 py-1.5 rounded text-[10px] font-semibold transition-colors truncate ${
                          scopeMode === 'WHOLE'
                            ? 'bg-white text-slate-900 shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Whole Truck
                      </button>
                      <button
                        type="button"
                        onClick={() => setScopeMode('SINGLE')}
                        className={`px-1.5 py-1.5 rounded text-[10px] font-semibold transition-colors truncate ${
                          scopeMode === 'SINGLE'
                            ? 'bg-white text-slate-900 shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Single Party
                      </button>
                      <button
                        type="button"
                        onClick={() => setScopeMode('ALL_SEPARATE')}
                        className={`px-1.5 py-1.5 rounded text-[10px] font-semibold transition-colors truncate ${
                          scopeMode === 'ALL_SEPARATE'
                            ? 'bg-blue-700 text-white shadow-xs'
                            : 'text-blue-800 hover:bg-blue-50'
                        }`}
                      >
                        All Separate ({targetMatrix.rows.length})
                      </button>
                    </div>
                  </div>

                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      GST / Tax Mode
                    </label>
                    <select
                      value={taxSupplyType}
                      onChange={(e) => setTaxSupplyType(e.target.value as TaxSupplyType)}
                      className="w-full px-2.5 py-1.5 border border-slate-300 rounded-md bg-white font-medium"
                    >
                      <option value="EXEMPT">0% Exempt (Cattle Feed / Non-GST)</option>
                      <option value="INTRA_CGST_SGST">Intra-State (CGST + SGST)</option>
                      <option value="INTER_IGST">Inter-State (IGST)</option>
                    </select>
                  </div>
                </div>

                {/* Party Picker for SINGLE mode OR Per-Party Address Table for ALL_SEPARATE */}
                {scopeMode === 'SINGLE' && (
                  <div className="pt-2 border-t border-slate-200 flex flex-wrap items-center gap-3">
                    <div className="flex-1 min-w-[240px]">
                      <label className="block font-semibold text-slate-600 mb-0.5">
                        Select Specific Party / Stop
                      </label>
                      <select
                        value={selectedStopIndex}
                        onChange={(e) => setSelectedStopIndex(Number(e.target.value) || 0)}
                        className="w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white font-medium"
                      >
                        {targetMatrix.rows.map((r, idx) => (
                          <option key={`${r.orderKey}_${idx}`} value={idx}>
                            Stop #{idx + 1}: {r.partyName} ({r.drCode || r.agNo})
                          </option>
                        ))}
                      </select>
                    </div>
                    {onSavePartyBillingDetails && (
                      <button
                        type="button"
                        onClick={handleSavePartyDetailsToMaster}
                        className="mt-4 inline-flex items-center gap-1 px-2.5 py-1.5 text-[11px] font-semibold text-indigo-900 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded"
                      >
                        <Save className="w-3 h-3" />
                        Save Party Address / GSTIN
                      </button>
                    )}
                  </div>
                )}

                {scopeMode === 'ALL_SEPARATE' && (
                  <div className="pt-2 border-t border-slate-200 space-y-2">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="font-semibold text-blue-950 flex items-center gap-1.5">
                        <Users className="w-3.5 h-3.5 text-blue-700" />
                        Har Party Ka Alag {isChallan ? 'Delivery Challan' : 'Tax Invoice'} (
                        {renderedDocuments.length} Separate Docs Auto-Numbered)
                      </div>
                      {onSavePartyBillingDetails && (
                        <button
                          type="button"
                          onClick={handleSavePartyDetailsToMaster}
                          className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-indigo-900 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded"
                        >
                          <Save className="w-3 h-3" />
                          Save All Party Addresses to Master
                        </button>
                      )}
                    </div>
                    <div className="overflow-x-auto border border-slate-200 rounded-md max-h-48">
                      <table className="w-full text-left border-collapse text-[11px]">
                        <thead className="bg-slate-100 text-slate-700 sticky top-0">
                          <tr>
                            <th className="px-2 py-1.5">Party Name &amp; Code</th>
                            <th className="px-2 py-1.5">Buyer Address (Optional)</th>
                            <th className="px-2 py-1.5 w-36">Buyer GSTIN</th>
                            <th className="px-2 py-1.5 w-32">Place of Supply</th>
                            <th className="px-2 py-1.5 w-28">E-Way Bill</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200 bg-white">
                          {targetMatrix.rows.map((row, idx) => {
                            const key = normalizePartyBillingKey(row);
                            const draft = partyDraftMap[key] || {
                              address: '',
                              gstin: '',
                              placeOfSupply: row.route || targetMatrix.route || '',
                              ewayBillNo: '',
                            };
                            return (
                              <tr key={`${row.orderKey}_${idx}`}>
                                <td className="px-2 py-1 font-medium text-slate-900">
                                  <div>
                                    #{idx + 1} {row.partyName}
                                  </div>
                                  <div className="text-[10px] text-slate-500 font-mono-num">
                                    {[row.agNo ? `AG ${row.agNo}` : '', row.drCode, row.salesOrder]
                                      .filter(Boolean)
                                      .join(' · ')}
                                  </div>
                                </td>
                                <td className="px-1.5 py-1">
                                  <input
                                    type="text"
                                    value={draft.address}
                                    onChange={(e) =>
                                      updatePartyDraftField(key, { address: e.target.value })
                                    }
                                    placeholder="Village / Town / District"
                                    className="w-full px-1.5 py-1 border border-slate-300 rounded"
                                  />
                                </td>
                                <td className="px-1.5 py-1">
                                  <input
                                    type="text"
                                    value={draft.gstin}
                                    onChange={(e) =>
                                      updatePartyDraftField(key, {
                                        gstin: e.target.value.toUpperCase(),
                                      })
                                    }
                                    placeholder="GSTIN"
                                    className="w-full px-1.5 py-1 border border-slate-300 rounded font-mono uppercase"
                                  />
                                </td>
                                <td className="px-1.5 py-1">
                                  <input
                                    type="text"
                                    value={draft.placeOfSupply}
                                    onChange={(e) =>
                                      updatePartyDraftField(key, {
                                        placeOfSupply: e.target.value,
                                      })
                                    }
                                    className="w-full px-1.5 py-1 border border-slate-300 rounded"
                                  />
                                </td>
                                <td className="px-1.5 py-1">
                                  <input
                                    type="text"
                                    value={draft.ewayBillNo}
                                    onChange={(e) =>
                                      updatePartyDraftField(key, { ewayBillNo: e.target.value })
                                    }
                                    placeholder="EWB No"
                                    className="w-full px-1.5 py-1 border border-slate-300 rounded font-mono-num"
                                  />
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}

                {/* Metadata Inputs Row */}
                <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-6 gap-2.5 pt-2 border-t border-slate-200">
                  {scopeMode !== 'ALL_SEPARATE' && (
                    <div>
                      <label className="block font-semibold text-slate-600 mb-0.5">Doc No.</label>
                      <input
                        type="text"
                        value={docNo}
                        onChange={(e) => setDocNo(e.target.value)}
                        className="w-full px-2 py-1.5 border border-slate-300 rounded font-mono-num font-bold"
                      />
                    </div>
                  )}
                  <div>
                    <label className="block font-semibold text-slate-600 mb-0.5">Doc Date</label>
                    <input
                      type="text"
                      value={docDate}
                      onChange={(e) => setDocDate(e.target.value)}
                      className="w-full px-2 py-1.5 border border-slate-300 rounded font-mono-num"
                    />
                  </div>
                  {scopeMode !== 'ALL_SEPARATE' && (
                    <>
                      <div className="col-span-2">
                        <label className="block font-semibold text-slate-600 mb-0.5">
                          Bill To / Party Name
                        </label>
                        <input
                          type="text"
                          value={buyerName}
                          onChange={(e) => setBuyerName(e.target.value)}
                          className="w-full px-2 py-1.5 border border-slate-300 rounded font-medium"
                        />
                      </div>
                      <div>
                        <label className="block font-semibold text-slate-600 mb-0.5">
                          Buyer GSTIN
                        </label>
                        <input
                          type="text"
                          value={buyerGstin}
                          onChange={(e) => setBuyerGstin(e.target.value.toUpperCase())}
                          placeholder="Optional"
                          className="w-full px-2 py-1.5 border border-slate-300 rounded font-mono uppercase"
                        />
                      </div>
                      <div>
                        <label className="block font-semibold text-slate-600 mb-0.5">
                          E-Way Bill No
                        </label>
                        <input
                          type="text"
                          value={ewayBillNo}
                          onChange={(e) => setEwayBillNo(e.target.value)}
                          placeholder="12-digit EWB"
                          className="w-full px-2 py-1.5 border border-slate-300 rounded font-mono-num"
                        />
                      </div>
                      <div className="col-span-2">
                        <label className="block font-semibold text-slate-600 mb-0.5">
                          Buyer / Consignee Address
                        </label>
                        <input
                          type="text"
                          value={buyerAddress}
                          onChange={(e) => setBuyerAddress(e.target.value)}
                          placeholder="Delivery address / village / tehsil / district"
                          className="w-full px-2 py-1.5 border border-slate-300 rounded"
                        />
                      </div>
                    </>
                  )}
                  <div>
                    <label className="block font-semibold text-slate-600 mb-0.5">
                      LR / Gate Pass
                    </label>
                    <input
                      type="text"
                      value={lrGatePassNo}
                      onChange={(e) => setLrGatePassNo(e.target.value)}
                      className="w-full px-2 py-1.5 border border-slate-300 rounded font-mono-num"
                    />
                  </div>
                  {scopeMode !== 'ALL_SEPARATE' && (
                    <div>
                      <label className="block font-semibold text-slate-600 mb-0.5">
                        Freight / Extra (₹)
                      </label>
                      <input
                        type="number"
                        value={freightCharges}
                        onChange={(e) => setFreightCharges(Number(e.target.value) || 0)}
                        className="w-full px-2 py-1.5 border border-slate-300 rounded font-mono-num"
                      />
                    </div>
                  )}
                  <div className="col-span-2 flex items-end justify-between gap-2 pb-1">
                    {isChallan ? (
                      <label className="inline-flex items-center gap-1.5 font-medium text-slate-700 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={showAmountsOnChallan}
                          onChange={(e) => setShowAmountsOnChallan(e.target.checked)}
                        />
                        Show Rate &amp; Amount on Delivery Challan
                      </label>
                    ) : (
                      <span className="text-[11px] text-slate-500 flex items-center gap-1">
                        <FileText className="w-3.5 h-3.5 text-blue-700" />
                        Tax Invoice Mode Active
                      </span>
                    )}
                    <div className="flex flex-wrap items-center gap-1.5">
                      {fileRateBySku.size > 0 && (
                        <button
                          type="button"
                          onClick={handleReloadRatesFromOrderFile}
                          title="Reload unit rates from Open Quantity Pending Orders file Rate column"
                          className="inline-flex items-center gap-1 px-2 py-1.5 text-[11px] font-semibold text-blue-900 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded"
                        >
                          Open Qty Rates ({fileRateBySku.size})
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={handleSaveMasterRates}
                        className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[11px] font-semibold text-emerald-900 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded"
                      >
                        <Save className="w-3 h-3" />
                        Save Rates to Master
                      </button>
                    </div>
                  </div>
                </div>

                {/* Inline SKU Rate / HSN Editor Table */}
                <div className="overflow-x-auto border border-slate-200 rounded-md">
                  <table className="w-full text-left border-collapse text-[11px]">
                    <thead className="bg-slate-100 text-slate-700">
                      <tr>
                        <th className="px-2 py-1.5">SKU / Description</th>
                        <th className="px-2 py-1.5 w-20">HSN</th>
                        <th className="px-2 py-1.5 text-right w-16">Bags</th>
                        <th className="px-2 py-1.5 text-right w-16">MT</th>
                        <th className="px-2 py-1.5 w-24">Rate Per</th>
                        <th className="px-2 py-1.5 text-right w-24">Rate (₹)</th>
                        <th className="px-2 py-1.5 text-right w-16">Disc %</th>
                        <th className="px-2 py-1.5 text-right w-20">GST %</th>
                        <th className="px-2 py-1.5 text-right w-24">Line Total</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200 bg-white">
                      {editorItems.map((item) => {
                        const skuKey = normalizeSkuKey(item.materialCode);
                        const pricing = skuPricingMap[skuKey] || {
                          hsnCode: '2309',
                          rate: 0,
                          rateUnit: 'BAG',
                          discountPct: 0,
                          gstPct: 0,
                        };
                        return (
                          <tr key={item.materialCode}>
                            <td className="px-2 py-1 font-medium text-slate-900">
                              {item.description}{' '}
                              <span className="text-slate-400 font-mono-num">
                                [{item.materialCode}]
                              </span>
                              {pricing.fromOrderFile && (
                                <span className="ml-1.5 inline-block px-1.5 py-0.2 text-[9px] font-semibold bg-blue-50 text-blue-800 border border-blue-200 rounded">
                                  File Rate
                                </span>
                              )}
                            </td>
                            <td className="px-1.5 py-1">
                              <input
                                type="text"
                                value={pricing.hsnCode}
                                onChange={(e) =>
                                  updateSkuField(skuKey, { hsnCode: e.target.value })
                                }
                                className="w-full px-1.5 py-0.5 border border-slate-300 rounded font-mono-num"
                              />
                            </td>
                            <td className="px-2 py-1 text-right font-mono-num font-bold">
                              {item.bags}
                            </td>
                            <td className="px-2 py-1 text-right font-mono-num">
                              {item.mt.toFixed(2)}
                            </td>
                            <td className="px-1.5 py-1">
                              <select
                                value={pricing.rateUnit}
                                onChange={(e) =>
                                  updateSkuField(skuKey, {
                                    rateUnit: e.target.value === 'MT' ? 'MT' : 'BAG',
                                  })
                                }
                                className="w-full px-1 py-0.5 border border-slate-300 rounded bg-white"
                              >
                                <option value="BAG">₹ / Bag</option>
                                <option value="MT">₹ / MT</option>
                              </select>
                            </td>
                            <td className="px-1.5 py-1">
                              <input
                                type="number"
                                min={0}
                                step="0.01"
                                value={pricing.rate}
                                onChange={(e) =>
                                  updateSkuField(skuKey, {
                                    rate: Math.max(0, Number(e.target.value) || 0),
                                  })
                                }
                                className="w-full px-1.5 py-0.5 border border-slate-300 rounded text-right font-mono-num"
                              />
                            </td>
                            <td className="px-1.5 py-1">
                              <input
                                type="number"
                                min={0}
                                max={100}
                                step="0.5"
                                value={pricing.discountPct}
                                onChange={(e) =>
                                  updateSkuField(skuKey, {
                                    discountPct: Math.max(
                                      0,
                                      Math.min(100, Number(e.target.value) || 0)
                                    ),
                                  })
                                }
                                className="w-full px-1.5 py-0.5 border border-slate-300 rounded text-right font-mono-num"
                              />
                            </td>
                            <td className="px-1.5 py-1">
                              <select
                                value={pricing.gstPct}
                                disabled={taxSupplyType === 'EXEMPT'}
                                onChange={(e) =>
                                  updateSkuField(skuKey, {
                                    gstPct: Number(e.target.value) || 0,
                                  })
                                }
                                className="w-full px-1 py-0.5 border border-slate-300 rounded bg-white disabled:bg-slate-100"
                              >
                                <option value={0}>0%</option>
                                <option value={5}>5%</option>
                                <option value={12}>12%</option>
                                <option value={18}>18%</option>
                              </select>
                            </td>
                            <td className="px-2 py-1 text-right font-mono-num font-bold text-slate-900">
                              ₹{fmtInr(item.lineTotal)}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>

                <div>
                  <label className="block font-semibold text-slate-600 mb-0.5">
                    Terms / Declaration Notes
                  </label>
                  <input
                    type="text"
                    value={notes}
                    onChange={(e) => setNotes(e.target.value)}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded"
                  />
                </div>
              </div>

              {/* PRINTABLE A4 DOCUMENT SHEET(S) */}
              {renderedDocuments.map((docPayload, docIdx) => (
                <div
                  key={`${docPayload.docNo}_${docIdx}`}
                  className={`print-demand-page-break bg-white mx-auto w-full max-w-[205mm] border-2 ${
                    bwPrint ? 'border-black text-black' : 'border-slate-900 text-slate-900'
                  } p-5 space-y-3 text-xs shadow-sm print:shadow-none print:max-w-none print:border-black`}
                >
                  {/* Document Top Banner */}
                  <div
                    className={`flex flex-wrap items-start justify-between gap-4 border-b-2 pb-3 ${
                      bwPrint ? 'border-black' : 'border-slate-900'
                    }`}
                  >
                    <div className="space-y-0.5 max-w-md">
                      <div className="text-base font-extrabold tracking-tight uppercase">
                        {sellerName}
                      </div>
                      {branding.tagline.trim() && (
                        <div className="text-[11px] font-medium text-slate-600 print:text-black">
                          {branding.tagline}
                        </div>
                      )}
                      {branding.address.trim() && (
                        <div className="text-[11px] text-slate-700 print:text-black whitespace-pre-line">
                          {branding.address}
                        </div>
                      )}
                      <div className="text-[11px] font-mono-num text-slate-700 print:text-black flex flex-wrap gap-x-3">
                        {branding.gstin.trim() && (
                          <span>
                            GSTIN: <strong>{branding.gstin}</strong>
                          </span>
                        )}
                        {branding.phone.trim() && <span>Ph: {branding.phone}</span>}
                        {branding.email.trim() && <span>Email: {branding.email}</span>}
                      </div>
                    </div>

                    <div className="text-right space-y-1">
                      <div
                        className={`inline-block px-3 py-1 text-xs font-extrabold uppercase tracking-wider ${
                          bwPrint
                            ? 'border-2 border-black text-black bg-white'
                            : 'bg-slate-900 text-white'
                        }`}
                      >
                        {isChallan
                          ? 'DELIVERY CHALLAN'
                          : taxSupplyType === 'EXEMPT'
                          ? 'BILLING INVOICE'
                          : 'TAX INVOICE'}
                      </div>
                      <div className="font-mono-num text-xs">
                        Doc No: <strong>{docPayload.docNo}</strong>
                      </div>
                      <div className="font-mono-num text-[11px]">
                        Date: <strong>{docPayload.docDate}</strong>
                      </div>
                      <div className="text-[10px] text-slate-500 print:text-black">
                        {isChallan ? 'Rule 55 Supply / Gate Copy' : 'Original for Recipient'}
                      </div>
                    </div>
                  </div>

                  {/* Buyer + Transport Boxes */}
                  <div className="grid grid-cols-1 sm:grid-cols-2 print:grid-cols-2 border border-slate-400">
                    <div className="p-2.5 border-b sm:border-b-0 sm:border-r print:border-b-0 print:border-r border-slate-400 space-y-1">
                      <div className="text-[10px] font-bold uppercase tracking-wider text-slate-500 print:text-black">
                        Bill To / Consignee
                      </div>
                      <div className="text-sm font-bold">{docPayload.buyerName}</div>
                      {docPayload.buyerCode && (
                        <div className="text-[11px] font-mono-num">
                          Party Code: {docPayload.buyerCode}
                        </div>
                      )}
                      {docPayload.buyerAddress && (
                        <div className="text-[11px]">{docPayload.buyerAddress}</div>
                      )}
                      <div className="text-[11px] font-mono-num flex flex-wrap gap-x-3">
                        {docPayload.buyerGstin && (
                          <span>
                            GSTIN: <strong>{docPayload.buyerGstin}</strong>
                          </span>
                        )}
                        {docPayload.placeOfSupply && (
                          <span>Place of Supply: {docPayload.placeOfSupply}</span>
                        )}
                      </div>
                    </div>

                    <div className="p-2.5 space-y-1 text-[11px] font-mono-num">
                      <div className="text-[10px] font-sans font-bold uppercase tracking-wider text-slate-500 print:text-black">
                        Dispatch &amp; Transport Info
                      </div>
                      <div className="flex justify-between gap-2">
                        <span>Vehicle No:</span>
                        <strong>
                          {docPayload.vehicleNo} ({docPayload.colorCode})
                        </strong>
                      </div>
                      <div className="flex justify-between gap-2">
                        <span>Demand / Route:</span>
                        <span>
                          <strong>{docPayload.demandId}</strong> · {docPayload.route || 'ALL'}
                        </span>
                      </div>
                      <div className="flex justify-between gap-2">
                        <span>SAP OBD / SO:</span>
                        <span>
                          <strong>{docPayload.sapObdNo || 'PENDING'}</strong>
                          {docPayload.salesOrderRef ? ` · ${docPayload.salesOrderRef}` : ''}
                        </span>
                      </div>
                      <div className="flex justify-between gap-2">
                        <span>LR / E-Way Bill:</span>
                        <span>
                          {docPayload.lrGatePassNo || '—'} / {docPayload.ewayBillNo || '—'}
                        </span>
                      </div>
                      {docPayload.transporterName && (
                        <div className="flex justify-between gap-2">
                          <span>Transporter:</span>
                          <span>{docPayload.transporterName}</span>
                        </div>
                      )}
                    </div>
                  </div>

                  {/* Printable Items Table */}
                  <table className="w-full border-collapse text-[11px] border border-slate-500">
                    <thead>
                      <tr
                        className={
                          bwPrint
                            ? 'bg-slate-100 text-black border-b-2 border-black'
                            : 'bg-slate-900 text-white'
                        }
                      >
                        <th className="px-2 py-1.5 border border-slate-400 text-center w-8">#</th>
                        <th className="px-2 py-1.5 border border-slate-400 text-left">
                          Material / SKU Description
                        </th>
                        <th className="px-2 py-1.5 border border-slate-400 text-center w-16">
                          HSN
                        </th>
                        <th className="px-2 py-1.5 border border-slate-400 text-right w-16">
                          Bags
                        </th>
                        <th className="px-2 py-1.5 border border-slate-400 text-right w-20">
                          Wt (MT)
                        </th>
                        {showRatesInPreview && (
                          <>
                            <th className="px-2 py-1.5 border border-slate-400 text-right w-24">
                              Rate (₹)
                            </th>
                            {taxSupplyType !== 'EXEMPT' && (
                              <>
                                <th className="px-2 py-1.5 border border-slate-400 text-right w-20">
                                  Taxable
                                </th>
                                <th className="px-2 py-1.5 border border-slate-400 text-right w-14">
                                  GST%
                                </th>
                              </>
                            )}
                            <th className="px-2 py-1.5 border border-slate-400 text-right w-24">
                              Amount (₹)
                            </th>
                          </>
                        )}
                      </tr>
                    </thead>
                    <tbody>
                      {docPayload.items.map((item) => (
                        <tr key={item.materialCode} className="border-b border-slate-300">
                          <td className="px-2 py-1.5 border border-slate-300 text-center font-mono-num">
                            {item.sno}
                          </td>
                          <td className="px-2 py-1.5 border border-slate-300 font-medium">
                            {item.description}{' '}
                            <span className="text-[10px] text-slate-500 font-mono-num">
                              [{item.materialCode}]
                            </span>
                          </td>
                          <td className="px-2 py-1.5 border border-slate-300 text-center font-mono-num">
                            {item.hsnCode}
                          </td>
                          <td className="px-2 py-1.5 border border-slate-300 text-right font-mono-num font-bold">
                            {item.bags}
                          </td>
                          <td className="px-2 py-1.5 border border-slate-300 text-right font-mono-num">
                            {item.mt.toFixed(2)}
                          </td>
                          {showRatesInPreview && (
                            <>
                              <td className="px-2 py-1.5 border border-slate-300 text-right font-mono-num">
                                {fmtInr(item.rate)}/{item.rateUnit === 'MT' ? 'MT' : 'B'}
                              </td>
                              {taxSupplyType !== 'EXEMPT' && (
                                <>
                                  <td className="px-2 py-1.5 border border-slate-300 text-right font-mono-num">
                                    {fmtInr(item.taxableValue)}
                                  </td>
                                  <td className="px-2 py-1.5 border border-slate-300 text-right font-mono-num">
                                    {item.gstPct}%
                                  </td>
                                </>
                              )}
                              <td className="px-2 py-1.5 border border-slate-300 text-right font-mono-num font-bold">
                                {fmtInr(item.lineTotal)}
                              </td>
                            </>
                          )}
                        </tr>
                      ))}
                      <tr className="bg-slate-100 font-bold">
                        <td colSpan={3} className="px-2 py-1.5 border border-slate-400 text-right">
                          TOTAL QUANTITY &amp; WEIGHT
                        </td>
                        <td className="px-2 py-1.5 border border-slate-400 text-right font-mono-num">
                          {docPayload.totalBags}
                        </td>
                        <td className="px-2 py-1.5 border border-slate-400 text-right font-mono-num">
                          {docPayload.totalMt.toFixed(2)} MT
                        </td>
                        {showRatesInPreview && (
                          <>
                            <td className="px-2 py-1.5 border border-slate-400" />
                            {taxSupplyType !== 'EXEMPT' && (
                              <>
                                <td className="px-2 py-1.5 border border-slate-400 text-right font-mono-num">
                                  {fmtInr(docPayload.totalTaxable)}
                                </td>
                                <td className="px-2 py-1.5 border border-slate-400" />
                              </>
                            )}
                            <td className="px-2 py-1.5 border border-slate-400 text-right font-mono-num">
                              {fmtInr(
                                docPayload.totalTaxable +
                                  docPayload.totalCgst +
                                  docPayload.totalSgst +
                                  docPayload.totalIgst
                              )}
                            </td>
                          </>
                        )}
                      </tr>
                    </tbody>
                  </table>

                  {/* Financial Totals & Words */}
                  {showRatesInPreview && (
                    <div className="grid grid-cols-1 sm:grid-cols-12 print:grid-cols-12 border border-slate-400">
                      <div className="sm:col-span-7 print:col-span-7 p-2.5 border-b sm:border-b-0 sm:border-r print:border-b-0 print:border-r border-slate-400 space-y-1.5">
                        <div>
                          <div className="text-[10px] font-bold uppercase text-slate-500 print:text-black">
                            Amount Chargeable (In Words)
                          </div>
                          <div className="text-xs font-bold">
                            {numberToIndianRupeesWords(docPayload.grandTotal)}
                          </div>
                        </div>
                        {(branding.bankName.trim() ||
                          branding.bankAccountNo.trim() ||
                          branding.upiId.trim()) && (
                          <div className="text-[11px] font-mono-num text-slate-700 print:text-black pt-1 border-t border-slate-200">
                            {branding.bankName && <span>Bank: {branding.bankName} · </span>}
                            {branding.bankAccountNo && (
                              <span>A/c: {branding.bankAccountNo} · </span>
                            )}
                            {branding.bankIfsc && <span>IFSC: {branding.bankIfsc} · </span>}
                            {branding.upiId && <span>UPI: {branding.upiId}</span>}
                          </div>
                        )}
                      </div>

                      <div className="sm:col-span-5 print:col-span-5 p-2.5 space-y-1 text-[11px] font-mono-num">
                        <div className="flex justify-between">
                          <span>Taxable Amount:</span>
                          <span>₹{fmtInr(docPayload.totalTaxable)}</span>
                        </div>
                        {taxSupplyType === 'INTRA_CGST_SGST' && (
                          <>
                            <div className="flex justify-between">
                              <span>CGST Total:</span>
                              <span>₹{fmtInr(docPayload.totalCgst)}</span>
                            </div>
                            <div className="flex justify-between">
                              <span>SGST Total:</span>
                              <span>₹{fmtInr(docPayload.totalSgst)}</span>
                            </div>
                          </>
                        )}
                        {taxSupplyType === 'INTER_IGST' && (
                          <div className="flex justify-between">
                            <span>IGST Total:</span>
                            <span>₹{fmtInr(docPayload.totalIgst)}</span>
                          </div>
                        )}
                        {docPayload.freightCharges !== 0 && (
                          <div className="flex justify-between">
                            <span>Freight / Loading:</span>
                            <span>₹{fmtInr(docPayload.freightCharges)}</span>
                          </div>
                        )}
                        {docPayload.roundOff !== 0 && (
                          <div className="flex justify-between">
                            <span>Round Off:</span>
                            <span>₹{fmtInr(docPayload.roundOff)}</span>
                          </div>
                        )}
                        <div className="flex justify-between pt-1 border-t border-slate-400 text-sm font-extrabold">
                          <span>GRAND TOTAL:</span>
                          <span>₹{fmtInr(docPayload.grandTotal)}</span>
                        </div>
                      </div>
                    </div>
                  )}

                  {/* Signatory & Digital Stamp Block */}
                  <div className="grid grid-cols-1 sm:grid-cols-12 print:grid-cols-12 border border-slate-400 min-h-[115px]">
                    <div className="sm:col-span-7 print:col-span-7 p-2.5 border-b sm:border-b-0 sm:border-r print:border-b-0 print:border-r border-slate-400 flex flex-col justify-between">
                      <div>
                        <div className="text-[10px] font-bold uppercase text-slate-500 print:text-black">
                          Declaration / Terms
                        </div>
                        <p className="text-[11px] text-slate-700 print:text-black mt-0.5">
                          {docPayload.notes}
                        </p>
                      </div>
                      <div className="text-[11px] pt-6">
                        Receiver / Driver Signature: ______________________________
                      </div>
                    </div>

                    <div className="sm:col-span-5 print:col-span-5 p-2.5 flex flex-col justify-between items-end text-right">
                      <div className="text-[11px] font-bold">For {sellerName}</div>
                      <div className="flex items-center justify-end gap-2 my-1">
                        {allowStampHere && branding.stampDataUrl && (
                          <img
                            src={branding.stampDataUrl}
                            alt="Company Digital Stamp"
                            className="h-20 w-auto object-contain"
                          />
                        )}
                        {allowStampHere && branding.signatureDataUrl && (
                          <img
                            src={branding.signatureDataUrl}
                            alt="Authorized Signature"
                            className="h-12 max-w-[130px] object-contain"
                          />
                        )}
                      </div>
                      <div className="text-[11px]">
                        {branding.signatoryName.trim() ? (
                          <>
                            <strong>{branding.signatoryName.trim()}</strong> ·{' '}
                            {branding.signatoryDesignation || 'Authorized Signatory'}
                          </>
                        ) : (
                          branding.signatoryDesignation || 'Authorized Signatory'
                        )}
                      </div>
                    </div>
                  </div>
                </div>
              ))}
            </>
          )}
        </div>
      </div>
    </div>
  );

  return typeof document !== 'undefined' ? createPortal(modalContent, document.body) : modalContent;
};
