import { DemandPrintSettings, loadDemandPrintSettings } from './demandPrintSettings';

const DYNAMIC_PAGE_STYLE_ID = 'gd-dynamic-page-rule';

export function applyDynamicPrintPageRule(settings: DemandPrintSettings): {
  marginMm: number;
  targetW: number;
  targetH: number;
  effectiveTargetH: number;
} {
  const marginMm =
    settings.marginPreset === 'narrow' ? 4 : settings.marginPreset === 'wide' ? 12 : 8;

  if (typeof document !== 'undefined') {
    let dynStyle = document.getElementById(DYNAMIC_PAGE_STYLE_ID) as HTMLStyleElement | null;
    if (!dynStyle) {
      dynStyle = document.createElement('style');
      dynStyle.id = DYNAMIC_PAGE_STYLE_ID;
      document.head.appendChild(dynStyle);
    }
    dynStyle.textContent = `@media print { @page { size: A4 ${settings.orientation}; margin: ${marginMm}mm; } }`;
  }

  const pageWMm = (settings.orientation === 'portrait' ? 210 : 297) - marginMm * 2;
  const pageHMm = (settings.orientation === 'portrait' ? 297 : 210) - marginMm * 2;
  const targetW = Math.round(pageWMm * 3.7795 - 10);
  const targetH = Math.round(pageHMm * 3.7795 - 12);
  const isHalfPage = settings.pageFitMode === 'half_page';
  const effectiveTargetH = isHalfPage ? Math.round(targetH * 0.482) : targetH;

  return { marginMm, targetW, targetH, effectiveTargetH };
}

export function resetPrintableElementVars(wrapper: HTMLElement): void {
  wrapper.classList.remove(
    'gd-measuring-print',
    'gd-print-unwrap',
    'gd-print-wrap-mode',
    'gd-print-zoom-host'
  );
  wrapper.style.removeProperty('--print-fit-scale');
  wrapper.style.removeProperty('--print-sheet-w');
  wrapper.style.removeProperty('--print-measure-w');
  wrapper.style.removeProperty('--print-row-pad-y');
  wrapper.style.removeProperty('--print-line-h');
  wrapper.style.removeProperty('--print-meta-pad-y');
  wrapper.style.removeProperty('--print-meta-pt');
  wrapper.style.removeProperty('--print-font-pt');
  wrapper.style.removeProperty('--print-sku-hdr-pt');
  wrapper.style.removeProperty('--print-party-w');
  wrapper.style.removeProperty('--print-party-max');
  wrapper.style.removeProperty('--print-sku-col-w');
  wrapper.style.removeProperty('--print-sku-max-w');
  wrapper.style.removeProperty('--print-remark-w');
  wrapper.style.removeProperty('--print-remark-max');
}

function measureFlexibleNeeds(wrapper: HTMLElement): {
  fixedSum: number;
  partyDesired: number;
  skuCount: number;
  skuDesired: number;
  remarkDesired: number;
} {
  const table = wrapper.querySelector('table');
  if (!table) {
    return { fixedSum: 0, partyDesired: 220, skuCount: 1, skuDesired: 90, remarkDesired: 0 };
  }

  const headerRow2 = table.querySelector('thead tr:nth-child(2)') || table.querySelector('thead tr');
  if (!headerRow2) {
    return { fixedSum: 0, partyDesired: 220, skuCount: 1, skuDesired: 90, remarkDesired: 0 };
  }

  let fixedSum = 0;
  let partyDesired = 140;
  let skuCount = 0;
  let skuDesired = 70;
  let remarkDesired = 0;

  const ths = Array.from(headerRow2.children) as HTMLElement[];
  for (const th of ths) {
    const cs = window.getComputedStyle(th);
    if (cs.display === 'none') continue;
    const rectW = Math.ceil(th.getBoundingClientRect().width || th.scrollWidth || 0);
    if (th.classList.contains('gd-col-party')) {
      partyDesired = Math.max(120, rectW);
    } else if (th.classList.contains('gd-col-sku-desc') || th.classList.contains('gd-col-sku-code')) {
      skuCount += 1;
      if (rectW > skuDesired) skuDesired = rectW;
    } else if (th.classList.contains('gd-col-remark')) {
      remarkDesired = Math.max(70, rectW);
    } else {
      fixedSum += rectW;
    }
  }

  // Also check Material Code row width for SKU desired
  const matRow = table.querySelector('thead tr:first-child');
  if (matRow) {
    const skuCodeThs = Array.from(matRow.querySelectorAll('.gd-col-sku-code')) as HTMLElement[];
    for (const sc of skuCodeThs) {
      if (window.getComputedStyle(sc).display === 'none') continue;
      const rw = Math.ceil(sc.getBoundingClientRect().width || sc.scrollWidth || 0);
      if (rw > skuDesired) skuDesired = rw;
    }
  }

  return {
    fixedSum,
    partyDesired,
    skuCount: Math.max(0, skuCount),
    skuDesired,
    remarkDesired,
  };
}

/**
 * Fits a single demand sheet (`print-a4-single-page` or `gd-demand-matrix-print`) onto print layout:
 * 1. Checks unwrapped table width vs available layout width (compensating for vertical single-page scale!).
 * 2. Keeps columns UNWRAPPED (spanning 100% page width) whenever horizontal space exists — zero premature wrapping!
 * 3. Only enables proportional wrapping on Party / SKU / Remark when horizontal content genuinely exceeds available width.
 * 4. Guarantees 1-page vertical + horizontal fit when `forceFitOnePage` is true.
 */
export function fitDemandSheetForPrint(
  wrapper: HTMLElement,
  settings: DemandPrintSettings,
  options: { forceFitOnePage?: boolean } = {}
): number {
  const forceFitOnePage =
    options.forceFitOnePage ?? wrapper.classList.contains('print-a4-single-page');
  const isHalfPage = settings.pageFitMode === 'half_page' && forceFitOnePage;
  const isFullFit = (settings.pageFitMode === 'full' || !forceFitOnePage) && forceFitOnePage;

  const { targetW, effectiveTargetH } = applyDynamicPrintPageRule(settings);
  resetPrintableElementVars(wrapper);

  let activeFontPt = settings.fontSizePt;
  let activePadY = settings.rowPaddingPx;
  let activeLineH = 1.22;
  let activeMetaPadY = 5;
  let activeMetaPt = 9.0;

  if (isHalfPage) {
    activeFontPt = Math.min(settings.fontSizePt, 8.8);
    activePadY = Math.min(settings.rowPaddingPx, 2);
    activeLineH = 1.12;
    activeMetaPadY = 3;
    activeMetaPt = 8.0;
  }

  const applyBaseVars = (sheetWidthPx: number) => {
    wrapper.style.setProperty('--print-measure-w', `${sheetWidthPx}px`);
    wrapper.style.setProperty('--print-sheet-w', `${sheetWidthPx}px`);
    wrapper.style.setProperty('--print-font-pt', `${activeFontPt}pt`);
    wrapper.style.setProperty(
      '--print-sku-hdr-pt',
      `${Math.max(6.4, activeFontPt - 1.1).toFixed(1)}pt`
    );
    wrapper.style.setProperty('--print-row-pad-y', `${activePadY}px`);
    wrapper.style.setProperty('--print-line-h', String(activeLineH));
    wrapper.style.setProperty('--print-meta-pad-y', `${activeMetaPadY}px`);
    wrapper.style.setProperty('--print-meta-pt', `${activeMetaPt}pt`);
  };

  const applyWrapWidths = (
    budgetW: number,
    needs: ReturnType<typeof measureFlexibleNeeds>
  ) => {
    wrapper.classList.remove('gd-print-unwrap');
    wrapper.classList.add('gd-print-wrap-mode');

    const skuCount = Math.max(1, needs.skuCount);
    const flexAvail = Math.max(220, budgetW - needs.fixedSum);
    const remW =
      needs.remarkDesired > 0
        ? Math.round(Math.max(72, Math.min(needs.remarkDesired, flexAvail * 0.13)))
        : 0;
    const partyAndSkuBudget = Math.max(180, flexAvail - remW);
    const skuTotalDesired = needs.skuDesired * skuCount;

    let partyW: number;
    let skuColW: number;
    if (needs.skuCount === 0) {
      partyW = partyAndSkuBudget;
      skuColW = 0;
    } else if (skuTotalDesired + Math.min(needs.partyDesired, 180) <= partyAndSkuBudget) {
      // SKUs fit cleanly -> give SKUs needed width and give Party + remaining spare cleanly
      const leftoverForParty = partyAndSkuBudget - skuTotalDesired;
      if (leftoverForParty <= needs.partyDesired) {
        skuColW = Math.floor(needs.skuDesired);
        partyW = Math.floor(leftoverForParty);
      } else {
        const extra = leftoverForParty - needs.partyDesired;
        partyW = Math.floor(needs.partyDesired + extra * 0.45);
        skuColW = Math.floor(needs.skuDesired + (extra * 0.55) / skuCount);
      }
    } else {
      // Both Party and SKUs share proportionally so neither leaves space unused while the other wraps!
      const partyWeight = Math.max(130, Math.min(needs.partyDesired, partyAndSkuBudget * 0.36));
      const skuWeight = Math.max(skuCount * 58, skuTotalDesired);
      const rawPartyW = partyAndSkuBudget * (partyWeight / (partyWeight + skuWeight));
      partyW = Math.max(115, Math.min(partyAndSkuBudget - skuCount * 52, Math.round(rawPartyW)));
      skuColW = Math.max(52, Math.floor((partyAndSkuBudget - partyW) / skuCount));
    }

    wrapper.style.setProperty('--print-party-w', `${partyW}px`);
    wrapper.style.setProperty('--print-party-max', `${partyW}px`);
    if (skuColW > 0) {
      wrapper.style.setProperty('--print-sku-col-w', `${skuColW}px`);
      wrapper.style.setProperty('--print-sku-max-w', `${Math.max(skuColW + 8, skuColW)}px`);
    } else {
      wrapper.style.removeProperty('--print-sku-col-w');
      wrapper.style.removeProperty('--print-sku-max-w');
    }
    if (remW > 0) {
      wrapper.style.setProperty('--print-remark-w', `${remW}px`);
      wrapper.style.setProperty('--print-remark-max', `${remW + 16}px`);
    } else {
      wrapper.style.removeProperty('--print-remark-w');
      wrapper.style.removeProperty('--print-remark-max');
    }
  };

  const applyUnwrapWidths = () => {
    wrapper.classList.remove('gd-print-wrap-mode');
    wrapper.classList.add('gd-print-unwrap');
    wrapper.style.setProperty('--print-party-w', 'auto');
    wrapper.style.setProperty('--print-party-max', 'none');
    wrapper.style.setProperty('--print-sku-col-w', 'auto');
    wrapper.style.setProperty('--print-sku-max-w', 'none');
    wrapper.style.setProperty('--print-remark-w', 'auto');
    wrapper.style.setProperty('--print-remark-max', 'none');
  };

  const measureBox = () => {
    const table = wrapper.querySelector('table');
    const w = Math.max(wrapper.scrollWidth, table ? table.scrollWidth : 0);
    const h = wrapper.scrollHeight;
    return { w, h };
  };

  wrapper.classList.add('gd-measuring-print');

  try {
    // Pass 1: Measure pure UNWRAPPED natural dimensions
    applyUnwrapWidths();
    applyBaseVars(targetW);
    const unwrappedNeeds = measureFlexibleNeeds(wrapper);
    let dims = measureBox();

    if (settings.pageFitMode === 'custom_scale' && forceFitOnePage) {
      const fitScale = Math.max(0.35, Math.min(1.2, settings.customScalePct / 100));
      const budgetW = Math.round(targetW / Math.min(1, fitScale));
      if (dims.w <= budgetW) {
        applyUnwrapWidths();
        wrapper.style.setProperty('--print-sheet-w', '100%');
      } else {
        applyWrapWidths(targetW, unwrappedNeeds);
        wrapper.style.setProperty('--print-sheet-w', '100%');
      }
      wrapper.style.setProperty('--print-fit-scale', fitScale.toFixed(3));
      return Math.round(fitScale * 100);
    }

    // Check if natural unwrapped table needs vertical tightening first (Full / Half-Page)
    if (forceFitOnePage && (isHalfPage || isFullFit) && dims.h > effectiveTargetH) {
      activePadY = Math.min(activePadY, 1);
      activeLineH = 1.08;
      activeMetaPadY = 2;
      activeMetaPt = 7.4;
      activeFontPt = Math.max(6.8, Number((activeFontPt - 1.1).toFixed(1)));
      applyBaseVars(targetW);
      dims = measureBox();
    }

    // If non-single-page sheet (like All Merged), fit cleanly horizontally without shrinking vertically
    if (!forceFitOnePage) {
      wrapper.classList.add('gd-print-zoom-host');
      if (dims.w <= targetW) {
        applyUnwrapWidths();
        wrapper.style.setProperty('--print-sheet-w', '100%');
        wrapper.style.setProperty('--print-fit-scale', '1');
        return 100;
      }
      // If slightly wider than A4 width (<= 1.24x), keep single-line clarity by gently scaling horizontally
      if (dims.w <= targetW * 1.24) {
        const sx = Math.max(0.76, (targetW / Math.max(dims.w, 1)) * 0.99);
        const compW = Math.round((targetW * 0.992) / sx);
        applyUnwrapWidths();
        wrapper.style.setProperty('--print-sheet-w', `${Math.max(dims.w, compW)}px`);
        wrapper.style.setProperty('--print-fit-scale', sx.toFixed(3));
        return Math.round(sx * 100);
      }
      // Wide table: proportionally wrap within A4 width so all columns fit cleanly edge-to-edge
      applyWrapWidths(targetW, unwrappedNeeds);
      applyBaseVars(targetW);
      dims = measureBox();
      const sx = dims.w <= targetW ? 1 : Math.max(0.45, (targetW / Math.max(dims.w, 1)) * 0.99);
      if (sx < 0.995) {
        wrapper.style.setProperty('--print-sheet-w', `${Math.max(targetW, dims.w)}px`);
      } else {
        wrapper.style.setProperty('--print-sheet-w', '100%');
      }
      wrapper.style.setProperty('--print-fit-scale', sx.toFixed(3));
      return Math.round(sx * 100);
    }

    // Single-page solver (`full` 100% or `half_page` 50%):
    // First see what scaleY demands vertically. Notice that when vertical height shrinks scaleY (e.g. Half-Page 0.55),
    // the compensated sheet width `targetW / scaleY` widens horizontally to `~1900px`!
    // If unwrapped table fits inside that compensated horizontal width without excessive zoom-out, KEEP IT UNWRAPPED!
    const rawScaleY =
      dims.h <= effectiveTargetH ? 1 : (effectiveTargetH / Math.max(dims.h, 1)) * 0.975;
    const rawScaleX = dims.w <= targetW ? 1 : (targetW / Math.max(dims.w, 1)) * 0.988;
    const unwrappedScale = Math.max(0.28, Math.min(1, rawScaleX, rawScaleY));
    const maxReadableHorizontalW = Math.min(
      Math.round(targetW * 2.4),
      Math.round((targetW * 0.992) / Math.max(0.48, rawScaleY))
    );

    const canStayUnwrapped =
      dims.w <= targetW ||
      (dims.w <= maxReadableHorizontalW && rawScaleX >= rawScaleY * 0.88);

    if (canStayUnwrapped) {
      applyUnwrapWidths();
      if (unwrappedScale < 0.995) {
        const compW = Math.max(
          targetW,
          dims.w,
          Math.min(Math.round((targetW * 0.992) / unwrappedScale), Math.round(targetW * 2.5))
        );
        applyBaseVars(compW);
        dims = measureBox();
        const finalScaleX = (targetW / Math.max(dims.w, compW, 1)) * 0.99;
        const finalScaleY =
          dims.h <= effectiveTargetH ? 1 : (effectiveTargetH / Math.max(dims.h, 1)) * 0.975;
        const finalScale = Math.max(0.28, Math.min(1, finalScaleX, finalScaleY));
        const finalSheetW = Math.max(
          targetW,
          dims.w,
          Math.min(Math.round((targetW * 0.992) / finalScale), Math.round(targetW * 2.5))
        );
        wrapper.style.setProperty('--print-sheet-w', `${finalSheetW}px`);
        wrapper.style.setProperty('--print-fit-scale', finalScale.toFixed(3));
        return Math.round(finalScale * 100);
      } else {
        wrapper.style.setProperty('--print-sheet-w', '100%');
        wrapper.style.setProperty('--print-fit-scale', '1');
        return 100;
      }
    }

    // Horizontal content is genuinely wider than compensated sheet width -> enable smart proportional wrapping!
    const targetBudgetForWrap = Math.max(targetW, maxReadableHorizontalW);
    applyWrapWidths(targetBudgetForWrap, unwrappedNeeds);
    applyBaseVars(targetBudgetForWrap);
    dims = measureBox();

    let scaleX = dims.w <= targetW ? 1 : (targetW / Math.max(dims.w, 1)) * 0.988;
    let scaleY =
      dims.h <= effectiveTargetH ? 1 : (effectiveTargetH / Math.max(dims.h, 1)) * 0.975;
    let fitScale = Math.max(0.28, Math.min(1, scaleX, scaleY));

    if (fitScale < 0.995) {
      for (let pass = 0; pass < 2; pass++) {
        const desiredCompW = Math.min(
          Math.round((targetW * 0.992) / fitScale),
          Math.round(targetW * 2.5)
        );
        const layoutW = Math.max(targetW, desiredCompW);
        applyWrapWidths(layoutW, unwrappedNeeds);
        applyBaseVars(layoutW);
        dims = measureBox();
        scaleX = (targetW / Math.max(dims.w, layoutW, 1)) * 0.99;
        scaleY =
          dims.h <= effectiveTargetH ? 1 : (effectiveTargetH / Math.max(dims.h, 1)) * 0.975;
        fitScale = Math.max(0.28, Math.min(1, scaleX, scaleY));
      }
      const finalLayoutW = Math.max(
        targetW,
        dims.w,
        Math.min(Math.round((targetW * 0.992) / fitScale), Math.round(targetW * 2.5))
      );
      wrapper.style.setProperty('--print-sheet-w', `${finalLayoutW}px`);
    } else {
      wrapper.style.setProperty('--print-sheet-w', '100%');
    }

    wrapper.style.setProperty('--print-fit-scale', fitScale.toFixed(3));
    return Math.round(fitScale * 100);
  } finally {
    wrapper.classList.remove('gd-measuring-print');
  }
}

export function fitRowWiseSheetForPrint(
  wrapper: HTMLElement,
  settings: DemandPrintSettings
): void {
  const { targetW } = applyDynamicPrintPageRule(settings);
  resetPrintableElementVars(wrapper);
  wrapper.classList.add('gd-measuring-print');
  try {
    applyUnwrapWidthsBasic(wrapper);
    wrapper.style.setProperty('--print-sheet-w', 'auto');
    const table = wrapper.querySelector('table');
    const unwrappedW = Math.max(wrapper.scrollWidth, table ? table.scrollWidth : 0);
    if (unwrappedW <= targetW) {
      wrapper.style.setProperty('--print-sheet-w', '100%');
      wrapper.style.setProperty('--print-fit-scale', '1');
      return;
    }
    // Scale down wide 19-column Row-Wise sheet smoothly to fit A4 Landscape edge-to-edge without cutoff
    if (unwrappedW <= targetW * 1.65) {
      const scale = Math.max(0.56, (targetW / unwrappedW) * 0.99);
      const compW = Math.max(unwrappedW, Math.round((targetW * 0.992) / scale));
      wrapper.style.setProperty('--print-sheet-w', `${compW}px`);
      wrapper.style.setProperty('--print-fit-scale', scale.toFixed(3));
      return;
    }
    // Ultra-wide content: allow Party & Product Description wrapping within 1.4x A4 width then scale
    wrapper.classList.remove('gd-print-unwrap');
    wrapper.classList.add('gd-print-wrap-mode');
    const layoutW = Math.round(targetW * 1.42);
    wrapper.style.setProperty('--print-party-w', '210px');
    wrapper.style.setProperty('--print-party-max', '230px');
    wrapper.style.setProperty('--print-sku-col-w', '195px');
    wrapper.style.setProperty('--print-sku-max-w', '220px');
    wrapper.style.setProperty('--print-sheet-w', `${layoutW}px`);
    const postW = Math.max(layoutW, wrapper.scrollWidth, table ? table.scrollWidth : 0);
    const finalScale = Math.max(0.42, (targetW / postW) * 0.99);
    wrapper.style.setProperty('--print-sheet-w', `${postW}px`);
    wrapper.style.setProperty('--print-fit-scale', finalScale.toFixed(3));
  } finally {
    wrapper.classList.remove('gd-measuring-print');
  }
}

function applyUnwrapWidthsBasic(wrapper: HTMLElement): void {
  wrapper.classList.remove('gd-print-wrap-mode');
  wrapper.classList.add('gd-print-unwrap');
  wrapper.style.setProperty('--print-party-w', 'auto');
  wrapper.style.setProperty('--print-party-max', 'none');
  wrapper.style.setProperty('--print-sku-col-w', 'auto');
  wrapper.style.setProperty('--print-sku-max-w', 'none');
  wrapper.style.setProperty('--print-remark-w', 'auto');
  wrapper.style.setProperty('--print-remark-max', 'none');
}

export function fitAllPrintableSheetsInDocument(options: { includeActiveDemand?: boolean } = {}): void {
  if (typeof document === 'undefined') return;
  // Do not interfere when modal or loading-sequence isolated print modes are active
  if (
    document.body.classList.contains('gd-printing-modal') ||
    document.body.classList.contains('gd-printing-seq')
  ) {
    return;
  }

  const settings = loadDemandPrintSettings();

  const rowWiseWrappers = Array.from(
    document.querySelectorAll('.gd-rowwise-print')
  ) as HTMLElement[];
  for (const el of rowWiseWrappers) {
    fitRowWiseSheetForPrint(el, settings);
  }

  const singlePageSheets = Array.from(
    document.querySelectorAll('.print-a4-single-page')
  ) as HTMLElement[];
  for (const el of singlePageSheets) {
    if (!options.includeActiveDemand && el.dataset.gdSelfPrint === '1') continue;
    fitDemandSheetForPrint(el, settings, { forceFitOnePage: true });
  }

  const matrixPrints = Array.from(
    document.querySelectorAll('.gd-demand-matrix-print')
  ) as HTMLElement[];
  for (const el of matrixPrints) {
    if (el.classList.contains('gd-rowwise-print')) continue;
    if (el.closest('.print-a4-single-page') || el.classList.contains('print-a4-single-page')) continue;
    fitDemandSheetForPrint(el, settings, { forceFitOnePage: false });
  }
}

export function resetAllPrintableSheetsInDocument(): void {
  if (typeof document === 'undefined') return;
  const dynStyle = document.getElementById(DYNAMIC_PAGE_STYLE_ID);
  if (dynStyle) dynStyle.remove();
  const els = Array.from(
    document.querySelectorAll('.print-a4-single-page, .gd-demand-matrix-print, .gd-rowwise-print')
  ) as HTMLElement[];
  for (const el of els) {
    resetPrintableElementVars(el);
  }
}
