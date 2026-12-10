import {
  StampShape,
  WorkspaceBrandingConfig,
  WorkspaceOpsConfig,
} from '../types/demand';

export const DEFAULT_BRAND_NAME = 'GaadiDispatch';

export const DEFAULT_BRANDING_CONFIG: WorkspaceBrandingConfig = {
  appName: DEFAULT_BRAND_NAME,
  companyLegalName: '',
  tagline: 'Dispatch & Logistics Control',
  gstin: '',
  address: '',
  phone: '',
  email: '',
  bankName: '',
  bankAccountNo: '',
  bankIfsc: '',
  upiId: '',
  invoicePrefix: 'INV-',
  challanPrefix: 'DC-',
  nextInvoiceSeq: 1001,
  nextChallanSeq: 1001,
  signatoryName: '',
  signatoryDesignation: 'Authorized Signatory',
  signatureDataUrl: '',
  stampDataUrl: '',
  stampStyle: {
    shape: 'round',
    topText: DEFAULT_BRAND_NAME.toUpperCase(),
    centerText: 'DISPATCHED',
    bottomText: 'AUTHORIZED SIGNATORY',
    inkColor: '#1d4ed8',
  },
  showStampOnDemand: true,
  showStampOnChallan: true,
  showStampOnBilling: true,
  showStampOnThermal: true,
};

export function resolveBrandingConfig(
  opsConfig?: Pick<WorkspaceOpsConfig, 'branding'> | null,
  override?: Partial<WorkspaceBrandingConfig> | null
): WorkspaceBrandingConfig {
  const b = override || opsConfig?.branding;
  if (!b) {
    return {
      ...DEFAULT_BRANDING_CONFIG,
      stampStyle: { ...DEFAULT_BRANDING_CONFIG.stampStyle },
    };
  }
  const appName = (b.appName || '').trim() || DEFAULT_BRAND_NAME;
  return {
    appName,
    companyLegalName: b.companyLegalName ?? '',
    tagline: b.tagline ?? DEFAULT_BRANDING_CONFIG.tagline,
    gstin: (b.gstin ?? '').toUpperCase(),
    address: b.address ?? '',
    phone: b.phone ?? '',
    email: b.email ?? '',
    bankName: b.bankName ?? '',
    bankAccountNo: b.bankAccountNo ?? '',
    bankIfsc: (b.bankIfsc ?? '').toUpperCase(),
    upiId: b.upiId ?? '',
    invoicePrefix: b.invoicePrefix ?? 'INV-',
    challanPrefix: b.challanPrefix ?? 'DC-',
    nextInvoiceSeq:
      Number.isFinite(Number(b.nextInvoiceSeq)) && Number(b.nextInvoiceSeq) > 0
        ? Math.floor(Number(b.nextInvoiceSeq))
        : 1001,
    nextChallanSeq:
      Number.isFinite(Number(b.nextChallanSeq)) && Number(b.nextChallanSeq) > 0
        ? Math.floor(Number(b.nextChallanSeq))
        : 1001,
    signatoryName: b.signatoryName ?? '',
    signatoryDesignation: b.signatoryDesignation ?? 'Authorized Signatory',
    signatureDataUrl: b.signatureDataUrl ?? '',
    stampDataUrl: b.stampDataUrl ?? '',
    stampStyle: {
      shape: b.stampStyle?.shape === 'rect' ? 'rect' : 'round',
      topText: b.stampStyle?.topText ?? appName.toUpperCase(),
      centerText: b.stampStyle?.centerText ?? 'DISPATCHED',
      bottomText: b.stampStyle?.bottomText ?? 'AUTHORIZED SIGNATORY',
      inkColor: b.stampStyle?.inkColor || '#1d4ed8',
    },
    showStampOnDemand: b.showStampOnDemand ?? true,
    showStampOnChallan: b.showStampOnChallan ?? true,
    showStampOnBilling: b.showStampOnBilling ?? true,
    showStampOnThermal: b.showStampOnThermal ?? true,
  };
}

export const BRANDING_MIRROR_STORAGE_KEY = 'gaadidispatch_branding_mirror_v1';

export function saveBrandingLocalMirror(branding: WorkspaceBrandingConfig): void {
  if (typeof localStorage === 'undefined') return;
  try {
    localStorage.setItem(BRANDING_MIRROR_STORAGE_KEY, JSON.stringify(branding));
  } catch {
    // ignore storage quota errors
  }
}

export function loadBrandingLocalMirror(): WorkspaceBrandingConfig | null {
  if (typeof localStorage === 'undefined') return null;
  try {
    const raw = localStorage.getItem(BRANDING_MIRROR_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<WorkspaceBrandingConfig>;
    if (!parsed || typeof parsed !== 'object') return null;
    return resolveBrandingConfig(null, parsed);
  } catch {
    return null;
  }
}

export function clearBrandingLocalMirror(): void {
  if (typeof localStorage === 'undefined') return;
  try {
    localStorage.removeItem(BRANDING_MIRROR_STORAGE_KEY);
  } catch {
    // ignore
  }
}

export function normalizePartyBillingKey(party: {
  drCode?: string;
  agNo?: string;
  partyName?: string;
}): string {
  const dr = (party.drCode || '').trim().toUpperCase().replace(/\s+/g, '');
  if (dr) return `DR:${dr}`;
  const ag = (party.agNo || '').trim().toUpperCase().replace(/\s+/g, '');
  if (ag) return `AG:${ag}`;
  const name = (party.partyName || '').trim().toUpperCase().replace(/\s+/g, ' ');
  return name ? `NM:${name}` : 'UNKNOWN';
}

export function getDisplayBrandName(branding?: Partial<WorkspaceBrandingConfig> | null): string {
  const clean = (branding?.appName || '').trim();
  return clean || DEFAULT_BRAND_NAME;
}

export function hasConfiguredStampOrSign(
  branding?: Partial<WorkspaceBrandingConfig> | null
): boolean {
  return Boolean(
    branding?.stampDataUrl?.trim() ||
      branding?.signatureDataUrl?.trim() ||
      branding?.signatoryName?.trim()
  );
}

/**
 * Generates a crisp high-DPI transparent PNG rubber stamp data URL using HTML5 Canvas.
 * Produces compact base64 (~8-18KB) so it syncs reliably in Firestore meta_0 shards
 * and embeds cleanly inside jsPDF documents & HTML printouts.
 */
export function generateVectorStampPngDataUrl(opts: {
  shape: StampShape;
  topText: string;
  centerText: string;
  bottomText: string;
  inkColor?: string;
}): string {
  if (typeof document === 'undefined') return '';
  const ink = opts.inkColor || '#1d4ed8';
  const topLabel = (opts.topText || 'AUTHORIZED COMPANY').trim().toUpperCase().slice(0, 32);
  const centerLabel = (opts.centerText || 'DISPATCHED').trim().toUpperCase().slice(0, 18);
  const bottomLabel = (opts.bottomText || 'AUTHORIZED SIGNATORY').trim().toUpperCase().slice(0, 30);

  const canvas = document.createElement('canvas');
  if (opts.shape === 'rect') {
    canvas.width = 420;
    canvas.height = 170;
    const ctx = canvas.getContext('2d');
    if (!ctx) return '';
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    ctx.strokeStyle = ink;
    ctx.fillStyle = ink;

    // Outer double rectangular seal
    ctx.lineWidth = 4;
    ctx.strokeRect(8, 8, 404, 154);
    ctx.lineWidth = 1.6;
    ctx.strokeRect(15, 15, 390, 140);

    // Company / Top label
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    const topFontSize = topLabel.length > 24 ? 15 : 18;
    ctx.font = `700 ${topFontSize}px "Plus Jakarta Sans", Arial, sans-serif`;
    ctx.fillText(`For ${topLabel}`, 210, 46, 370);

    // Subtle divider + Center tag
    ctx.lineWidth = 1.2;
    ctx.beginPath();
    ctx.moveTo(36, 70);
    ctx.lineTo(384, 70);
    ctx.stroke();

    ctx.font = '800 17px "Plus Jakarta Sans", Arial, sans-serif';
    ctx.fillText(centerLabel || 'DISPATCHED', 210, 92, 360);

    ctx.beginPath();
    ctx.moveTo(36, 114);
    ctx.lineTo(384, 114);
    ctx.stroke();

    ctx.font = '700 13px "Plus Jakarta Sans", Arial, sans-serif';
    ctx.fillText(bottomLabel, 210, 134, 370);

    return canvas.toDataURL('image/png');
  }

  // Round circular rubber stamp
  const size = 280;
  const cx = size / 2;
  const cy = size / 2;
  canvas.width = size;
  canvas.height = size;
  const ctx = canvas.getContext('2d');
  if (!ctx) return '';
  ctx.clearRect(0, 0, size, size);
  ctx.strokeStyle = ink;
  ctx.fillStyle = ink;

  // Double outer rings
  ctx.lineWidth = 4;
  ctx.beginPath();
  ctx.arc(cx, cy, 128, 0, Math.PI * 2);
  ctx.stroke();

  ctx.lineWidth = 1.6;
  ctx.beginPath();
  ctx.arc(cx, cy, 120, 0, Math.PI * 2);
  ctx.stroke();

  // Inner circle
  ctx.lineWidth = 1.8;
  ctx.beginPath();
  ctx.arc(cx, cy, 78, 0, Math.PI * 2);
  ctx.stroke();

  // Curved top text
  drawCurvedStampText(ctx, `* ${topLabel} *`, cx, cy, 99, -Math.PI / 2, true, ink);
  // Curved bottom text
  drawCurvedStampText(ctx, bottomLabel, cx, cy, 102, Math.PI / 2, false, ink);

  // Horizontal banner bar inside center
  ctx.lineWidth = 1.4;
  ctx.beginPath();
  ctx.moveTo(cx - 64, cy - 16);
  ctx.lineTo(cx + 64, cy - 16);
  ctx.moveTo(cx - 64, cy + 16);
  ctx.lineTo(cx + 64, cy + 16);
  ctx.stroke();

  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  const centerSize = centerLabel.length > 13 ? 13 : 16;
  ctx.font = `800 ${centerSize}px "Plus Jakarta Sans", Arial, sans-serif`;
  ctx.fillText(centerLabel, cx, cy + 1, 118);

  return canvas.toDataURL('image/png');
}

function drawCurvedStampText(
  ctx: CanvasRenderingContext2D,
  text: string,
  cx: number,
  cy: number,
  radius: number,
  centerAngle: number,
  isTop: boolean,
  color: string
) {
  const chars = text.split('');
  if (chars.length === 0) return;
  const fontSize = chars.length > 26 ? 12.5 : chars.length > 18 ? 14 : 15.5;
  ctx.save();
  ctx.fillStyle = color;
  ctx.font = `700 ${fontSize}px "Plus Jakarta Sans", Arial, sans-serif`;
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';

  const maxSpan = Math.PI * 0.86;
  const step = Math.min(0.145, maxSpan / Math.max(chars.length, 1));
  const totalSpan = step * (chars.length - 1);

  for (let i = 0; i < chars.length; i++) {
    const offset = -totalSpan / 2 + i * step;
    const angle = isTop ? centerAngle + offset : centerAngle - offset;
    const x = cx + Math.cos(angle) * radius;
    const y = cy + Math.sin(angle) * radius;
    ctx.save();
    ctx.translate(x, y);
    ctx.rotate(isTop ? angle + Math.PI / 2 : angle - Math.PI / 2);
    ctx.fillText(chars[i], 0, 0);
    ctx.restore();
  }
  ctx.restore();
}

/**
 * Compresses an uploaded PNG/JPG signature or stamp image to <= 340px width PNG
 * and optionally strips near-white paper backgrounds so it looks like a real transparent seal/ink signature.
 */
export async function compressSignatureOrStampImage(
  file: File,
  opts?: { maxWidth?: number; maxHeight?: number; knockOutWhitePaper?: boolean }
): Promise<string> {
  const maxWidth = opts?.maxWidth ?? 340;
  const maxHeight = opts?.maxHeight ?? 220;
  const knockOutWhitePaper = opts?.knockOutWhitePaper ?? true;

  const dataUrl = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : '');
    reader.onerror = () => reject(new Error('Could not read uploaded image'));
    reader.readAsDataURL(file);
  });

  if (!dataUrl) throw new Error('Empty image file');

  const img = await new Promise<HTMLImageElement>((resolve, reject) => {
    const el = new Image();
    el.onload = () => resolve(el);
    el.onerror = () => reject(new Error('Invalid image format'));
    el.src = dataUrl;
  });

  const scale = Math.min(1, maxWidth / Math.max(1, img.width), maxHeight / Math.max(1, img.height));
  const targetW = Math.max(24, Math.round(img.width * scale));
  const targetH = Math.max(24, Math.round(img.height * scale));

  const canvas = document.createElement('canvas');
  canvas.width = targetW;
  canvas.height = targetH;
  const ctx = canvas.getContext('2d');
  if (!ctx) return dataUrl;

  ctx.clearRect(0, 0, targetW, targetH);
  ctx.drawImage(img, 0, 0, targetW, targetH);

  if (knockOutWhitePaper) {
    try {
      const imgData = ctx.getImageData(0, 0, targetW, targetH);
      const px = imgData.data;
      for (let i = 0; i < px.length; i += 4) {
        const r = px[i];
        const g = px[i + 1];
        const b = px[i + 2];
        const a = px[i + 3];
        if (a > 0 && r > 228 && g > 228 && b > 228) {
          px[i + 3] = 0;
        }
      }
      ctx.putImageData(imgData, 0, 0);
    } catch {
      // ignore if canvas pixel read fails
    }
  }

  return canvas.toDataURL('image/png');
}

const ONES = [
  '',
  'One',
  'Two',
  'Three',
  'Four',
  'Five',
  'Six',
  'Seven',
  'Eight',
  'Nine',
  'Ten',
  'Eleven',
  'Twelve',
  'Thirteen',
  'Fourteen',
  'Fifteen',
  'Sixteen',
  'Seventeen',
  'Eighteen',
  'Nineteen',
];

const TENS = [
  '',
  '',
  'Twenty',
  'Thirty',
  'Forty',
  'Fifty',
  'Sixty',
  'Seventy',
  'Eighty',
  'Ninety',
];

function twoDigitsToWords(n: number): string {
  if (n <= 0) return '';
  if (n < 20) return ONES[n];
  const t = Math.floor(n / 10);
  const o = n % 10;
  return o > 0 ? `${TENS[t]} ${ONES[o]}` : TENS[t];
}

function threeDigitsToWords(n: number): string {
  const h = Math.floor(n / 100);
  const rem = n % 100;
  const parts: string[] = [];
  if (h > 0) parts.push(`${ONES[h]} Hundred`);
  if (rem > 0) parts.push(twoDigitsToWords(rem));
  return parts.join(' ').trim();
}

export function integerToIndianWords(num: number): string {
  const whole = Math.floor(Math.max(0, Number.isFinite(num) ? num : 0));
  if (whole === 0) return 'Zero';

  const crore = Math.floor(whole / 10000000);
  const lakh = Math.floor((whole % 10000000) / 100000);
  const thousand = Math.floor((whole % 100000) / 1000);
  const rest = whole % 1000;

  const parts: string[] = [];
  if (crore > 0) parts.push(`${integerToIndianWords(crore)} Crore`);
  if (lakh > 0) parts.push(`${twoDigitsToWords(lakh)} Lakh`);
  if (thousand > 0) parts.push(`${twoDigitsToWords(thousand)} Thousand`);
  if (rest > 0) parts.push(threeDigitsToWords(rest));

  return parts.join(' ').replace(/\s+/g, ' ').trim();
}

export function numberToIndianRupeesWords(amount: number): string {
  const clean = Math.max(0, Number.isFinite(amount) ? amount : 0);
  const roundedPaise = Math.round(clean * 100);
  const rupees = Math.floor(roundedPaise / 100);
  const paise = roundedPaise % 100;

  if (rupees === 0 && paise === 0) {
    return 'Rupees Zero Only';
  }
  const parts: string[] = [];
  if (rupees > 0) {
    parts.push(`Rupees ${integerToIndianWords(rupees)}`);
  }
  if (paise > 0) {
    parts.push(`${twoDigitsToWords(paise)} Paise`);
  }
  return `${parts.join(' and ')} Only`;
}
