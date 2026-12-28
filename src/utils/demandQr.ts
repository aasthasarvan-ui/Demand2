import QRCode from 'qrcode';
import {
  DemandLogisticsMeta,
  DemandMatrixData,
  DemandMatrixRow,
  DispatchChannel,
  ProductColumn,
} from '../types/demand';
import { computeMatrixWeightSummary, formatDisplayDate } from './demandEngine';

type CompactQrProduct = [string, string]; // [materialCode, productDescription]
type CompactQrRowV1 = [string, string, string, string, number[], string?]; // [agNo, drCode, partyName, salesOrder, qtys, posCode?]
// V2 uses sparse flat [prodIdx, qty, prodIdx2, qty2, ...] to shrink payload by 60-85%
type CompactQrRowV2 = [string, string, string, string, number[], string?]; // [agNo, drCode, partyName, salesOrder, sparsePairs, posCode?]

interface CompactQrPayloadV1 {
  v: 1;
  d: string;
  u?: string;
  vn: string;
  rt: string;
  cc: string;
  dt: string;
  ch?: string;
  pc?: string;
  obd?: string;
  drv?: string;
  mob?: string;
  tpt?: string;
  lr?: string;
  cap?: number;
  p: CompactQrProduct[];
  r: CompactQrRowV1[];
}

interface CompactQrPayloadV2 {
  v: 2;
  d: string;
  u?: string;
  vn: string;
  rt: string;
  cc: string;
  dt: string;
  ch?: string;
  pc?: string;
  obd?: string;
  drv?: string;
  mob?: string;
  tpt?: string;
  lr?: string;
  cap?: number;
  p: CompactQrProduct[];
  r: CompactQrRowV2[];
}

type AnyCompactQrPayload = CompactQrPayloadV1 | CompactQrPayloadV2;

export function computeDemandQrFingerprint(matrix: DemandMatrixData): string {
  let qtyTotal = 0;
  const rowSigs: string[] = [];
  for (const row of matrix.rows) {
    let rs = 0;
    for (const p of matrix.products) {
      rs += Number(row.quantities[p.key]) || 0;
    }
    qtyTotal += rs;
    rowSigs.push(`${row.drCode}:${row.salesOrder}:${rs}`);
  }
  const seed = `${matrix.demandId}|${matrix.vehicleNo}|${matrix.colorCode}|${matrix.dateTime}|${qtyTotal}|${rowSigs.join(',')}`;
  let h = 2166136261;
  for (let i = 0; i < seed.length; i++) {
    h ^= seed.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return (h >>> 0).toString(36).toUpperCase().padStart(6, '0').slice(0, 6);
}

export interface DecodedQrDemand {
  matrix: DemandMatrixData;
  obdNo: string;
  logisticsMeta?: DemandLogisticsMeta;
  totalBags: number;
  totalMt: number;
}

export interface GeneratedDemandQr {
  url: string;
  token: string;
  compressed: boolean;
  trimmedForSize: boolean;
  byteLength: number;
  qrSize: number;
  modules: boolean[][];
  dataUrl: string;
  errorMessage?: string;
}

function uint8ToBase64Url(bytes: Uint8Array): string {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    const sub = bytes.subarray(i, i + chunk);
    binary += String.fromCharCode(...sub);
  }
  return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '');
}

function base64UrlToUint8(str: string): Uint8Array {
  let b64 = str.replace(/-/g, '+').replace(/_/g, '/');
  while (b64.length % 4 !== 0) b64 += '=';
  const binary = atob(b64);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

async function compressDeflateRaw(inputBytes: Uint8Array): Promise<Uint8Array | null> {
  if (typeof CompressionStream === 'undefined') return null;
  try {
    const cs = new CompressionStream('deflate-raw');
    // Consume readable concurrently so large inputs never stall on stream backpressure
    const bufPromise = new Response(cs.readable).arrayBuffer();
    const writer = cs.writable.getWriter();
    await writer.write(new Uint8Array(inputBytes));
    await writer.close();
    const buf = await bufPromise;
    return new Uint8Array(buf);
  } catch {
    return null;
  }
}

async function decompressDeflateRaw(compressedBytes: Uint8Array): Promise<Uint8Array | null> {
  if (typeof DecompressionStream === 'undefined') return null;
  try {
    const ds = new DecompressionStream('deflate-raw');
    const bufPromise = new Response(ds.readable).arrayBuffer();
    const writer = ds.writable.getWriter();
    await writer.write(new Uint8Array(compressedBytes));
    await writer.close();
    const buf = await bufPromise;
    return new Uint8Array(buf);
  } catch {
    return null;
  }
}

function buildCompactPayloadV2(
  matrix: DemandMatrixData,
  obdNo: string,
  meta?: DemandLogisticsMeta,
  options: {
    descMaxLen?: number;
    partyMaxLen?: number;
    includeAgNo?: boolean;
    includeMeta?: boolean;
  } = {}
): CompactQrPayloadV2 {
  const {
    descMaxLen = 0,
    partyMaxLen = 0,
    includeAgNo = true,
    includeMeta = true,
  } = options;

  const trimText = (s: string, maxLen: number) => {
    const clean = (s || '').trim().replace(/\s+/g, ' ');
    if (maxLen === -1) return '';
    if (maxLen > 0 && clean.length > maxLen) return `${clean.slice(0, maxLen - 1)}…`;
    return clean;
  };

  const products: CompactQrProduct[] = matrix.products.map((prod) => [
    prod.materialCode.trim(),
    trimText(prod.productDescription, descMaxLen),
  ]);

  const rows: CompactQrRowV2[] = matrix.rows.map((row) => {
    const sparsePairs: number[] = [];
    matrix.products.forEach((p, idx) => {
      const q = Math.max(0, Math.round(Number(row.quantities[p.key]) || 0));
      if (q > 0) {
        sparsePairs.push(idx, q);
      }
    });
    const base: CompactQrRowV2 = [
      includeAgNo ? row.agNo.trim() : '',
      row.drCode.trim(),
      trimText(row.partyName, partyMaxLen),
      row.salesOrder.trim(),
      sparsePairs,
    ];
    if (row.posCode?.trim()) {
      base.push(row.posCode.trim());
    }
    return base;
  });

  const payload: CompactQrPayloadV2 = {
    v: 2,
    d: matrix.demandId,
    u: computeDemandQrFingerprint(matrix),
    vn: matrix.vehicleNo,
    rt: matrix.route || 'ALL',
    cc: matrix.colorCode || 'CLR-001',
    dt: (matrix.dateTime || '').slice(0, 19),
    p: products,
    r: rows,
  };

  if (matrix.planChannel && matrix.planChannel !== 'STANDARD') payload.ch = matrix.planChannel;
  if (matrix.posCode?.trim()) payload.pc = matrix.posCode.trim();
  if (obdNo.trim()) payload.obd = obdNo.trim();
  if (includeMeta && meta) {
    if (meta.driverName?.trim()) payload.drv = trimText(meta.driverName, 24);
    if (meta.driverMobile?.trim()) payload.mob = meta.driverMobile.trim();
    if (meta.transporterName?.trim()) payload.tpt = trimText(meta.transporterName, 24);
    if (meta.lrChallanNo?.trim()) payload.lr = meta.lrChallanNo.trim();
    if (meta.truckCapacityMt && meta.truckCapacityMt > 0) payload.cap = meta.truckCapacityMt;
  }

  return payload;
}

async function encodePayloadToToken(payload: AnyCompactQrPayload): Promise<{
  token: string;
  compressed: boolean;
}> {
  const json = JSON.stringify(payload);
  const rawBytes = new TextEncoder().encode(json);
  const compressedBytes = await compressDeflateRaw(rawBytes);
  if (compressedBytes && compressedBytes.length < rawBytes.length) {
    return {
      token: `z_${uint8ToBase64Url(compressedBytes)}`,
      compressed: true,
    };
  }
  return {
    token: `p_${uint8ToBase64Url(rawBytes)}`,
    compressed: false,
  };
}

const DEFAULT_SHARED_WEB_APP_URL =
  'https://ais-pre-mwonmevymlsjxslzd7paa3-13228595520.asia-southeast1.run.app/';
const PUBLIC_APP_URL_CACHE_KEY = 'gd_public_app_url_v1';

export function getAppBaseUrlForQr(): string {
  if (typeof window === 'undefined') return DEFAULT_SHARED_WEB_APP_URL;
  const origin = String(window.location.origin || '');
  const host = String(window.location.hostname || '').toLowerCase();
  const isLocalOrFileOrigin =
    window.location.protocol === 'file:' ||
    !origin ||
    origin === 'null' ||
    host === 'localhost' ||
    host === '127.0.0.1';
  if (isLocalOrFileOrigin) {
    try {
      const cached = window.localStorage.getItem(PUBLIC_APP_URL_CACHE_KEY);
      if (cached && cached.startsWith('http')) return cached;
    } catch {
      // ignore storage error
    }
    return DEFAULT_SHARED_WEB_APP_URL;
  }
  const liveUrl = `${origin}${window.location.pathname}`;
  try {
    window.localStorage.setItem(PUBLIC_APP_URL_CACHE_KEY, liveUrl);
  } catch {
    // ignore storage error
  }
  return liveUrl;
}

function renderModulesToPngDataUrl(modules: boolean[][], targetPx = 480, margin = 2): string {
  if (typeof document === 'undefined' || modules.length === 0) return '';
  try {
    const count = modules.length;
    const totalModules = count + margin * 2;
    const scale = Math.max(2, Math.floor(targetPx / totalModules));
    const px = totalModules * scale;
    const canvas = document.createElement('canvas');
    canvas.width = px;
    canvas.height = px;
    const ctx = canvas.getContext('2d');
    if (!ctx) return '';

    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, px, px);
    ctx.fillStyle = '#0f172a';
    for (let r = 0; r < count; r++) {
      for (let c = 0; c < count; c++) {
        if (modules[r][c]) {
          ctx.fillRect((c + margin) * scale, (r + margin) * scale, scale, scale);
        }
      }
    }
    return canvas.toDataURL('image/png');
  } catch {
    return '';
  }
}

export function renderModulesToSvgDataUrl(modules: boolean[][], margin = 2): string {
  if (modules.length === 0) return '';
  const count = modules.length;
  const total = count + margin * 2;
  const parts: string[] = [];
  for (let r = 0; r < count; r++) {
    for (let c = 0; c < count; c++) {
      if (modules[r][c]) {
        parts.push(`M${c + margin},${r + margin}h1v1h-1z`);
      }
    }
  }
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${total} ${total}" shape-rendering="crispEdges"><rect width="${total}" height="${total}" fill="#ffffff"/><path d="${parts.join('')}" fill="#0f172a"/></svg>`;
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}

export async function generateDemandDownloadQr(params: {
  matrix: DemandMatrixData;
  obdNo?: string;
  logisticsMeta?: DemandLogisticsMeta;
  baseUrl?: string;
}): Promise<GeneratedDemandQr> {
  const baseUrl = (params.baseUrl || getAppBaseUrlForQr()).split('?')[0].split('#')[0];
  const obdNo = params.obdNo || '';

  // Progressive compaction tiers using V2 sparse payload so even large 30+ party/SKU trucks fit cleanly
  let trimmedForSize = false;
  let encoded = await encodePayloadToToken(
    buildCompactPayloadV2(params.matrix, obdNo, params.logisticsMeta, {
      descMaxLen: 0,
      partyMaxLen: 0,
      includeAgNo: true,
      includeMeta: true,
    })
  );
  let fullUrl = `${baseUrl}?qrd=${encoded.token}`;

  if (fullUrl.length > 2100) {
    trimmedForSize = true;
    encoded = await encodePayloadToToken(
      buildCompactPayloadV2(params.matrix, obdNo, params.logisticsMeta, {
        descMaxLen: 22,
        partyMaxLen: 22,
        includeAgNo: true,
        includeMeta: true,
      })
    );
    fullUrl = `${baseUrl}?qrd=${encoded.token}`;
  }

  if (fullUrl.length > 2650) {
    trimmedForSize = true;
    encoded = await encodePayloadToToken(
      buildCompactPayloadV2(params.matrix, obdNo, undefined, {
        descMaxLen: 12,
        partyMaxLen: 14,
        includeAgNo: false,
        includeMeta: false,
      })
    );
    fullUrl = `${baseUrl}?qrd=${encoded.token}`;
  }

  if (fullUrl.length > 2880) {
    trimmedForSize = true;
    encoded = await encodePayloadToToken(
      buildCompactPayloadV2(params.matrix, obdNo, undefined, {
        descMaxLen: -1,
        partyMaxLen: 10,
        includeAgNo: false,
        includeMeta: false,
      })
    );
    fullUrl = `${baseUrl}?qrd=${encoded.token}`;
  }

  if (fullUrl.length > 2920) {
    trimmedForSize = true;
    encoded = await encodePayloadToToken(
      buildCompactPayloadV2(params.matrix, obdNo, undefined, {
        descMaxLen: -1,
        partyMaxLen: -1,
        includeAgNo: false,
        includeMeta: false,
      })
    );
    fullUrl = `${baseUrl}?qrd=${encoded.token}`;
  }

  const ecLevel: 'M' | 'L' = fullUrl.length > 1300 ? 'L' : 'M';

  try {
    const qrObj = QRCode.create(fullUrl, { errorCorrectionLevel: ecLevel });
    const size = qrObj.modules.size;
    const modules: boolean[][] = Array.from({ length: size }, (_, r) =>
      Array.from({ length: size }, (_, c) => Boolean(qrObj.modules.get(r, c)))
    );

    let dataUrl = '';
    try {
      dataUrl = await QRCode.toDataURL(fullUrl, {
        errorCorrectionLevel: ecLevel,
        margin: 2,
        width: 480,
        color: {
          dark: '#0f172a',
          light: '#ffffff',
        },
      });
    } catch {
      dataUrl = '';
    }

    if (!dataUrl) {
      dataUrl = renderModulesToPngDataUrl(modules, 480, 2);
    }
    if (!dataUrl) {
      dataUrl = renderModulesToSvgDataUrl(modules, 2);
    }

    return {
      url: fullUrl,
      token: encoded.token,
      compressed: encoded.compressed,
      trimmedForSize,
      byteLength: fullUrl.length,
      qrSize: size,
      modules,
      dataUrl,
    };
  } catch (err) {
    return {
      url: fullUrl,
      token: encoded.token,
      compressed: encoded.compressed,
      trimmedForSize,
      byteLength: fullUrl.length,
      qrSize: 0,
      modules: [],
      dataUrl: '',
      errorMessage:
        err instanceof Error
          ? err.message
          : 'Demand too large to embed into a single standalone QR code.',
    };
  }
}

export function extractQrTokenFromInput(rawInput: string): string {
  const clean = (rawInput || '').trim();
  if (!clean) return '';

  if (clean.startsWith('z_') || clean.startsWith('p_')) {
    return clean;
  }

  try {
    const qIdx = clean.indexOf('?');
    if (qIdx !== -1) {
      const params = new URLSearchParams(clean.slice(qIdx + 1).split('#')[0]);
      const qrd = params.get('qrd');
      if (qrd) return qrd.trim();
    }
    const hIdx = clean.indexOf('#');
    if (hIdx !== -1 && clean.includes('qrd=')) {
      const hParams = new URLSearchParams(clean.slice(hIdx + 1));
      const qrd = hParams.get('qrd');
      if (qrd) return qrd.trim();
    }
  } catch {
    // Fall through to regex extraction
  }

  const match = clean.match(/[?&#]qrd=([^&#\s]+)/i);
  if (match && match[1]) {
    try {
      return decodeURIComponent(match[1]).trim();
    } catch {
      return match[1].trim();
    }
  }

  return clean;
}

export async function decodeQrDemandToken(token: string): Promise<DecodedQrDemand | null> {
  const clean = extractQrTokenFromInput(token);
  if (!clean) return null;

  try {
    let jsonBytes: Uint8Array | null = null;
    if (clean.startsWith('z_')) {
      const compressed = base64UrlToUint8(clean.slice(2));
      jsonBytes = await decompressDeflateRaw(compressed);
    } else if (clean.startsWith('p_')) {
      jsonBytes = base64UrlToUint8(clean.slice(2));
    } else {
      jsonBytes = base64UrlToUint8(clean);
    }

    if (!jsonBytes) return null;
    const parsed = JSON.parse(new TextDecoder().decode(jsonBytes)) as AnyCompactQrPayload;
    if (
      !parsed ||
      (parsed.v !== 1 && parsed.v !== 2) ||
      !Array.isArray(parsed.p) ||
      !Array.isArray(parsed.r)
    ) {
      return null;
    }

    const products: ProductColumn[] = parsed.p.map(([code, desc], idx) => {
      const mCode = (code || '').trim();
      const mDesc = (desc || mCode || `ITEM_${idx + 1}`).trim();
      return {
        key: `${mCode.toUpperCase()}||${mDesc.toUpperCase()}`,
        materialCode: mCode,
        productDescription: mDesc,
      };
    });

    const planChannel = (parsed.ch as DispatchChannel | undefined) || 'STANDARD';
    const isV2 = parsed.v === 2;

    const rows: DemandMatrixRow[] = parsed.r.map(([agNo, drCode, partyName, salesOrder, qtys, pos], idx) => {
      const quantities: Record<string, number> = {};
      if (isV2) {
        for (let k = 0; k + 1 < (qtys?.length || 0); k += 2) {
          const pIdx = Number(qtys[k]);
          const q = Number(qtys[k + 1]) || 0;
          const prod = products[pIdx];
          if (prod && q > 0) {
            quantities[prod.key] = q;
          }
        }
      } else {
        products.forEach((prod, pIdx) => {
          const q = Number(qtys?.[pIdx]) || 0;
          if (q > 0) quantities[prod.key] = q;
        });
      }

      const safeDr = (drCode || '').trim();
      const safeSo = (salesOrder || '').trim();
      return {
        orderKey: `${safeDr.toUpperCase()}||${safeSo.toUpperCase()}||${idx}`,
        seqIdx: idx,
        demandId: parsed.d,
        colorCode: parsed.cc,
        vehicleNo: parsed.vn,
        route: parsed.rt,
        agNo: agNo || '',
        drCode: safeDr,
        salesOrder: safeSo,
        partyName: partyName || safeDr || '',
        quantities,
        originalQuantities: { ...quantities },
        multiSoCount: 1,
        multiSoList: safeSo ? [safeSo] : [],
        channel: planChannel,
        posCode: pos || parsed.pc || '',
      };
    });

    const matrix: DemandMatrixData = {
      demandId: parsed.d,
      vehicleNo: parsed.vn,
      route: parsed.rt,
      dateTime: parsed.dt || new Date().toISOString(),
      colorCode: parsed.cc || 'CLR-001',
      planChannel,
      posCode: parsed.pc || '',
      products,
      rows,
      isMultiDemand: false,
    };

    const weight = computeMatrixWeightSummary(matrix, 50, parsed.cap || 0);
    const hasMeta =
      parsed.drv || parsed.mob || parsed.tpt || parsed.lr || (parsed.cap && parsed.cap > 0);
    const logisticsMeta: DemandLogisticsMeta | undefined = hasMeta
      ? {
          driverName: parsed.drv || '',
          driverMobile: parsed.mob || '',
          transporterName: parsed.tpt || '',
          lrChallanNo: parsed.lr || '',
          truckCapacityMt: parsed.cap || 0,
        }
      : undefined;

    return {
      matrix,
      obdNo: parsed.obd || '',
      logisticsMeta,
      totalBags: weight.totalBags,
      totalMt: weight.totalMt,
    };
  } catch {
    return null;
  }
}

export async function downloadDemandQrPngCard(params: {
  matrix: DemandMatrixData;
  qrDataUrl?: string;
  modules?: boolean[][];
  obdNo?: string;
  defaultBagWeightKg?: number;
}): Promise<void> {
  const hasModules = Boolean(params.modules && params.modules.length > 0);
  if (!hasModules && !params.qrDataUrl) {
    throw new Error('QR data is not ready yet.');
  }

  const weight = computeMatrixWeightSummary(params.matrix, params.defaultBagWeightKg || 50, 0);
  const canvas = document.createElement('canvas');
  canvas.width = 640;
  canvas.height = 790;
  const ctx = canvas.getContext('2d');
  if (!ctx) {
    throw new Error('Canvas 2D context is unavailable.');
  }

  // Background
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  // Outer card border
  ctx.strokeStyle = '#0f172a';
  ctx.lineWidth = 4;
  ctx.strokeRect(14, 14, canvas.width - 28, canvas.height - 28);

  // Header band
  ctx.fillStyle = '#1e3a8a';
  ctx.fillRect(16, 16, canvas.width - 32, 118);

  ctx.fillStyle = '#ffffff';
  ctx.font = 'bold 16px sans-serif';
  ctx.fillText('GAADIDISPATCH — SCAN TO DOWNLOAD DEMAND', 34, 48);

  ctx.font = 'bold 30px monospace';
  ctx.fillText(`${params.matrix.vehicleNo}   [${params.matrix.colorCode}]`, 34, 88);

  ctx.fillStyle = '#dbeafe';
  ctx.font = '16px monospace';
  ctx.fillText(
    `Demand: ${params.matrix.demandId}  |  Route: ${params.matrix.route || 'ALL'}  |  ${formatDisplayDate(params.matrix.dateTime)}`,
    34,
    118
  );

  // QR image in center (prefer crisp module vector drawing so no Image() decode race occurs)
  const qrBoxSize = 440;
  const qrX = (canvas.width - qrBoxSize) / 2;
  const qrY = 160;
  if (hasModules && params.modules) {
    const count = params.modules.length;
    const quiet = 2;
    const total = count + quiet * 2;
    const cell = qrBoxSize / total;
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(qrX, qrY, qrBoxSize, qrBoxSize);
    ctx.fillStyle = '#0f172a';
    for (let r = 0; r < count; r++) {
      for (let c = 0; c < count; c++) {
        if (params.modules[r][c]) {
          ctx.fillRect(
            Math.floor(qrX + (c + quiet) * cell),
            Math.floor(qrY + (r + quiet) * cell),
            Math.ceil(cell),
            Math.ceil(cell)
          );
        }
      }
    }
  } else if (params.qrDataUrl) {
    const img = new Image();
    img.src = params.qrDataUrl;
    await new Promise<void>((resolve, reject) => {
      img.onload = () => resolve();
      img.onerror = () => reject(new Error('Failed to render QR image'));
    });
    ctx.drawImage(img, qrX, qrY, qrBoxSize, qrBoxSize);
  }

  // Stats strip
  ctx.fillStyle = '#f1f5f9';
  ctx.fillRect(34, 622, canvas.width - 68, 74);
  ctx.strokeStyle = '#cbd5e1';
  ctx.lineWidth = 1.5;
  ctx.strokeRect(34, 622, canvas.width - 68, 74);

  ctx.fillStyle = '#0f172a';
  ctx.font = 'bold 20px monospace';
  ctx.fillText(
    `${params.matrix.rows.length} Parties  •  ${weight.totalBags} Bags  •  ${weight.totalMt.toFixed(2)} MT`,
    54,
    656
  );
  ctx.fillStyle = '#475569';
  ctx.font = '15px monospace';
  ctx.fillText(
    `SAP OBD: ${params.obdNo || 'PENDING PUNCH'}  •  SKUs: ${params.matrix.products.length}`,
    54,
    682
  );

  // Footer instruction
  ctx.fillStyle = '#1e293b';
  ctx.font = 'bold 17px sans-serif';
  ctx.textAlign = 'center';
  ctx.fillText(
    'Scan this QR Code with Mobile Camera / Scanner -> Demand .xlsx Downloads',
    canvas.width / 2,
    738
  );

  const safeId = (params.matrix.vehicleNo || params.matrix.demandId).replace(/[^a-zA-Z0-9_-]/g, '_');
  const fileName = `Demand_QR_${safeId}_${params.matrix.colorCode}.png`;

  const blob = await new Promise<Blob | null>((resolve) =>
    canvas.toBlob((b) => resolve(b), 'image/png')
  );

  const link = document.createElement('a');
  if (blob) {
    const objUrl = URL.createObjectURL(blob);
    link.href = objUrl;
    link.download = fileName;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(objUrl), 2500);
  } else {
    link.href = canvas.toDataURL('image/png');
    link.download = fileName;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  }
}
