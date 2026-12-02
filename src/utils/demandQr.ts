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
type CompactQrRow = [string, string, string, string, number[], string?]; // [agNo, drCode, partyName, salesOrder, qtys, posCode?]

interface CompactQrPayloadV1 {
  v: 1;
  d: string; // demandId
  u?: string; // unique demand QR fingerprint
  vn: string; // vehicleNo
  rt: string; // route
  cc: string; // colorCode
  dt: string; // dateTime
  ch?: string; // planChannel
  pc?: string; // posCode
  obd?: string; // sapObdNo
  drv?: string; // driverName
  mob?: string; // driverMobile
  tpt?: string; // transporterName
  lr?: string; // lrChallanNo
  cap?: number; // truckCapacityMt
  p: CompactQrProduct[];
  r: CompactQrRow[];
}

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
    const writer = cs.writable.getWriter();
    await writer.write(new Uint8Array(inputBytes));
    await writer.close();
    const buf = await new Response(cs.readable).arrayBuffer();
    return new Uint8Array(buf);
  } catch {
    return null;
  }
}

async function decompressDeflateRaw(compressedBytes: Uint8Array): Promise<Uint8Array | null> {
  if (typeof DecompressionStream === 'undefined') return null;
  try {
    const ds = new DecompressionStream('deflate-raw');
    const writer = ds.writable.getWriter();
    await writer.write(new Uint8Array(compressedBytes));
    await writer.close();
    const buf = await new Response(ds.readable).arrayBuffer();
    return new Uint8Array(buf);
  } catch {
    return null;
  }
}

function buildCompactPayload(
  matrix: DemandMatrixData,
  obdNo: string,
  meta?: DemandLogisticsMeta,
  compactDescLen = 0
): CompactQrPayloadV1 {
  const trimText = (s: string, maxLen: number) => {
    const clean = (s || '').trim().replace(/\s+/g, ' ');
    if (maxLen > 0 && clean.length > maxLen) return `${clean.slice(0, maxLen - 1)}…`;
    return clean;
  };

  const products: CompactQrProduct[] = matrix.products.map((prod) => [
    prod.materialCode.trim(),
    trimText(prod.productDescription, compactDescLen),
  ]);

  const rows: CompactQrRow[] = matrix.rows.map((row) => {
    const qtys = matrix.products.map((p) => Math.max(0, Math.round(Number(row.quantities[p.key]) || 0)));
    const base: CompactQrRow = [
      row.agNo.trim(),
      row.drCode.trim(),
      trimText(row.partyName, compactDescLen > 0 ? 22 : 0),
      row.salesOrder.trim(),
      qtys,
    ];
    if (row.posCode?.trim()) {
      base.push(row.posCode.trim());
    }
    return base;
  });

  const payload: CompactQrPayloadV1 = {
    v: 1,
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
  if (meta?.driverName?.trim()) payload.drv = trimText(meta.driverName, 24);
  if (meta?.driverMobile?.trim()) payload.mob = meta.driverMobile.trim();
  if (meta?.transporterName?.trim()) payload.tpt = trimText(meta.transporterName, 24);
  if (meta?.lrChallanNo?.trim()) payload.lr = meta.lrChallanNo.trim();
  if (meta?.truckCapacityMt && meta.truckCapacityMt > 0) payload.cap = meta.truckCapacityMt;

  return payload;
}

async function encodePayloadToToken(payload: CompactQrPayloadV1): Promise<{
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

export function getAppBaseUrlForQr(): string {
  if (typeof window === 'undefined') return 'https://gaadidispatch.app/';
  return `${window.location.origin}${window.location.pathname}`;
}

export async function generateDemandDownloadQr(params: {
  matrix: DemandMatrixData;
  obdNo?: string;
  logisticsMeta?: DemandLogisticsMeta;
  baseUrl?: string;
}): Promise<GeneratedDemandQr> {
  const baseUrl = (params.baseUrl || getAppBaseUrlForQr()).split('?')[0].split('#')[0];
  const obdNo = params.obdNo || '';

  let trimmedForSize = false;
  let encoded = await encodePayloadToToken(
    buildCompactPayload(params.matrix, obdNo, params.logisticsMeta, 0)
  );
  let fullUrl = `${baseUrl}?qrd=${encoded.token}`;

  // If payload is dense for a phone QR camera, gently shorten long descriptions while preserving 100% of codes, SOs & quantities
  if (fullUrl.length > 2200) {
    trimmedForSize = true;
    encoded = await encodePayloadToToken(
      buildCompactPayload(params.matrix, obdNo, params.logisticsMeta, 24)
    );
    fullUrl = `${baseUrl}?qrd=${encoded.token}`;
  }

  if (fullUrl.length > 2750) {
    encoded = await encodePayloadToToken(
      buildCompactPayload(params.matrix, obdNo, undefined, 14)
    );
    fullUrl = `${baseUrl}?qrd=${encoded.token}`;
  }

  const ecLevel: 'M' | 'L' = fullUrl.length > 1250 ? 'L' : 'M';

  try {
    const qrObj = QRCode.create(fullUrl, { errorCorrectionLevel: ecLevel });
    const size = qrObj.modules.size;
    const modules: boolean[][] = Array.from({ length: size }, (_, r) =>
      Array.from({ length: size }, (_, c) => Boolean(qrObj.modules.get(r, c)))
    );
    const dataUrl = await QRCode.toDataURL(fullUrl, {
      errorCorrectionLevel: ecLevel,
      margin: 2,
      width: 480,
      color: {
        dark: '#0f172a',
        light: '#ffffff',
      },
    });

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

export async function decodeQrDemandToken(token: string): Promise<DecodedQrDemand | null> {
  const clean = (token || '').trim();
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
    const parsed = JSON.parse(new TextDecoder().decode(jsonBytes)) as CompactQrPayloadV1;
    if (!parsed || parsed.v !== 1 || !Array.isArray(parsed.p) || !Array.isArray(parsed.r)) {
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
    const rows: DemandMatrixRow[] = parsed.r.map(([agNo, drCode, partyName, salesOrder, qtys, pos], idx) => {
      const quantities: Record<string, number> = {};
      products.forEach((prod, pIdx) => {
        const q = Number(qtys?.[pIdx]) || 0;
        if (q > 0) quantities[prod.key] = q;
      });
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
        partyName: partyName || '',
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
  qrDataUrl: string;
  obdNo?: string;
  defaultBagWeightKg?: number;
}): Promise<void> {
  if (!params.qrDataUrl) return;
  const img = new Image();
  img.src = params.qrDataUrl;
  await new Promise<void>((resolve, reject) => {
    img.onload = () => resolve();
    img.onerror = () => reject(new Error('Failed to render QR image'));
  });

  const weight = computeMatrixWeightSummary(params.matrix, params.defaultBagWeightKg || 50, 0);
  const canvas = document.createElement('canvas');
  canvas.width = 640;
  canvas.height = 790;
  const ctx = canvas.getContext('2d');
  if (!ctx) return;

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

  // QR image in center
  const qrBoxSize = 440;
  const qrX = (canvas.width - qrBoxSize) / 2;
  const qrY = 160;
  ctx.drawImage(img, qrX, qrY, qrBoxSize, qrBoxSize);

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
  const link = document.createElement('a');
  link.href = canvas.toDataURL('image/png');
  link.download = `Demand_QR_${safeId}_${params.matrix.colorCode}.png`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
}
