export interface ZipEntryInput {
  path: string;
  data: Uint8Array | string;
}

const CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i += 1) {
    let c = i;
    for (let k = 0; k < 8; k += 1) {
      c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[i] = c >>> 0;
  }
  return table;
})();

function crc32(bytes: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i += 1) {
    c = CRC32_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function getDosDateTime(date = new Date()): { dosTime: number; dosDate: number } {
  const year = Math.max(1980, date.getFullYear());
  const month = date.getMonth() + 1;
  const day = date.getDate();
  const hours = date.getHours();
  const minutes = date.getMinutes();
  const seconds = Math.floor(date.getSeconds() / 2);
  const dosTime = ((hours & 0x1f) << 11) | ((minutes & 0x3f) << 5) | (seconds & 0x1f);
  const dosDate = (((year - 1980) & 0x7f) << 9) | ((month & 0x0f) << 5) | (day & 0x1f);
  return { dosTime, dosDate };
}

async function compressDeflateRaw(raw: Uint8Array): Promise<{
  method: number;
  payload: Uint8Array;
}> {
  if (raw.byteLength < 64 || typeof CompressionStream === 'undefined') {
    return { method: 0, payload: raw };
  }
  try {
    const cs = new CompressionStream('deflate-raw');
    const readPromise = new Response(cs.readable).arrayBuffer();
    const writePromise = (async () => {
      const writer = cs.writable.getWriter();
      const copy = new Uint8Array(raw.byteLength);
      copy.set(raw);
      await writer.write(copy);
      await writer.close();
    })();
    const [compressedBuf] = await Promise.all([readPromise, writePromise]);
    const compressed = new Uint8Array(compressedBuf);
    if (compressed.byteLength < raw.byteLength) {
      return { method: 8, payload: compressed };
    }
  } catch {
    // Fallback cleanly to STORE (method 0)
  }
  return { method: 0, payload: raw };
}

export async function createZipArchiveBlob(entries: ZipEntryInput[]): Promise<Blob> {
  const encoder = new TextEncoder();
  const { dosTime, dosDate } = getDosDateTime();

  interface PreparedEntry {
    nameBytes: Uint8Array;
    crc: number;
    method: number;
    uncompressedSize: number;
    compressedSize: number;
    payload: Uint8Array;
    offset: number;
  }

  const prepared: PreparedEntry[] = [];
  let runningOffset = 0;

  for (const entry of entries) {
    const cleanPath = entry.path.replace(/^\/+/, '').replace(/\\/g, '/');
    const nameBytes = encoder.encode(cleanPath);
    const rawBytes =
      typeof entry.data === 'string' ? encoder.encode(entry.data) : entry.data;
    const crc = crc32(rawBytes);
    const { method, payload } = await compressDeflateRaw(rawBytes);

    prepared.push({
      nameBytes,
      crc,
      method,
      uncompressedSize: rawBytes.byteLength,
      compressedSize: payload.byteLength,
      payload,
      offset: runningOffset,
    });

    runningOffset += 30 + nameBytes.byteLength + payload.byteLength;
  }

  const centralRecords: Uint8Array[] = [];
  let centralSize = 0;

  const localParts: Uint8Array[] = [];

  for (const item of prepared) {
    const localHeader = new Uint8Array(30 + item.nameBytes.byteLength);
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true); // UTF-8 filename flag
    lv.setUint16(8, item.method, true);
    lv.setUint16(10, dosTime, true);
    lv.setUint16(12, dosDate, true);
    lv.setUint32(14, item.crc, true);
    lv.setUint32(18, item.compressedSize, true);
    lv.setUint32(22, item.uncompressedSize, true);
    lv.setUint16(26, item.nameBytes.byteLength, true);
    lv.setUint16(28, 0, true);
    localHeader.set(item.nameBytes, 30);

    localParts.push(localHeader, item.payload);

    const central = new Uint8Array(46 + item.nameBytes.byteLength);
    const cv = new DataView(central.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, item.method, true);
    cv.setUint16(12, dosTime, true);
    cv.setUint16(14, dosDate, true);
    cv.setUint32(16, item.crc, true);
    cv.setUint32(20, item.compressedSize, true);
    cv.setUint32(24, item.uncompressedSize, true);
    cv.setUint16(28, item.nameBytes.byteLength, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, item.offset, true);
    central.set(item.nameBytes, 46);

    centralRecords.push(central);
    centralSize += central.byteLength;
  }

  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, prepared.length, true);
  ev.setUint16(10, prepared.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, runningOffset, true);
  ev.setUint16(20, 0, true);

  const blobParts: BlobPart[] = [];
  for (const part of [...localParts, ...centralRecords, eocd]) {
    const safeBuf = new Uint8Array(part.byteLength);
    safeBuf.set(part);
    blobParts.push(safeBuf.buffer);
  }

  return new Blob(blobParts, { type: 'application/zip' });
}
