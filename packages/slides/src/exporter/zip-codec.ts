/**
 * Browser-safe & Node-safe Pure-TS RFC 1951 Raw DEFLATE Compressor / Decompressor + ZIP Container Codec.
 * Zero external dependencies and zero Node `fs` / `zlib` imports.
 */

const CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[i] = c >>> 0;
  }
  return table;
})();

export function crc32Bytes(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

const LEN_BASE = [
  3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131,
  163, 195, 227, 258,
];
const LEN_EXTRA = [
  0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
];
const DIST_BASE = [
  1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049,
  3073, 4097, 6145, 8193, 12289, 16385, 24577,
];
const DIST_EXTRA = [
  0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13,
];
const CL_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

const FIXED_LIT_LENGTHS = (() => {
  const lens = new Uint8Array(288);
  lens.fill(8, 0, 144);
  lens.fill(9, 144, 256);
  lens.fill(7, 256, 280);
  lens.fill(8, 280, 288);
  return lens;
})();

const FIXED_DIST_LENGTHS = (() => {
  const lens = new Uint8Array(32);
  lens.fill(5);
  return lens;
})();

export function deflateRawSyncPure(src: Uint8Array): Uint8Array {
  const out: number[] = [];
  let bitBuf = 0;
  let bitCount = 0;

  const writeBitsLsb = (val: number, n: number) => {
    for (let i = 0; i < n; i++) {
      bitBuf |= ((val >>> i) & 1) << bitCount;
      bitCount++;
      if (bitCount === 8) {
        out.push(bitBuf);
        bitBuf = 0;
        bitCount = 0;
      }
    }
  };

  const writeCodeMsb = (code: number, n: number) => {
    for (let i = n - 1; i >= 0; i--) {
      bitBuf |= ((code >>> i) & 1) << bitCount;
      bitCount++;
      if (bitCount === 8) {
        out.push(bitBuf);
        bitBuf = 0;
        bitCount = 0;
      }
    }
  };

  const writeFixedSym = (sym: number) => {
    if (sym <= 143) writeCodeMsb(0x30 + sym, 8);
    else if (sym <= 255) writeCodeMsb(0x190 + (sym - 144), 9);
    else if (sym <= 279) writeCodeMsb(sym - 256, 7);
    else writeCodeMsb(0xc0 + (sym - 280), 8);
  };

  const findLenCode = (len: number): number => {
    if (len === 258) return 28;
    let lo = 0;
    let hi = 27;
    while (lo < hi) {
      const mid = (lo + hi + 1) >>> 1;
      if (LEN_BASE[mid] <= len) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  };

  const findDistCode = (dist: number): number => {
    let lo = 0;
    let hi = 29;
    while (lo < hi) {
      const mid = (lo + hi + 1) >>> 1;
      if (DIST_BASE[mid] <= dist) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  };

  writeBitsLsb(1, 1);
  writeBitsLsb(1, 2);

  const n = src.length;
  const HASH_BITS = 15;
  const HASH_MASK = (1 << HASH_BITS) - 1;
  const head = new Int32Array(1 << HASH_BITS);
  head.fill(-1);
  const prev = new Int32Array(Math.min(n, 32768) || 1);
  prev.fill(-1);

  const hash3 = (p: number) =>
    (((src[p] << 10) ^ (src[p + 1] << 5) ^ src[p + 2]) * 0x9e37) & HASH_MASK;

  let pos = 0;
  while (pos < n) {
    let bestLen = 0;
    let bestDist = 0;
    if (pos + 3 <= n) {
      const h = hash3(pos);
      let cand = head[h];
      head[h] = pos;
      prev[pos & 32767] = cand;
      const minPos = Math.max(0, pos - 32768);
      const maxMatch = Math.min(258, n - pos);
      let chain = 0;
      while (cand >= minPos && chain < 48) {
        chain++;
        if (src[cand + bestLen] === src[pos + bestLen] && src[cand] === src[pos]) {
          let mLen = 0;
          while (mLen < maxMatch && src[cand + mLen] === src[pos + mLen]) {
            mLen++;
          }
          if (mLen >= 3 && mLen > bestLen && (mLen >= 4 || pos - cand <= 4096)) {
            bestLen = mLen;
            bestDist = pos - cand;
            if (bestLen === maxMatch) break;
          }
        }
        const nextCand = prev[cand & 32767];
        if (nextCand >= cand) break;
        cand = nextCand;
      }
    }

    if (bestLen >= 3) {
      const lIdx = findLenCode(bestLen);
      writeFixedSym(257 + lIdx);
      const lExtra = LEN_EXTRA[lIdx];
      if (lExtra > 0) writeBitsLsb(bestLen - LEN_BASE[lIdx], lExtra);
      const dIdx = findDistCode(bestDist);
      writeCodeMsb(dIdx, 5);
      const dExtra = DIST_EXTRA[dIdx];
      if (dExtra > 0) writeBitsLsb(bestDist - DIST_BASE[dIdx], dExtra);
      for (let step = 1; step < bestLen; step++) {
        const adv = pos + step;
        if (adv + 3 <= n) {
          const hAdv = hash3(adv);
          prev[adv & 32767] = head[hAdv];
          head[hAdv] = adv;
        }
      }
      pos += bestLen;
    } else {
      writeFixedSym(src[pos]);
      pos++;
    }
  }

  writeFixedSym(256);
  if (bitCount > 0) out.push(bitBuf);
  return Uint8Array.from(out);
}

interface IHuffmanTable {
  counts: Uint16Array;
  symbols: Uint16Array;
}

function buildHuffman(lengths: Uint8Array): IHuffmanTable {
  const counts = new Uint16Array(16);
  for (let i = 0; i < lengths.length; i++) {
    if (lengths[i] > 0) counts[lengths[i]]++;
  }
  const offsets = new Uint16Array(16);
  let sum = 0;
  for (let bits = 1; bits <= 15; bits++) {
    offsets[bits] = sum;
    sum += counts[bits];
  }
  const symbols = new Uint16Array(lengths.length);
  for (let sym = 0; sym < lengths.length; sym++) {
    const len = lengths[sym];
    if (len > 0) symbols[offsets[len]++] = sym;
  }
  return { counts, symbols };
}

export function inflateRawSyncPure(src: Uint8Array): Uint8Array {
  let bitPos = 0;
  const readBits = (n: number): number => {
    let val = 0;
    for (let i = 0; i < n; i++) {
      const byteIdx = bitPos >>> 3;
      const bitIdx = bitPos & 7;
      if (byteIdx < src.length) {
        val |= ((src[byteIdx] >>> bitIdx) & 1) << i;
      }
      bitPos++;
    }
    return val;
  };
  const decodeSym = (tbl: IHuffmanTable): number => {
    let code = 0;
    let first = 0;
    let index = 0;
    for (let len = 1; len <= 15; len++) {
      code |= readBits(1);
      const count = tbl.counts[len];
      if (code - count < first) {
        return tbl.symbols[index + (code - first)];
      }
      index += count;
      first = (first + count) << 1;
      code <<= 1;
    }
    return 0;
  };

  const out: number[] = [];
  let bfinal = 0;

  while (!bfinal && (bitPos >>> 3) <= src.length) {
    if ((bitPos >>> 3) >= src.length) break;
    bfinal = readBits(1);
    const btype = readBits(2);

    if (btype === 0) {
      bitPos = (bitPos + 7) & ~7;
      const bytePos = bitPos >>> 3;
      if (bytePos + 4 > src.length) break;
      const len = src[bytePos] | (src[bytePos + 1] << 8);
      bitPos = (bytePos + 4) * 8;
      for (let k = 0; k < len && bytePos + 4 + k < src.length; k++) {
        out.push(src[bytePos + 4 + k]);
      }
      bitPos += len * 8;
    } else if (btype === 1 || btype === 2) {
      let litTbl: IHuffmanTable;
      let distTbl: IHuffmanTable;
      if (btype === 1) {
        litTbl = buildHuffman(FIXED_LIT_LENGTHS);
        distTbl = buildHuffman(FIXED_DIST_LENGTHS);
      } else {
        const hlit = readBits(5) + 257;
        const hdist = readBits(5) + 1;
        const hclen = readBits(4) + 4;
        const clLens = new Uint8Array(19);
        for (let i = 0; i < hclen; i++) {
          clLens[CL_ORDER[i]] = readBits(3);
        }
        const clTbl = buildHuffman(clLens);
        const allLens = new Uint8Array(hlit + hdist);
        let idx = 0;
        while (idx < hlit + hdist) {
          const sym = decodeSym(clTbl);
          if (sym < 16) {
            allLens[idx++] = sym;
          } else if (sym === 16) {
            const repeat = readBits(2) + 3;
            const prevVal = idx > 0 ? allLens[idx - 1] : 0;
            for (let r = 0; r < repeat && idx < allLens.length; r++) allLens[idx++] = prevVal;
          } else if (sym === 17) {
            const repeat = readBits(3) + 3;
            for (let r = 0; r < repeat && idx < allLens.length; r++) allLens[idx++] = 0;
          } else {
            const repeat = readBits(7) + 11;
            for (let r = 0; r < repeat && idx < allLens.length; r++) allLens[idx++] = 0;
          }
        }
        litTbl = buildHuffman(allLens.subarray(0, hlit));
        distTbl = buildHuffman(allLens.subarray(hlit));
      }

      while (true) {
        const sym = decodeSym(litTbl);
        if (sym < 256) {
          out.push(sym);
        } else if (sym === 256) {
          break;
        } else {
          const lenIdx = sym - 257;
          const length = (LEN_BASE[lenIdx] ?? 3) + readBits(LEN_EXTRA[lenIdx] ?? 0);
          const distSym = decodeSym(distTbl);
          const dist = (DIST_BASE[distSym] ?? 1) + readBits(DIST_EXTRA[distSym] ?? 0);
          const startIdx = out.length - dist;
          for (let k = 0; k < length; k++) {
            out.push(out[startIdx + k] ?? 0);
          }
        }
      }
    } else {
      break;
    }
  }

  return new Uint8Array(out);
}

export interface IZipFileEntry {
  name: string;
  content: string | Uint8Array;
}

export function packZipSync(files: IZipFileEntry[]): Uint8Array {
  const encoder = new TextEncoder();
  const entries = files.map((f) => {
    const nameBytes = encoder.encode(f.name);
    const dataBytes = typeof f.content === 'string' ? encoder.encode(f.content) : f.content;
    const isMedia = /\.(?:png|jpe?g|gif|webp)$/i.test(f.name);
    let payloadBytes = dataBytes;
    let method = 0;
    if (!isMedia && dataBytes.length >= 48) {
      const deflated = deflateRawSyncPure(dataBytes);
      if (deflated.length < dataBytes.length) {
        payloadBytes = deflated;
        method = 8;
      }
    }
    return {
      nameBytes,
      dataBytes,
      payloadBytes,
      method,
      crc: crc32Bytes(dataBytes),
      offset: 0,
    };
  });

  let localTotal = 0;
  for (const e of entries) {
    e.offset = localTotal;
    localTotal += 30 + e.nameBytes.length + e.payloadBytes.length;
  }

  let centralTotal = 0;
  for (const e of entries) {
    centralTotal += 46 + e.nameBytes.length;
  }

  const out = new Uint8Array(localTotal + centralTotal + 22);
  const view = new DataView(out.buffer);
  let pos = 0;

  for (const e of entries) {
    view.setUint32(pos, 0x04034b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 0x0800, true);
    view.setUint16(pos + 8, e.method, true);
    view.setUint16(pos + 10, 0, true);
    view.setUint16(pos + 12, 0x5821, true);
    view.setUint32(pos + 14, e.crc, true);
    view.setUint32(pos + 18, e.payloadBytes.length, true);
    view.setUint32(pos + 22, e.dataBytes.length, true);
    view.setUint16(pos + 26, e.nameBytes.length, true);
    view.setUint16(pos + 28, 0, true);
    pos += 30;
    out.set(e.nameBytes, pos);
    pos += e.nameBytes.length;
    out.set(e.payloadBytes, pos);
    pos += e.payloadBytes.length;
  }

  const centralDirOffset = pos;
  for (const e of entries) {
    view.setUint32(pos, 0x02014b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 20, true);
    view.setUint16(pos + 8, 0x0800, true);
    view.setUint16(pos + 10, e.method, true);
    view.setUint16(pos + 12, 0, true);
    view.setUint16(pos + 14, 0x5821, true);
    view.setUint32(pos + 16, e.crc, true);
    view.setUint32(pos + 20, e.payloadBytes.length, true);
    view.setUint32(pos + 24, e.dataBytes.length, true);
    view.setUint16(pos + 28, e.nameBytes.length, true);
    view.setUint16(pos + 30, 0, true);
    view.setUint16(pos + 32, 0, true);
    view.setUint16(pos + 34, 0, true);
    view.setUint16(pos + 36, 0, true);
    view.setUint32(pos + 38, 0, true);
    view.setUint32(pos + 42, e.offset, true);
    pos += 46;
    out.set(e.nameBytes, pos);
    pos += e.nameBytes.length;
  }

  view.setUint32(pos, 0x06054b50, true);
  view.setUint16(pos + 4, 0, true);
  view.setUint16(pos + 6, 0, true);
  view.setUint16(pos + 8, entries.length, true);
  view.setUint16(pos + 10, entries.length, true);
  view.setUint32(pos + 12, centralTotal, true);
  view.setUint32(pos + 16, centralDirOffset, true);
  view.setUint16(pos + 20, 0, true);

  return out;
}

export function unpackZipSync(zipBytes: Uint8Array): Map<string, Uint8Array> {
  if (zipBytes.length < 22) {
    throw new Error('[UniverSlides] Invalid PPTX archive: file too small to be a ZIP container.');
  }
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  if (view.getUint32(0, true) !== 0x04034b50) {
    throw new Error('[UniverSlides] Invalid PPTX archive: missing PK\\x03\\x04 ZIP header.');
  }

  let eocdOffset = -1;
  const minEocd = Math.max(0, zipBytes.length - 65557);
  for (let i = zipBytes.length - 22; i >= minEocd; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset < 0) {
    throw new Error('[UniverSlides] Corrupt PPTX archive: missing ZIP End of Central Directory.');
  }

  const totalEntries = view.getUint16(eocdOffset + 10, true);
  let cdPos = view.getUint32(eocdOffset + 16, true);
  const decoder = new TextDecoder('utf-8');
  const files = new Map<string, Uint8Array>();

  for (let idx = 0; idx < totalEntries && cdPos + 46 <= zipBytes.length; idx++) {
    if (view.getUint32(cdPos, true) !== 0x02014b50) break;
    const method = view.getUint16(cdPos + 10, true);
    const compSize = view.getUint32(cdPos + 20, true);
    const nameLen = view.getUint16(cdPos + 28, true);
    const extraLen = view.getUint16(cdPos + 30, true);
    const commentLen = view.getUint16(cdPos + 32, true);
    const localHeaderOffset = view.getUint32(cdPos + 42, true);

    const rawName = decoder.decode(zipBytes.subarray(cdPos + 46, cdPos + 46 + nameLen));
    const normName = rawName.replace(/^\/+/, '').replace(/\\/g, '/');
    cdPos += 46 + nameLen + extraLen + commentLen;

    if (normName.endsWith('/')) continue;
    if (localHeaderOffset + 30 > zipBytes.length) continue;

    const lNameLen = view.getUint16(localHeaderOffset + 26, true);
    const lExtraLen = view.getUint16(localHeaderOffset + 28, true);
    const dataStart = localHeaderOffset + 30 + lNameLen + lExtraLen;
    const compSlice = zipBytes.subarray(dataStart, dataStart + compSize);

    if (method === 0) {
      files.set(normName, new Uint8Array(compSlice));
    } else if (method === 8) {
      files.set(normName, inflateRawSyncPure(compSlice));
    } else {
      throw new Error(`[UniverSlides] Unsupported ZIP compression method ${method} in "${normName}".`);
    }
  }

  return files;
}
