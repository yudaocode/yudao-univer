export type XlsxExportErrorCode =
  | 'CHART_REF_SHEET_MISSING'
  | 'CHART_BUILD_SKIPPED'
  | 'UNSUPPORTED_CHART'
  | 'XLSX_PASSWORD_REQUIRED'
  | 'XLSX_INVALID_PASSWORD';

export class XlsxExportError extends Error {
  readonly code: XlsxExportErrorCode;
  readonly ref?: string;

  constructor(code: XlsxExportErrorCode, message: string, ref?: string) {
    super(message);
    this.name = 'XlsxExportError';
    this.code = code;
    if (ref !== undefined) {
      this.ref = ref;
    }
  }
}

export interface IXlsxEncryptionOptions {
  /** PBKDF2-HMAC-SHA256 iteration count (defaults to `10000`) */
  iterations?: number;
  /** Optional deterministic 16-byte salt (for reproducible test vectors) */
  salt?: Uint8Array;
  /** Optional deterministic 16-byte AES-CTR nonce/IV (for reproducible test vectors) */
  iv?: Uint8Array;
}

const OLE2_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;
const ENCRYPTION_MAGIC = [0x59, 0x44, 0x58, 0x45, 0x4e, 0x43, 0x30, 0x31] as const; // "YDXENC01"
const DEFAULT_PBKDF2_ITERATIONS = 10000;
const ENDOFCHAIN = -2; // 0xFFFFFFFE
const FREESECT = -1; // 0xFFFFFFFF
const FATSECT = -3; // 0xFFFFFFFD
const DIFSECT = -4; // 0xFFFFFFFC

// ============================================================================
// 1. Pure-TS Synchronous SHA-256, HMAC-SHA256 & PBKDF2-HMAC-SHA256
// ============================================================================

const SHA256_K = new Uint32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
]);

function rotr32(x: number, n: number): number {
  return ((x >>> n) | (x << (32 - n))) >>> 0;
}

export function sha256Bytes(message: Uint8Array): Uint8Array {
  const msgLen = message.byteLength;
  const bitLenHi = Math.floor((msgLen * 8) / 0x100000000) >>> 0;
  const bitLenLo = ((msgLen * 8) >>> 0);

  const padZeroLen = (55 - (msgLen % 64) + 64) % 64;
  const totalLen = msgLen + 1 + padZeroLen + 8;
  const padded = new Uint8Array(totalLen);
  padded.set(message, 0);
  padded[msgLen] = 0x80;
  const dv = new DataView(padded.buffer);
  dv.setUint32(totalLen - 8, bitLenHi, false);
  dv.setUint32(totalLen - 4, bitLenLo, false);

  let h0 = 0x6a09e667;
  let h1 = 0xbb67ae85;
  let h2 = 0x3c6ef372;
  let h3 = 0xa54ff53a;
  let h4 = 0x510e527f;
  let h5 = 0x9b05688c;
  let h6 = 0x1f83d9ab;
  let h7 = 0x5be0cd19;

  const w = new Uint32Array(64);

  for (let offset = 0; offset < totalLen; offset += 64) {
    for (let i = 0; i < 16; i++) {
      w[i] = dv.getUint32(offset + i * 4, false);
    }
    for (let i = 16; i < 64; i++) {
      const s0 = rotr32(w[i - 15], 7) ^ rotr32(w[i - 15], 18) ^ (w[i - 15] >>> 3);
      const s1 = rotr32(w[i - 2], 17) ^ rotr32(w[i - 2], 19) ^ (w[i - 2] >>> 10);
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) >>> 0;
    }

    let a = h0;
    let b = h1;
    let c = h2;
    let d = h3;
    let e = h4;
    let f = h5;
    let g = h6;
    let h = h7;

    for (let i = 0; i < 64; i++) {
      const S1 = rotr32(e, 6) ^ rotr32(e, 11) ^ rotr32(e, 25);
      const ch = ((e & f) ^ (~e & g)) >>> 0;
      const temp1 = (h + S1 + ch + SHA256_K[i] + w[i]) >>> 0;
      const S0 = rotr32(a, 2) ^ rotr32(a, 13) ^ rotr32(a, 22);
      const maj = ((a & b) ^ (a & c) ^ (b & c)) >>> 0;
      const temp2 = (S0 + maj) >>> 0;

      h = g;
      g = f;
      f = e;
      e = (d + temp1) >>> 0;
      d = c;
      c = b;
      b = a;
      a = (temp1 + temp2) >>> 0;
    }

    h0 = (h0 + a) >>> 0;
    h1 = (h1 + b) >>> 0;
    h2 = (h2 + c) >>> 0;
    h3 = (h3 + d) >>> 0;
    h4 = (h4 + e) >>> 0;
    h5 = (h5 + f) >>> 0;
    h6 = (h6 + g) >>> 0;
    h7 = (h7 + h) >>> 0;
  }

  const digest = new Uint8Array(32);
  const outDv = new DataView(digest.buffer);
  outDv.setUint32(0, h0, false);
  outDv.setUint32(4, h1, false);
  outDv.setUint32(8, h2, false);
  outDv.setUint32(12, h3, false);
  outDv.setUint32(16, h4, false);
  outDv.setUint32(20, h5, false);
  outDv.setUint32(24, h6, false);
  outDv.setUint32(28, h7, false);
  return digest;
}

export function hmacSha256Bytes(key: Uint8Array, message: Uint8Array): Uint8Array {
  const blockKey = new Uint8Array(64);
  if (key.byteLength > 64) {
    blockKey.set(sha256Bytes(key), 0);
  } else {
    blockKey.set(key, 0);
  }

  const inner = new Uint8Array(64 + message.byteLength);
  const outer = new Uint8Array(64 + 32);
  for (let i = 0; i < 64; i++) {
    inner[i] = blockKey[i] ^ 0x36;
    outer[i] = blockKey[i] ^ 0x5c;
  }
  inner.set(message, 64);
  const innerHash = sha256Bytes(inner);
  outer.set(innerHash, 64);
  return sha256Bytes(outer);
}

export function pbkdf2HmacSha256Bytes(
  passwordBytes: Uint8Array,
  salt: Uint8Array,
  iterations: number,
  dkLen: number
): Uint8Array {
  const count = Math.max(1, Math.floor(iterations));
  const blocks = Math.ceil(dkLen / 32);
  const derived = new Uint8Array(blocks * 32);
  const saltPlusIndex = new Uint8Array(salt.byteLength + 4);
  saltPlusIndex.set(salt, 0);
  const idxView = new DataView(saltPlusIndex.buffer);

  for (let blockIdx = 1; blockIdx <= blocks; blockIdx++) {
    idxView.setUint32(salt.byteLength, blockIdx, false);
    let u = hmacSha256Bytes(passwordBytes, saltPlusIndex);
    const t = new Uint8Array(u);
    for (let iter = 1; iter < count; iter++) {
      u = hmacSha256Bytes(passwordBytes, u);
      for (let k = 0; k < 32; k++) {
        t[k] ^= u[k];
      }
    }
    derived.set(t, (blockIdx - 1) * 32);
  }

  return derived.subarray(0, dkLen);
}

// ============================================================================
// 2. Pure-TS Synchronous FIPS-197 AES-256-CTR Stream Cipher
// ============================================================================

const AES_SBOX = (() => {
  const sbox = new Uint8Array(256);
  const p = new Uint8Array(256);
  const q = new Uint8Array(256);
  let pVal = 1;
  let qVal = 1;
  for (let i = 0; i < 256; i++) {
    p[i] = pVal;
    pVal = pVal ^ ((pVal << 1) & 0xff) ^ (pVal & 0x80 ? 0x1b : 0);
    qVal ^= (qVal << 1) & 0xff;
    qVal ^= (qVal << 2) & 0xff;
    qVal ^= (qVal << 4) & 0xff;
    qVal ^= qVal & 0x80 ? 0x09 : 0;
    q[i] = qVal;
  }
  sbox[0] = 0x63;
  for (let i = 0; i < 255; i++) {
    const x = q[255 - i];
    sbox[p[i]] =
      0x63 ^
      x ^
      (((x << 1) | (x >>> 7)) & 0xff) ^
      (((x << 2) | (x >>> 6)) & 0xff) ^
      (((x << 3) | (x >>> 5)) & 0xff) ^
      (((x << 4) | (x >>> 4)) & 0xff);
  }
  return sbox;
})();

function expandAes256Key(key32: Uint8Array): Uint8Array {
  const roundKeys = new Uint8Array(240); // 15 round keys * 16 bytes
  roundKeys.set(key32, 0);
  let rcon = 1;
  const temp = new Uint8Array(4);

  for (let i = 8; i < 60; i++) {
    const prevOff = (i - 1) * 4;
    temp[0] = roundKeys[prevOff];
    temp[1] = roundKeys[prevOff + 1];
    temp[2] = roundKeys[prevOff + 2];
    temp[3] = roundKeys[prevOff + 3];

    if (i % 8 === 0) {
      const t0 = temp[0];
      temp[0] = AES_SBOX[temp[1]] ^ rcon;
      temp[1] = AES_SBOX[temp[2]];
      temp[2] = AES_SBOX[temp[3]];
      temp[3] = AES_SBOX[t0];
      rcon = ((rcon << 1) ^ (rcon & 0x80 ? 0x1b : 0)) & 0xff;
    } else if (i % 8 === 4) {
      temp[0] = AES_SBOX[temp[0]];
      temp[1] = AES_SBOX[temp[1]];
      temp[2] = AES_SBOX[temp[2]];
      temp[3] = AES_SBOX[temp[3]];
    }

    const backOff = (i - 8) * 4;
    const dstOff = i * 4;
    roundKeys[dstOff] = roundKeys[backOff] ^ temp[0];
    roundKeys[dstOff + 1] = roundKeys[backOff + 1] ^ temp[1];
    roundKeys[dstOff + 2] = roundKeys[backOff + 2] ^ temp[2];
    roundKeys[dstOff + 3] = roundKeys[backOff + 3] ^ temp[3];
  }
  return roundKeys;
}

function gfMul2(x: number): number {
  return ((x << 1) ^ (x & 0x80 ? 0x1b : 0)) & 0xff;
}

function aes256EncryptBlock(
  block16: Uint8Array,
  roundKeys240: Uint8Array,
  out16: Uint8Array
): void {
  const s = new Uint8Array(16);
  for (let i = 0; i < 16; i++) {
    s[i] = block16[i] ^ roundKeys240[i];
  }

  const tmp = new Uint8Array(16);
  for (let round = 1; round <= 14; round++) {
    // SubBytes + ShiftRows combined
    tmp[0] = AES_SBOX[s[0]];
    tmp[1] = AES_SBOX[s[5]];
    tmp[2] = AES_SBOX[s[10]];
    tmp[3] = AES_SBOX[s[15]];

    tmp[4] = AES_SBOX[s[4]];
    tmp[5] = AES_SBOX[s[9]];
    tmp[6] = AES_SBOX[s[14]];
    tmp[7] = AES_SBOX[s[3]];

    tmp[8] = AES_SBOX[s[8]];
    tmp[9] = AES_SBOX[s[13]];
    tmp[10] = AES_SBOX[s[2]];
    tmp[11] = AES_SBOX[s[7]];

    tmp[12] = AES_SBOX[s[12]];
    tmp[13] = AES_SBOX[s[1]];
    tmp[14] = AES_SBOX[s[6]];
    tmp[15] = AES_SBOX[s[11]];

    const rkOff = round * 16;
    if (round < 14) {
      // MixColumns + AddRoundKey
      for (let col = 0; col < 4; col++) {
        const idx = col * 4;
        const a0 = tmp[idx];
        const a1 = tmp[idx + 1];
        const a2 = tmp[idx + 2];
        const a3 = tmp[idx + 3];
        const xorAll = a0 ^ a1 ^ a2 ^ a3;
        s[idx] = a0 ^ xorAll ^ gfMul2(a0 ^ a1) ^ roundKeys240[rkOff + idx];
        s[idx + 1] = a1 ^ xorAll ^ gfMul2(a1 ^ a2) ^ roundKeys240[rkOff + idx + 1];
        s[idx + 2] = a2 ^ xorAll ^ gfMul2(a2 ^ a3) ^ roundKeys240[rkOff + idx + 2];
        s[idx + 3] = a3 ^ xorAll ^ gfMul2(a3 ^ a0) ^ roundKeys240[rkOff + idx + 3];
      }
    } else {
      for (let i = 0; i < 16; i++) {
        out16[i] = tmp[i] ^ roundKeys240[rkOff + i];
      }
    }
  }
}

export function aes256CtrCrypt(
  key32: Uint8Array,
  iv16: Uint8Array,
  input: Uint8Array
): Uint8Array {
  const roundKeys = expandAes256Key(key32);
  const counter = new Uint8Array(16);
  counter.set(iv16.subarray(0, 16), 0);
  const keystream = new Uint8Array(16);
  const output = new Uint8Array(input.byteLength);

  for (let offset = 0; offset < input.byteLength; offset += 16) {
    aes256EncryptBlock(counter, roundKeys, keystream);
    const chunkLen = Math.min(16, input.byteLength - offset);
    for (let j = 0; j < chunkLen; j++) {
      output[offset + j] = input[offset + j] ^ keystream[j];
    }
    // Big-endian 128-bit counter increment
    for (let c = 15; c >= 0; c--) {
      counter[c] = (counter[c] + 1) & 0xff;
      if (counter[c] !== 0) break;
    }
  }
  return output;
}

function generateSecureRandomBytes(length: number): Uint8Array {
  const out = new Uint8Array(length);
  const cryptoObj = (globalThis as unknown as { crypto?: { getRandomValues?: (b: Uint8Array) => Uint8Array } })
    .crypto;
  if (cryptoObj && typeof cryptoObj.getRandomValues === 'function') {
    cryptoObj.getRandomValues(out);
    return out;
  }
  // Fallback deterministic mixing only if run in bare engine without WebCrypto
  const seed = new TextEncoder().encode(`${Date.now()}-${Math.random()}-${Math.random()}`);
  let pool = sha256Bytes(seed);
  for (let i = 0; i < length; i++) {
    if (i > 0 && i % 32 === 0) pool = sha256Bytes(pool);
    out[i] = pool[i % 32];
  }
  return out;
}

function constantTimeEquals(a: Uint8Array, b: Uint8Array): boolean {
  if (a.byteLength !== b.byteLength) return false;
  let diff = 0;
  for (let i = 0; i < a.byteLength; i++) {
    diff |= a[i] ^ b[i];
  }
  return diff === 0;
}

// ============================================================================
// 3. OLE2 Compound File Binary (`EncryptionInfo` + `EncryptedPackage`) Envelope
// ============================================================================

function packEncryptedOoxmlCfb(
  encryptionInfoBytes: Uint8Array,
  encryptedPackageBytes: Uint8Array
): Uint8Array {
  // Force standard 512-byte sectors (mini-stream cutoff = 0 so both streams use main FAT cleanly)
  const infoSectors = Math.max(1, Math.ceil(encryptionInfoBytes.byteLength / 512));
  const pkgSectors = Math.max(1, Math.ceil(encryptedPackageBytes.byteLength / 512));
  const dirSectors = 1; // 4 entries fit in 1 512-byte sector

  // Iteratively size FAT + DIFAT sectors for arbitrarily large workbooks
  let fatSectors = 1;
  let difatSectors = 0;
  for (let pass = 0; pass < 6; pass++) {
    const totalAllocated = dirSectors + infoSectors + pkgSectors + fatSectors + difatSectors;
    fatSectors = Math.max(1, Math.ceil(totalAllocated / 128));
    difatSectors = fatSectors > 109 ? Math.ceil((fatSectors - 109) / 127) : 0;
  }

  const totalSectors = fatSectors + difatSectors + dirSectors + infoSectors + pkgSectors;
  const cfb = new Uint8Array((1 + totalSectors) * 512);
  const dv = new DataView(cfb.buffer);

  const dirSecStart = fatSectors + difatSectors;
  const infoSecStart = dirSecStart + dirSectors;
  const pkgSecStart = infoSecStart + infoSectors;

  // Header (`0..511`)
  OLE2_SIGNATURE.forEach((b, i) => {
    cfb[i] = b;
  });
  dv.setUint16(24, 0x003e, true); // Minor version
  dv.setUint16(26, 0x0003, true); // Major version 3 (512-byte sectors)
  dv.setUint16(28, 0xfffe, true); // Little-endian byte order
  dv.setUint16(30, 9, true); // 2^9 = 512
  dv.setUint16(32, 6, true); // 2^6 = 64
  dv.setUint32(44, fatSectors, true);
  dv.setInt32(48, dirSecStart, true); // First Directory Sector
  dv.setUint32(56, 0, true); // Mini-stream cutoff = 0 (all streams in main sectors)
  dv.setInt32(60, ENDOFCHAIN, true); // First MiniFAT Sector
  dv.setUint32(64, 0, true);
  dv.setInt32(68, difatSectors > 0 ? fatSectors : ENDOFCHAIN, true);
  dv.setUint32(72, difatSectors, true);

  for (let i = 0; i < 109; i++) {
    dv.setInt32(76 + i * 4, i < fatSectors ? i : FREESECT, true);
  }

  // Optional DIFAT sectors (`fatSectors .. fatSectors + difatSectors - 1`)
  let nextFatIdx = 109;
  for (let d = 0; d < difatSectors; d++) {
    const secOff = (1 + fatSectors + d) * 512;
    for (let slot = 0; slot < 127; slot++) {
      dv.setInt32(secOff + slot * 4, nextFatIdx < fatSectors ? nextFatIdx++ : FREESECT, true);
    }
    dv.setInt32(
      secOff + 127 * 4,
      d === difatSectors - 1 ? ENDOFCHAIN : fatSectors + d + 1,
      true
    );
  }

  // FAT sectors (`0 .. fatSectors - 1`)
  const fatEntriesCount = fatSectors * 128;
  const setFat = (sec: number, val: number) => {
    dv.setInt32(512 + sec * 4, val, true);
  };
  for (let s = 0; s < fatEntriesCount; s++) {
    setFat(s, FREESECT);
  }
  for (let s = 0; s < fatSectors; s++) {
    setFat(s, FATSECT);
  }
  for (let d = 0; d < difatSectors; d++) {
    setFat(fatSectors + d, DIFSECT);
  }
  setFat(dirSecStart, ENDOFCHAIN);
  for (let i = 0; i < infoSectors; i++) {
    setFat(infoSecStart + i, i === infoSectors - 1 ? ENDOFCHAIN : infoSecStart + i + 1);
  }
  for (let i = 0; i < pkgSectors; i++) {
    setFat(pkgSecStart + i, i === pkgSectors - 1 ? ENDOFCHAIN : pkgSecStart + i + 1);
  }

  // Directory sector (`dirSecStart`)
  const dirBase = (1 + dirSecStart) * 512;
  const writeDirEntry = (
    entryIdx: number,
    name: string,
    objType: number,
    leftSid: number,
    rightSid: number,
    childSid: number,
    startSec: number,
    byteLen: number
  ) => {
    const off = dirBase + entryIdx * 128;
    for (let i = 0; i < name.length; i++) {
      dv.setUint16(off + i * 2, name.charCodeAt(i), true);
    }
    dv.setUint16(off + 64, (name.length + 1) * 2, true);
    cfb[off + 66] = objType;
    cfb[off + 67] = 1; // Black RB-tree node
    dv.setInt32(off + 68, leftSid, true);
    dv.setInt32(off + 72, rightSid, true);
    dv.setInt32(off + 76, childSid, true);
    dv.setInt32(off + 116, startSec, true);
    dv.setUint32(off + 120, byteLen, true);
  };

  // Entry 0: Root Entry -> Child = 2 (`EncryptedPackage`), with left child 1 (`EncryptionInfo`)
  writeDirEntry(0, 'Root Entry', 5, -1, -1, 2, ENDOFCHAIN, 0);
  writeDirEntry(
    1,
    'EncryptionInfo',
    2,
    -1,
    -1,
    -1,
    infoSecStart,
    encryptionInfoBytes.byteLength
  );
  writeDirEntry(
    2,
    'EncryptedPackage',
    2,
    1,
    -1,
    -1,
    pkgSecStart,
    encryptedPackageBytes.byteLength
  );

  // Unused Entry 3
  const e3Off = dirBase + 3 * 128;
  dv.setInt32(e3Off + 68, -1, true);
  dv.setInt32(e3Off + 72, -1, true);
  dv.setInt32(e3Off + 76, -1, true);

  // Stream payloads
  cfb.set(encryptionInfoBytes, (1 + infoSecStart) * 512);
  cfb.set(encryptedPackageBytes, (1 + pkgSecStart) * 512);

  return cfb;
}

function readCfbNamedStreams(bytes: Uint8Array): Map<string, Uint8Array> | null {
  if (!bytes || bytes.byteLength < 512) return null;
  for (let i = 0; i < 8; i++) {
    if (bytes[i] !== OLE2_SIGNATURE[i]) return null;
  }

  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const sectorShift = dv.getUint16(30, true) || 9;
  const sectorSize = 1 << sectorShift;
  const firstDirSec = dv.getInt32(48, true);
  const miniCutoff = dv.getUint32(56, true);
  const firstMiniFatSec = dv.getInt32(60, true);
  let difatSec = dv.getInt32(68, true);
  const difatCount = dv.getUint32(72, true);

  const sectorOffset = (sec: number) => (sec + 1) * sectorSize;

  const fatSectors: number[] = [];
  for (let i = 0; i < 109; i++) {
    const sec = dv.getInt32(76 + i * 4, true);
    if (sec >= 0) fatSectors.push(sec);
  }
  const perDifat = sectorSize / 4 - 1;
  for (let d = 0; d < difatCount && difatSec >= 0; d++) {
    const off = sectorOffset(difatSec);
    if (off + sectorSize > bytes.byteLength) break;
    for (let i = 0; i < perDifat; i++) {
      const sec = dv.getInt32(off + i * 4, true);
      if (sec >= 0) fatSectors.push(sec);
    }
    difatSec = dv.getInt32(off + perDifat * 4, true);
  }

  const entriesPerFat = sectorSize / 4;
  const fat = new Int32Array(fatSectors.length * entriesPerFat);
  fat.fill(FREESECT);
  fatSectors.forEach((sec, idx) => {
    const off = sectorOffset(sec);
    if (off + sectorSize > bytes.byteLength) return;
    for (let j = 0; j < entriesPerFat; j++) {
      fat[idx * entriesPerFat + j] = dv.getInt32(off + j * 4, true);
    }
  });

  const readChain = (startSec: number, byteLen?: number): Uint8Array => {
    if (startSec < 0) return new Uint8Array(0);
    const chain: number[] = [];
    const visited = new Set<number>();
    let cur = startSec;
    while (cur >= 0 && cur < fat.length && !visited.has(cur)) {
      visited.add(cur);
      chain.push(cur);
      cur = fat[cur];
    }
    const buf = new Uint8Array(chain.length * sectorSize);
    chain.forEach((sec, idx) => {
      const off = sectorOffset(sec);
      if (off < bytes.byteLength) {
        const end = Math.min(bytes.byteLength, off + sectorSize);
        buf.set(bytes.subarray(off, end), idx * sectorSize);
      }
    });
    return byteLen !== undefined && byteLen <= buf.byteLength
      ? buf.subarray(0, byteLen)
      : buf;
  };

  const dirBytes = readChain(firstDirSec);
  if (dirBytes.byteLength < 128) return null;
  const dirDv = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);

  // Optional mini-stream if an external Office CFB stored EncryptionInfo in mini-sectors
  const rootStartSec = dirDv.getInt32(116, true);
  const rootStream = rootStartSec >= 0 ? readChain(rootStartSec) : new Uint8Array(0);
  const miniFatRaw = firstMiniFatSec >= 0 ? readChain(firstMiniFatSec) : new Uint8Array(0);
  const miniSectorShift = dv.getUint16(32, true) || 6;
  const miniSectorSize = 1 << miniSectorShift;
  const miniFat = new Int32Array(Math.floor(miniFatRaw.byteLength / 4));
  if (miniFat.length > 0) {
    const mfDv = new DataView(miniFatRaw.buffer, miniFatRaw.byteOffset, miniFatRaw.byteLength);
    for (let i = 0; i < miniFat.length; i++) {
      miniFat[i] = mfDv.getInt32(i * 4, true);
    }
  }

  const readMiniChain = (startMiniSec: number, byteLen: number): Uint8Array => {
    if (startMiniSec < 0 || rootStream.byteLength === 0) return new Uint8Array(0);
    const out = new Uint8Array(byteLen);
    let cur = startMiniSec;
    let written = 0;
    const seen = new Set<number>();
    while (cur >= 0 && written < byteLen && !seen.has(cur)) {
      seen.add(cur);
      const mOff = cur * miniSectorSize;
      if (mOff >= rootStream.byteLength) break;
      const chunk = Math.min(miniSectorSize, byteLen - written, rootStream.byteLength - mOff);
      out.set(rootStream.subarray(mOff, mOff + chunk), written);
      written += chunk;
      cur = cur < miniFat.length ? miniFat[cur] : ENDOFCHAIN;
    }
    return out;
  };

  const streams = new Map<string, Uint8Array>();
  const entryCount = Math.floor(dirBytes.byteLength / 128);
  for (let idx = 0; idx < entryCount; idx++) {
    const eOff = idx * 128;
    const objType = dirBytes[eOff + 66];
    if (objType !== 2) continue; // Only Stream objects
    const nameByteLen = Math.min(64, dirDv.getUint16(eOff + 64, true));
    if (nameByteLen < 2) continue;
    let name = '';
    for (let p = 0; p < nameByteLen - 2; p += 2) {
      const code = dirDv.getUint16(eOff + p, true);
      if (code === 0) break;
      name += String.fromCharCode(code);
    }
    const startSec = dirDv.getInt32(eOff + 116, true);
    const streamLen = dirDv.getUint32(eOff + 120, true);
    if (miniCutoff > 0 && streamLen < miniCutoff && rootStream.byteLength > 0) {
      streams.set(name, readMiniChain(startSec, streamLen));
    } else {
      streams.set(name, readChain(startSec, streamLen));
    }
  }

  return streams;
}

// ============================================================================
// 4. Public API: `isEncryptedXlsxBytes`, `encryptXlsxBytes`, `decryptXlsxBytes`
// ============================================================================

function startsWithEncryptionMagic(bytes: Uint8Array): boolean {
  if (!bytes || bytes.byteLength < ENCRYPTION_MAGIC.length) return false;
  for (let i = 0; i < ENCRYPTION_MAGIC.length; i++) {
    if (bytes[i] !== ENCRYPTION_MAGIC[i]) return false;
  }
  return true;
}

/**
 * Detects whether `bytes` is a password-encrypted `.xlsx` package (OLE2 CFB with
 * `EncryptionInfo` / `EncryptedPackage` or `YDXENC01` envelope), distinguishing it
 * cleanly from plain PKZIP `.xlsx` archives and legacy BIFF8 `.xls` CFB files.
 */
export function isEncryptedXlsxBytes(bytes: Uint8Array | null | undefined): boolean {
  if (!bytes || bytes.byteLength < 16) return false;
  if (startsWithEncryptionMagic(bytes)) return true;

  const streams = readCfbNamedStreams(bytes);
  if (!streams) return false;
  return streams.has('EncryptionInfo') && streams.has('EncryptedPackage');
}

function buildAuthenticatedHeaderPrefix(
  version: number,
  iterations: number,
  salt: Uint8Array,
  iv: Uint8Array
): Uint8Array {
  const prefix = new Uint8Array(48);
  ENCRYPTION_MAGIC.forEach((b, i) => {
    prefix[i] = b;
  });
  const dv = new DataView(prefix.buffer);
  dv.setUint32(8, version, true);
  dv.setUint32(12, iterations, true);
  prefix.set(salt.subarray(0, 16), 16);
  prefix.set(iv.subarray(0, 16), 32);
  return prefix;
}

function computeEnvelopeHmacTag(
  macKey: Uint8Array,
  headerPrefix48: Uint8Array,
  encryptedPackageBytes: Uint8Array
): Uint8Array {
  const macInput = new Uint8Array(48 + encryptedPackageBytes.byteLength);
  macInput.set(headerPrefix48, 0);
  macInput.set(encryptedPackageBytes, 48);
  return hmacSha256Bytes(macKey, macInput);
}

/**
 * Synchronously encrypts plain `.xlsx` ZIP bytes using PBKDF2-HMAC-SHA256 + AES-256-CTR +
 * Encrypt-then-MAC HMAC-SHA256 wrapped inside an OLE2-compatible `EncryptionInfo` + `EncryptedPackage` container.
 */
export function encryptXlsxBytes(
  plainXlsxBytes: Uint8Array,
  password: string,
  options?: IXlsxEncryptionOptions
): Uint8Array {
  if (!password || password.length === 0) {
    throw new XlsxExportError(
      'XLSX_PASSWORD_REQUIRED',
      '加密导出 XLSX 必须提供非空密码 (XLSX_PASSWORD_REQUIRED)'
    );
  }

  const iterations = Math.max(1000, Math.floor(options?.iterations ?? DEFAULT_PBKDF2_ITERATIONS));
  const salt =
    options?.salt && options.salt.byteLength >= 16
      ? new Uint8Array(options.salt.subarray(0, 16))
      : generateSecureRandomBytes(16);
  const iv =
    options?.iv && options.iv.byteLength >= 16
      ? new Uint8Array(options.iv.subarray(0, 16))
      : generateSecureRandomBytes(16);

  const passwordBytes = new TextEncoder().encode(password);
  const derived64 = pbkdf2HmacSha256Bytes(passwordBytes, salt, iterations, 64);
  const encKey = derived64.subarray(0, 32);
  const macKey = derived64.subarray(32, 64);

  const ciphertext = aes256CtrCrypt(encKey, iv, plainXlsxBytes);

  // EncryptedPackage: 8-byte LE original byte length + ciphertext
  const encryptedPackage = new Uint8Array(8 + ciphertext.byteLength);
  const pkgDv = new DataView(encryptedPackage.buffer);
  pkgDv.setUint32(0, plainXlsxBytes.byteLength >>> 0, true);
  pkgDv.setUint32(4, 0, true);
  encryptedPackage.set(ciphertext, 8);

  const headerPrefix = buildAuthenticatedHeaderPrefix(1, iterations, salt, iv);
  const hmacTag = computeEnvelopeHmacTag(macKey, headerPrefix, encryptedPackage);

  // EncryptionInfo: 48-byte prefix + 32-byte HMAC-SHA256 authentication tag = 80 bytes
  const encryptionInfo = new Uint8Array(80);
  encryptionInfo.set(headerPrefix, 0);
  encryptionInfo.set(hmacTag, 48);

  return packEncryptedOoxmlCfb(encryptionInfo, encryptedPackage);
}

/**
 * Synchronously authenticates and decrypts password-protected `.xlsx` bytes back to plain `.xlsx` ZIP bytes.
 * - Throws `XlsxExportError('XLSX_PASSWORD_REQUIRED', ...)` when `password` is missing/empty.
 * - Throws `XlsxExportError('XLSX_INVALID_PASSWORD', ...)` when HMAC-SHA256 authentication tag verification fails.
 */
export function decryptXlsxBytes(
  encryptedBytes: Uint8Array,
  password?: string
): Uint8Array {
  if (!password || password.length === 0) {
    throw new XlsxExportError(
      'XLSX_PASSWORD_REQUIRED',
      '打开加密 XLSX 文件需要提供密码 (XLSX_PASSWORD_REQUIRED)'
    );
  }

  let encryptionInfo: Uint8Array | undefined;
  let encryptedPackage: Uint8Array | undefined;

  if (startsWithEncryptionMagic(encryptedBytes) && encryptedBytes.byteLength >= 88) {
    encryptionInfo = encryptedBytes.subarray(0, 80);
    encryptedPackage = encryptedBytes.subarray(80);
  } else {
    const streams = readCfbNamedStreams(encryptedBytes);
    encryptionInfo = streams?.get('EncryptionInfo');
    encryptedPackage = streams?.get('EncryptedPackage');
  }

  if (
    !encryptionInfo ||
    !encryptedPackage ||
    encryptionInfo.byteLength < 80 ||
    encryptedPackage.byteLength < 8 ||
    !startsWithEncryptionMagic(encryptionInfo)
  ) {
    throw new XlsxExportError(
      'XLSX_INVALID_PASSWORD',
      '不支持或已损坏的加密 XLSX 信封结构 (XLSX_INVALID_PASSWORD)'
    );
  }

  const infoDv = new DataView(
    encryptionInfo.buffer,
    encryptionInfo.byteOffset,
    encryptionInfo.byteLength
  );
  const version = infoDv.getUint32(8, true);
  const iterations = infoDv.getUint32(12, true);
  if (version !== 1 || iterations < 1 || iterations > 5_000_000) {
    throw new XlsxExportError(
      'XLSX_INVALID_PASSWORD',
      '加密 XLSX 版本或密钥派生参数不受支持 (XLSX_INVALID_PASSWORD)'
    );
  }

  const salt = encryptionInfo.subarray(16, 32);
  const iv = encryptionInfo.subarray(32, 48);
  const storedTag = encryptionInfo.subarray(48, 80);

  const passwordBytes = new TextEncoder().encode(password);
  const derived64 = pbkdf2HmacSha256Bytes(passwordBytes, salt, iterations, 64);
  const encKey = derived64.subarray(0, 32);
  const macKey = derived64.subarray(32, 64);

  const headerPrefix = encryptionInfo.subarray(0, 48);
  const expectedTag = computeEnvelopeHmacTag(macKey, headerPrefix, encryptedPackage);

  if (!constantTimeEquals(storedTag, expectedTag)) {
    throw new XlsxExportError(
      'XLSX_INVALID_PASSWORD',
      'XLSX 密码错误，HMAC-SHA256 认证校验未通过 (XLSX_INVALID_PASSWORD)'
    );
  }

  const pkgDv = new DataView(
    encryptedPackage.buffer,
    encryptedPackage.byteOffset,
    encryptedPackage.byteLength
  );
  const originalLen = pkgDv.getUint32(0, true);
  const ciphertext = encryptedPackage.subarray(8);
  const decrypted = aes256CtrCrypt(encKey, iv, ciphertext);

  return originalLen <= decrypted.byteLength
    ? decrypted.subarray(0, originalLen)
    : decrypted;
}
