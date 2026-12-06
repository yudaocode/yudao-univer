export type DocxCryptoErrorCode = 'DOCX_PASSWORD_REQUIRED' | 'DOCX_INVALID_PASSWORD';

export type DocxImportErrorCode =
  | 'INVALID_ZIP'
  | 'MISSING_DOCUMENT_XML'
  | 'DECOMPRESSION_UNSUPPORTED'
  | 'CORRUPT_ARCHIVE'
  | DocxCryptoErrorCode;

export class DocxImportError extends Error {
  readonly code: DocxImportErrorCode;

  constructor(code: DocxImportErrorCode, message: string) {
    super(message);
    this.name = 'DocxImportError';
    this.code = code;
  }
}

export const DocxEncryptionError = DocxImportError;

export interface IDocxEncryptionOptions {
  /** MS-OFFCRYPTO Agile key derivation spin count (defaults to `10000`) */
  spinCount?: number;
  /** Alias for `spinCount` */
  iterations?: number;
  /** Optional deterministic 16-byte `<keyData>` salt */
  keyDataSalt?: Uint8Array;
  /** Optional deterministic 16-byte `<p:encryptedKey>` salt */
  passwordSalt?: Uint8Array;
  /** Optional deterministic 32-byte AES-256 package key */
  secretKey?: Uint8Array;
}

const OLE2_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;
const DEFAULT_AGILE_SPIN_COUNT = 10000;
const AGILE_SEGMENT_BYTES = 4096;
const ENDOFCHAIN = -2; // 0xFFFFFFFE
const FREESECT = -1; // 0xFFFFFFFF
const FATSECT = -3; // 0xFFFFFFFD
const DIFSECT = -4; // 0xFFFFFFFC

// MS-OFFCRYPTO Section 2.3.4.11 - 2.3.4.14 standard Agile block keys
const BLOCK_KEY_VERIFIER_HASH_INPUT = new Uint8Array([
  0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79,
]);
const BLOCK_KEY_VERIFIER_HASH_VALUE = new Uint8Array([
  0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e,
]);
const BLOCK_KEY_ENCRYPTED_KEY_VALUE = new Uint8Array([
  0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6,
]);
const BLOCK_KEY_DATA_INTEGRITY_HMAC_KEY = new Uint8Array([
  0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6,
]);
const BLOCK_KEY_DATA_INTEGRITY_HMAC_VAL = new Uint8Array([
  0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33,
]);

// Defined above alongside DocxImportErrorCode

// ============================================================================
// 1. Pure-TS Synchronous FIPS 180-4 SHA-512, HMAC-SHA512 & PBKDF2-HMAC-SHA512
// ============================================================================

const MASK64 = 0xffffffffffffffffn;

const SHA512_K: readonly bigint[] = [
  0x428a2f98d728ae22n, 0x7137449123ef65cdn, 0xb5c0fbcfec4d3b2fn, 0xe9b5dba58189dbbcn,
  0x3956c25bf348b538n, 0x59f111f1b605d019n, 0x923f82a4af194f9bn, 0xab1c5ed5da6d8118n,
  0xd807aa98a3030242n, 0x12835b0145706fben, 0x243185be4ee4b28cn, 0x550c7dc3d5ffb4e2n,
  0x72be5d74f27b896fn, 0x80deb1fe3b1696b1n, 0x9bdc06a725c71235n, 0xc19bf174cf692694n,
  0xe49b69c19ef14ad2n, 0xefbe4786384f25e3n, 0x0fc19dc68b8cd5b5n, 0x240ca1cc77ac9c65n,
  0x2de92c6f592b0275n, 0x4a7484aa6ea6e483n, 0x5cb0a9dcbd41fbd4n, 0x76f988da831153b5n,
  0x983e5152ee66dfabn, 0xa831c66d2db43210n, 0xb00327c898fb213fn, 0xbf597fc7beef0ee4n,
  0xc6e00bf33da88fc2n, 0xd5a79147930aa725n, 0x06ca6351e003826fn, 0x142929670a0e6e70n,
  0x27b70a8546d22ffcn, 0x2e1b21385c26c926n, 0x4d2c6dfc5ac42aedn, 0x53380d139d95b3dfn,
  0x650a73548baf63den, 0x766a0abb3c77b2a8n, 0x81c2c92e47edaee6n, 0x92722c851482353bn,
  0xa2bfe8a14cf10364n, 0xa81a664bbc423001n, 0xc24b8b70d0f89791n, 0xc76c51a30654be30n,
  0xd192e819d6ef5218n, 0xd69906245565a910n, 0xf40e35855771202an, 0x106aa07032bbd1b8n,
  0x19a4c116b8d2d0c8n, 0x1e376c085141ab53n, 0x2748774cdf8eeb99n, 0x34b0bcb5e19b48a8n,
  0x391c0cb3c5c95a63n, 0x4ed8aa4ae3418acbn, 0x5b9cca4f7763e373n, 0x682e6ff3d6b2b8a3n,
  0x748f82ee5defb2fcn, 0x78a5636f43172f60n, 0x84c87814a1f0ab72n, 0x8cc702081a6439ecn,
  0x90befffa23631e28n, 0xa4506cebde82bde9n, 0xbef9a3f7b2c67915n, 0xc67178f2e372532bn,
  0xca273eceea26619cn, 0xd186b8c721c0c207n, 0xeada7dd6cde0eb1en, 0xf57d4f7fee6ed178n,
  0x06f067aa72176fban, 0x0a637dc5a2c898a6n, 0x113f9804bef90daen, 0x1b710b35131c471bn,
  0x28db77f523047d84n, 0x32caab7b40c72493n, 0x3c9ebe0a15c9bebcn, 0x431d67c49c100d4cn,
  0x4cc5d4becb3e42b6n, 0x597f299cfc657e2an, 0x5fcb6fab3ad6faecn, 0x6c44198c4a475817n,
];

function rotr64(x: bigint, n: bigint): bigint {
  return ((x >> n) | ((x << (64n - n)) & MASK64)) & MASK64;
}

export function sha512Bytes(message: Uint8Array): Uint8Array {
  const msgLen = message.byteLength;
  const padZeroLen = (111 - (msgLen % 128) + 128) % 128;
  const totalLen = msgLen + 1 + padZeroLen + 16;
  const padded = new Uint8Array(totalLen);
  padded.set(message, 0);
  padded[msgLen] = 0x80;

  const bitLen = BigInt(msgLen) * 8n;
  const dv = new DataView(padded.buffer);
  dv.setBigUint64(totalLen - 16, 0n, false);
  dv.setBigUint64(totalLen - 8, bitLen, false);

  let h0 = 0x6a09e667f3bcc908n;
  let h1 = 0xbb67ae8584caa73bn;
  let h2 = 0x3c6ef372fe94f82bn;
  let h3 = 0xa54ff53a5f1d36f1n;
  let h4 = 0x510e527fade682d1n;
  let h5 = 0x9b05688c2b3e6c1fn;
  let h6 = 0x1f83d9abfb41bd6bn;
  let h7 = 0x5be0cd19137e2179n;

  const w = new Array<bigint>(80).fill(0n);

  for (let offset = 0; offset < totalLen; offset += 128) {
    for (let t = 0; t < 16; t++) {
      w[t] = dv.getBigUint64(offset + t * 8, false);
    }
    for (let t = 16; t < 80; t++) {
      const w15 = w[t - 15];
      const w2 = w[t - 2];
      const s0 = rotr64(w15, 1n) ^ rotr64(w15, 8n) ^ (w15 >> 7n);
      const s1 = rotr64(w2, 19n) ^ rotr64(w2, 61n) ^ (w2 >> 6n);
      w[t] = (w[t - 16] + s0 + w[t - 7] + s1) & MASK64;
    }

    let a = h0;
    let b = h1;
    let c = h2;
    let d = h3;
    let e = h4;
    let f = h5;
    let g = h6;
    let h = h7;

    for (let t = 0; t < 80; t++) {
      const S1 = rotr64(e, 14n) ^ rotr64(e, 18n) ^ rotr64(e, 41n);
      const ch = (e & f) ^ ((~e & MASK64) & g);
      const temp1 = (h + S1 + ch + SHA512_K[t] + w[t]) & MASK64;
      const S0 = rotr64(a, 28n) ^ rotr64(a, 34n) ^ rotr64(a, 39n);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const temp2 = (S0 + maj) & MASK64;

      h = g;
      g = f;
      f = e;
      e = (d + temp1) & MASK64;
      d = c;
      c = b;
      b = a;
      a = (temp1 + temp2) & MASK64;
    }

    h0 = (h0 + a) & MASK64;
    h1 = (h1 + b) & MASK64;
    h2 = (h2 + c) & MASK64;
    h3 = (h3 + d) & MASK64;
    h4 = (h4 + e) & MASK64;
    h5 = (h5 + f) & MASK64;
    h6 = (h6 + g) & MASK64;
    h7 = (h7 + h) & MASK64;
  }

  const out = new Uint8Array(64);
  const outDv = new DataView(out.buffer);
  outDv.setBigUint64(0, h0, false);
  outDv.setBigUint64(8, h1, false);
  outDv.setBigUint64(16, h2, false);
  outDv.setBigUint64(24, h3, false);
  outDv.setBigUint64(32, h4, false);
  outDv.setBigUint64(40, h5, false);
  outDv.setBigUint64(48, h6, false);
  outDv.setBigUint64(56, h7, false);
  return out;
}

export function hmacSha512Bytes(key: Uint8Array, message: Uint8Array): Uint8Array {
  const blockKey = new Uint8Array(128);
  if (key.byteLength > 128) {
    blockKey.set(sha512Bytes(key), 0);
  } else {
    blockKey.set(key, 0);
  }

  const inner = new Uint8Array(128 + message.byteLength);
  const outer = new Uint8Array(128 + 64);
  for (let i = 0; i < 128; i++) {
    inner[i] = blockKey[i] ^ 0x36;
    outer[i] = blockKey[i] ^ 0x5c;
  }
  inner.set(message, 128);
  const innerHash = sha512Bytes(inner);
  outer.set(innerHash, 128);
  return sha512Bytes(outer);
}

export function pbkdf2HmacSha512Bytes(
  passwordBytes: Uint8Array,
  salt: Uint8Array,
  iterations: number,
  dkLen: number
): Uint8Array {
  const count = Math.max(1, Math.floor(iterations));
  const blocks = Math.ceil(dkLen / 64);
  const derived = new Uint8Array(blocks * 64);
  const saltPlusIndex = new Uint8Array(salt.byteLength + 4);
  saltPlusIndex.set(salt, 0);
  const idxView = new DataView(saltPlusIndex.buffer);

  for (let blockIdx = 1; blockIdx <= blocks; blockIdx++) {
    idxView.setUint32(salt.byteLength, blockIdx, false);
    let u = hmacSha512Bytes(passwordBytes, saltPlusIndex);
    const t = new Uint8Array(u);
    for (let iter = 1; iter < count; iter++) {
      u = hmacSha512Bytes(passwordBytes, u);
      for (let k = 0; k < 64; k++) {
        t[k] ^= u[k];
      }
    }
    derived.set(t, (blockIdx - 1) * 64);
  }

  return derived.subarray(0, dkLen);
}

// ============================================================================
// 2. Pure-TS Synchronous FIPS-197 AES-256-CBC Cipher (Encrypt + Decrypt)
// ============================================================================

function gfMul(a: number, b: number): number {
  let res = 0;
  let aa = a & 0xff;
  let bb = b & 0xff;
  for (let i = 0; i < 8; i++) {
    if (bb & 1) res ^= aa;
    const hi = aa & 0x80;
    aa = (aa << 1) & 0xff;
    if (hi) aa ^= 0x1b;
    bb >>>= 1;
  }
  return res;
}

const { AES_SBOX, AES_INV_SBOX, MUL9, MUL11, MUL13, MUL14 } = (() => {
  const sbox = new Uint8Array(256);
  const invSbox = new Uint8Array(256);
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
  const m9 = new Uint8Array(256);
  const m11 = new Uint8Array(256);
  const m13 = new Uint8Array(256);
  const m14 = new Uint8Array(256);
  for (let i = 0; i < 256; i++) {
    invSbox[sbox[i]] = i;
    m9[i] = gfMul(i, 9);
    m11[i] = gfMul(i, 11);
    m13[i] = gfMul(i, 13);
    m14[i] = gfMul(i, 14);
  }
  return {
    AES_SBOX: sbox,
    AES_INV_SBOX: invSbox,
    MUL9: m9,
    MUL11: m11,
    MUL13: m13,
    MUL14: m14,
  };
})();

function expandAes256Key(key32: Uint8Array): Uint8Array {
  const roundKeys = new Uint8Array(240);
  roundKeys.set(key32.subarray(0, 32), 0);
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

function aes256DecryptBlock(
  block16: Uint8Array,
  roundKeys240: Uint8Array,
  out16: Uint8Array
): void {
  const s = new Uint8Array(16);
  const rk14 = 14 * 16;
  for (let i = 0; i < 16; i++) {
    s[i] = block16[i] ^ roundKeys240[rk14 + i];
  }

  const tmp = new Uint8Array(16);
  for (let round = 13; round >= 0; round--) {
    // InvShiftRows + InvSubBytes
    tmp[0] = AES_INV_SBOX[s[0]];
    tmp[1] = AES_INV_SBOX[s[13]];
    tmp[2] = AES_INV_SBOX[s[10]];
    tmp[3] = AES_INV_SBOX[s[7]];

    tmp[4] = AES_INV_SBOX[s[4]];
    tmp[5] = AES_INV_SBOX[s[1]];
    tmp[6] = AES_INV_SBOX[s[14]];
    tmp[7] = AES_INV_SBOX[s[11]];

    tmp[8] = AES_INV_SBOX[s[8]];
    tmp[9] = AES_INV_SBOX[s[5]];
    tmp[10] = AES_INV_SBOX[s[2]];
    tmp[11] = AES_INV_SBOX[s[15]];

    tmp[12] = AES_INV_SBOX[s[12]];
    tmp[13] = AES_INV_SBOX[s[9]];
    tmp[14] = AES_INV_SBOX[s[6]];
    tmp[15] = AES_INV_SBOX[s[3]];

    const rkOff = round * 16;
    if (round > 0) {
      for (let i = 0; i < 16; i++) {
        tmp[i] ^= roundKeys240[rkOff + i];
      }
      // InvMixColumns
      for (let col = 0; col < 4; col++) {
        const idx = col * 4;
        const a0 = tmp[idx];
        const a1 = tmp[idx + 1];
        const a2 = tmp[idx + 2];
        const a3 = tmp[idx + 3];
        s[idx] = MUL14[a0] ^ MUL11[a1] ^ MUL13[a2] ^ MUL9[a3];
        s[idx + 1] = MUL9[a0] ^ MUL14[a1] ^ MUL11[a2] ^ MUL13[a3];
        s[idx + 2] = MUL13[a0] ^ MUL9[a1] ^ MUL14[a2] ^ MUL11[a3];
        s[idx + 3] = MUL11[a0] ^ MUL13[a1] ^ MUL9[a2] ^ MUL14[a3];
      }
    } else {
      for (let i = 0; i < 16; i++) {
        out16[i] = tmp[i] ^ roundKeys240[rkOff + i];
      }
    }
  }
}

export function aes256CbcEncryptRaw(
  key32: Uint8Array,
  iv16: Uint8Array,
  input: Uint8Array
): Uint8Array {
  const paddedLen = Math.max(16, Math.ceil(input.byteLength / 16) * 16);
  const padded = new Uint8Array(paddedLen);
  padded.set(input, 0);

  const roundKeys = expandAes256Key(key32);
  const out = new Uint8Array(paddedLen);
  const prev = new Uint8Array(16);
  prev.set(iv16.subarray(0, 16), 0);
  const xored = new Uint8Array(16);
  const encBlock = new Uint8Array(16);

  for (let off = 0; off < paddedLen; off += 16) {
    for (let j = 0; j < 16; j++) {
      xored[j] = padded[off + j] ^ prev[j];
    }
    aes256EncryptBlock(xored, roundKeys, encBlock);
    out.set(encBlock, off);
    prev.set(encBlock, 0);
  }
  return out;
}

export function aes256CbcDecryptRaw(
  key32: Uint8Array,
  iv16: Uint8Array,
  ciphertext: Uint8Array
): Uint8Array {
  const blockAlignedLen = Math.floor(ciphertext.byteLength / 16) * 16;
  const roundKeys = expandAes256Key(key32);
  const out = new Uint8Array(blockAlignedLen);
  const prev = new Uint8Array(16);
  prev.set(iv16.subarray(0, 16), 0);
  const decBlock = new Uint8Array(16);

  for (let off = 0; off < blockAlignedLen; off += 16) {
    const curCipher = ciphertext.subarray(off, off + 16);
    aes256DecryptBlock(curCipher, roundKeys, decBlock);
    for (let j = 0; j < 16; j++) {
      out[off + j] = decBlock[j] ^ prev[j];
    }
    prev.set(curCipher, 0);
  }
  return out;
}

// ============================================================================
// 3. Base64, Random, UTF-16LE & MS-OFFCRYPTO Agile Key Derivation Helpers
// ============================================================================

const BASE64_CHARS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

function encodeBase64(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.byteLength; i += 3) {
    const b0 = bytes[i];
    const b1 = i + 1 < bytes.byteLength ? bytes[i + 1] : 0;
    const b2 = i + 2 < bytes.byteLength ? bytes[i + 2] : 0;
    const triple = (b0 << 16) | (b1 << 8) | b2;
    out += BASE64_CHARS[(triple >>> 18) & 0x3f];
    out += BASE64_CHARS[(triple >>> 12) & 0x3f];
    out += i + 1 < bytes.byteLength ? BASE64_CHARS[(triple >>> 6) & 0x3f] : '=';
    out += i + 2 < bytes.byteLength ? BASE64_CHARS[triple & 0x3f] : '=';
  }
  return out;
}

function decodeBase64(str: string): Uint8Array {
  const clean = str.replace(/[\s\r\n]/g, '');
  if (!clean) return new Uint8Array(0);
  const pad = clean.endsWith('==') ? 2 : clean.endsWith('=') ? 1 : 0;
  const outLen = Math.max(0, Math.floor((clean.length * 3) / 4) - pad);
  const out = new Uint8Array(outLen);
  let pos = 0;
  for (let i = 0; i < clean.length; i += 4) {
    const c0 = Math.max(0, BASE64_CHARS.indexOf(clean[i]));
    const c1 = Math.max(0, BASE64_CHARS.indexOf(clean[i + 1] ?? 'A'));
    const c2 = clean[i + 2] === '=' ? 0 : Math.max(0, BASE64_CHARS.indexOf(clean[i + 2] ?? 'A'));
    const c3 = clean[i + 3] === '=' ? 0 : Math.max(0, BASE64_CHARS.indexOf(clean[i + 3] ?? 'A'));
    const triple = (c0 << 18) | (c1 << 12) | (c2 << 6) | c3;
    if (pos < outLen) out[pos++] = (triple >>> 16) & 0xff;
    if (pos < outLen) out[pos++] = (triple >>> 8) & 0xff;
    if (pos < outLen) out[pos++] = triple & 0xff;
  }
  return out;
}

function encodeUtf16Le(str: string): Uint8Array {
  const out = new Uint8Array(str.length * 2);
  const dv = new DataView(out.buffer);
  for (let i = 0; i < str.length; i++) {
    dv.setUint16(i * 2, str.charCodeAt(i), true);
  }
  return out;
}

function concatBytes(...chunks: Uint8Array[]): Uint8Array {
  const total = chunks.reduce((acc, c) => acc + c.byteLength, 0);
  const out = new Uint8Array(total);
  let off = 0;
  for (const c of chunks) {
    out.set(c, off);
    off += c.byteLength;
  }
  return out;
}

function uint32LeBytes(val: number): Uint8Array {
  const b = new Uint8Array(4);
  new DataView(b.buffer).setUint32(0, val >>> 0, true);
  return b;
}

function generateRandomBytes(length: number): Uint8Array {
  const out = new Uint8Array(length);
  const cryptoObj = (
    globalThis as unknown as { crypto?: { getRandomValues?: (b: Uint8Array) => Uint8Array } }
  ).crypto;
  if (cryptoObj && typeof cryptoObj.getRandomValues === 'function') {
    cryptoObj.getRandomValues(out);
    return out;
  }
  const seed = new TextEncoder().encode(`${Date.now()}-${Math.random()}-${Math.random()}`);
  let pool = sha512Bytes(seed);
  for (let i = 0; i < length; i++) {
    if (i > 0 && i % 64 === 0) pool = sha512Bytes(pool);
    out[i] = pool[i % 64];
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

function deriveAgileSpunPasswordHash(
  password: string,
  salt16: Uint8Array,
  spinCount: number
): Uint8Array {
  const pwUtf16 = encodeUtf16Le(password);
  let h = sha512Bytes(concatBytes(salt16, pwUtf16));
  const iterBuf = new Uint8Array(4 + 64);
  const iterDv = new DataView(iterBuf.buffer);
  for (let i = 0; i < spinCount; i++) {
    iterDv.setUint32(0, i >>> 0, true);
    iterBuf.set(h, 4);
    h = sha512Bytes(iterBuf);
  }
  return h;
}

function deriveAgileKeyFromSpunHash(
  spunHash64: Uint8Array,
  blockKey: Uint8Array,
  keyByteLen = 32
): Uint8Array {
  const digest = sha512Bytes(concatBytes(spunHash64, blockKey));
  if (keyByteLen <= digest.byteLength) {
    return new Uint8Array(digest.subarray(0, keyByteLen));
  }
  const out = new Uint8Array(keyByteLen);
  out.fill(0x36);
  out.set(digest, 0);
  return out;
}

function deriveAgileSegmentIv(
  salt: Uint8Array,
  blockKeyOrIndex: Uint8Array,
  blockSize = 16
): Uint8Array {
  const digest = sha512Bytes(concatBytes(salt, blockKeyOrIndex));
  return new Uint8Array(digest.subarray(0, blockSize));
}

// ============================================================================
// 4. OLE2 Compound File Binary (`EncryptionInfo` + `EncryptedPackage`) Envelope
// ============================================================================

function packEncryptedDocxOoxmlCfb(
  encryptionInfoBytes: Uint8Array,
  encryptedPackageBytes: Uint8Array
): Uint8Array {
  const infoSectors = Math.max(1, Math.ceil(encryptionInfoBytes.byteLength / 512));
  const pkgSectors = Math.max(1, Math.ceil(encryptedPackageBytes.byteLength / 512));
  const dirSectors = 1;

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

  OLE2_SIGNATURE.forEach((b, i) => {
    cfb[i] = b;
  });
  dv.setUint16(24, 0x003e, true);
  dv.setUint16(26, 0x0003, true);
  dv.setUint16(28, 0xfffe, true);
  dv.setUint16(30, 9, true);
  dv.setUint16(32, 6, true);
  dv.setUint32(44, fatSectors, true);
  dv.setInt32(48, dirSecStart, true);
  dv.setUint32(56, 0, true);
  dv.setInt32(60, ENDOFCHAIN, true);
  dv.setUint32(64, 0, true);
  dv.setInt32(68, difatSectors > 0 ? fatSectors : ENDOFCHAIN, true);
  dv.setUint32(72, difatSectors, true);

  for (let i = 0; i < 109; i++) {
    dv.setInt32(76 + i * 4, i < fatSectors ? i : FREESECT, true);
  }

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
    cfb[off + 67] = 1;
    dv.setInt32(off + 68, leftSid, true);
    dv.setInt32(off + 72, rightSid, true);
    dv.setInt32(off + 76, childSid, true);
    dv.setInt32(off + 116, startSec, true);
    dv.setUint32(off + 120, byteLen, true);
  };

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

  const e3Off = dirBase + 3 * 128;
  dv.setInt32(e3Off + 68, -1, true);
  dv.setInt32(e3Off + 72, -1, true);
  dv.setInt32(e3Off + 76, -1, true);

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
    if (objType !== 2) continue;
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
// 5. Public MS-OFFCRYPTO Agile Encryption & Decryption API
// ============================================================================

/**
 * Detects whether `bytes` is a password-encrypted `.docx` MS-OFFCRYPTO OLE2 container
 * (`EncryptionInfo` + `EncryptedPackage`), distinguishing it from plain PKZIP `.docx`
 * archives and legacy Word 97-2003 `.doc` CFB files.
 */
export function isEncryptedDocxBytes(bytes: Uint8Array | null | undefined): boolean {
  if (!bytes || bytes.byteLength < 512) return false;
  const streams = readCfbNamedStreams(bytes);
  if (!streams) return false;
  return streams.has('EncryptionInfo') && streams.has('EncryptedPackage');
}

/**
 * Encrypts plain `.docx` ZIP bytes using MS-OFFCRYPTO v4.4 Agile Encryption
 * (`EncryptionInfo` XML + `EncryptedPackage` 4096-byte segmented AES-256-CBC + SHA-512 + HMAC-SHA512)
 * wrapped in a standard OLE2 Compound File Binary container.
 */
export function encryptDocxBytes(
  plainDocxZipBytes: Uint8Array,
  password: string,
  options?: IDocxEncryptionOptions
): Uint8Array {
  if (!password || password.length === 0) {
    throw new DocxEncryptionError(
      'DOCX_PASSWORD_REQUIRED',
      '加密导出 DOCX 必须提供非空密码 (DOCX_PASSWORD_REQUIRED)'
    );
  }

  const spinCount = Math.max(
    1000,
    Math.floor(options?.spinCount ?? options?.iterations ?? DEFAULT_AGILE_SPIN_COUNT)
  );
  const keyDataSalt =
    options?.keyDataSalt && options.keyDataSalt.byteLength >= 16
      ? new Uint8Array(options.keyDataSalt.subarray(0, 16))
      : generateRandomBytes(16);
  const passwordSalt =
    options?.passwordSalt && options.passwordSalt.byteLength >= 16
      ? new Uint8Array(options.passwordSalt.subarray(0, 16))
      : generateRandomBytes(16);
  const secretKey =
    options?.secretKey && options.secretKey.byteLength >= 32
      ? new Uint8Array(options.secretKey.subarray(0, 32))
      : generateRandomBytes(32);

  const verifierInput = generateRandomBytes(16);
  const verifierHash = sha512Bytes(verifierInput); // 64 bytes

  const spunHash = deriveAgileSpunPasswordHash(password, passwordSalt, spinCount);
  const kVerifierInput = deriveAgileKeyFromSpunHash(
    spunHash,
    BLOCK_KEY_VERIFIER_HASH_INPUT,
    32
  );
  const kVerifierHash = deriveAgileKeyFromSpunHash(
    spunHash,
    BLOCK_KEY_VERIFIER_HASH_VALUE,
    32
  );
  const kEncryptedKey = deriveAgileKeyFromSpunHash(
    spunHash,
    BLOCK_KEY_ENCRYPTED_KEY_VALUE,
    32
  );

  const encVerifierInput = aes256CbcEncryptRaw(kVerifierInput, passwordSalt, verifierInput);
  const encVerifierHash = aes256CbcEncryptRaw(kVerifierHash, passwordSalt, verifierHash);
  const encSecretKey = aes256CbcEncryptRaw(kEncryptedKey, passwordSalt, secretKey);

  // Encrypt package in 4096-byte segments per MS-OFFCRYPTO 2.3.4.15
  const segmentChunks: Uint8Array[] = [];
  const totalPlainLen = plainDocxZipBytes.byteLength;
  const segmentCount = Math.max(1, Math.ceil(totalPlainLen / AGILE_SEGMENT_BYTES));

  for (let segIdx = 0; segIdx < segmentCount; segIdx++) {
    const start = segIdx * AGILE_SEGMENT_BYTES;
    const end = Math.min(totalPlainLen, start + AGILE_SEGMENT_BYTES);
    const plainSeg = plainDocxZipBytes.subarray(start, end);
    const segIv = deriveAgileSegmentIv(keyDataSalt, uint32LeBytes(segIdx), 16);
    segmentChunks.push(aes256CbcEncryptRaw(secretKey, segIv, plainSeg));
  }

  const totalCipherLen = segmentChunks.reduce((acc, c) => acc + c.byteLength, 0);
  const encryptedPackage = new Uint8Array(8 + totalCipherLen);
  const pkgDv = new DataView(encryptedPackage.buffer);
  pkgDv.setUint32(0, totalPlainLen >>> 0, true);
  pkgDv.setUint32(4, Math.floor(totalPlainLen / 0x100000000) >>> 0, true);
  let writeOff = 8;
  for (const chunk of segmentChunks) {
    encryptedPackage.set(chunk, writeOff);
    writeOff += chunk.byteLength;
  }

  // Data integrity HMAC-SHA512 over `EncryptedPackage` per MS-OFFCRYPTO 2.3.4.14
  const hmacKey = generateRandomBytes(64);
  const hmacValue = hmacSha512Bytes(hmacKey, encryptedPackage);
  const ivHmacKey = deriveAgileSegmentIv(keyDataSalt, BLOCK_KEY_DATA_INTEGRITY_HMAC_KEY, 16);
  const ivHmacVal = deriveAgileSegmentIv(keyDataSalt, BLOCK_KEY_DATA_INTEGRITY_HMAC_VAL, 16);
  const encHmacKey = aes256CbcEncryptRaw(secretKey, ivHmacKey, hmacKey);
  const encHmacVal = aes256CbcEncryptRaw(secretKey, ivHmacVal, hmacValue);

  const agileXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password">' +
    `<keyData saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${encodeBase64(keyDataSalt)}"/>` +
    `<dataIntegrity encryptedHmacKey="${encodeBase64(encHmacKey)}" encryptedHmacValue="${encodeBase64(encHmacVal)}"/>` +
    '<keyEncryptors>' +
    '<keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">' +
    `<p:encryptedKey spinCount="${spinCount}" saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${encodeBase64(passwordSalt)}" encryptedVerifierHashInput="${encodeBase64(encVerifierInput)}" encryptedVerifierHashValue="${encodeBase64(encVerifierHash)}" encryptedKeyValue="${encodeBase64(encSecretKey)}"/>` +
    '</keyEncryptor>' +
    '</keyEncryptors>' +
    '</encryption>';

  const xmlBytes = new TextEncoder().encode(agileXml);
  const encryptionInfo = new Uint8Array(8 + xmlBytes.byteLength);
  const infoDv = new DataView(encryptionInfo.buffer);
  infoDv.setUint16(0, 0x0004, true); // VersionMajor = 4
  infoDv.setUint16(2, 0x0004, true); // VersionMinor = 4 (Agile)
  infoDv.setUint32(4, 0x00000040, true); // Flags = fAgile
  encryptionInfo.set(xmlBytes, 8);

  return packEncryptedDocxOoxmlCfb(encryptionInfo, encryptedPackage);
}

/**
 * Authenticates and decrypts MS-OFFCRYPTO Agile-encrypted `.docx` bytes back to plain `.docx` ZIP bytes.
 * - Throws `Error` (`name: 'DocxImportError'`, `code: 'DOCX_PASSWORD_REQUIRED'`) when `password` is missing/empty.
 * - Throws `Error` (`name: 'DocxImportError'`, `code: 'DOCX_INVALID_PASSWORD'`) when password verifier or HMAC fails.
 */
export function decryptDocxBytes(
  encryptedBytes: Uint8Array,
  password: string
): Uint8Array {
  if (!password || password.length === 0) {
    throw new DocxEncryptionError(
      'DOCX_PASSWORD_REQUIRED',
      '打开受密码保护的 DOCX 文件需要提供密码 (DOCX_PASSWORD_REQUIRED)'
    );
  }

  const streams = readCfbNamedStreams(encryptedBytes);
  const encryptionInfo = streams?.get('EncryptionInfo');
  const encryptedPackage = streams?.get('EncryptedPackage');

  if (
    !encryptionInfo ||
    !encryptedPackage ||
    encryptionInfo.byteLength < 16 ||
    encryptedPackage.byteLength < 8
  ) {
    throw new DocxEncryptionError(
      'DOCX_INVALID_PASSWORD',
      '不支持或已损坏的加密 DOCX 信封结构 (DOCX_INVALID_PASSWORD)'
    );
  }

  const infoDv = new DataView(
    encryptionInfo.buffer,
    encryptionInfo.byteOffset,
    encryptionInfo.byteLength
  );
  const verMajor = infoDv.getUint16(0, true);
  const verMinor = infoDv.getUint16(2, true);
  if (verMajor !== 4 || verMinor !== 4) {
    throw new DocxEncryptionError(
      'DOCX_INVALID_PASSWORD',
      `不支持的加密版本 (${verMajor}.${verMinor})，仅支持 MS-OFFCRYPTO Agile v4.4 (DOCX_INVALID_PASSWORD)`
    );
  }

  const xmlStr = new TextDecoder().decode(encryptionInfo.subarray(8));
  const keyDataTag = xmlStr.match(/<keyData\b([^>]*)\/?>/)?.[1] || '';
  const dataIntTag = xmlStr.match(/<dataIntegrity\b([^>]*)\/?>/)?.[1] || '';
  const encKeyTag = xmlStr.match(/<(?:p:)?encryptedKey\b([^>]*)\/?>/)?.[1] || '';

  const readAttr = (attrs: string, name: string): string =>
    attrs.match(new RegExp(`\\b${name}="([^"]*)"`))?.[1] ?? '';

  const keyDataSalt = decodeBase64(readAttr(keyDataTag, 'saltValue'));
  const pwSalt = decodeBase64(readAttr(encKeyTag, 'saltValue'));
  const spinCount = Number(readAttr(encKeyTag, 'spinCount') || DEFAULT_AGILE_SPIN_COUNT);
  const keyBits = Number(readAttr(encKeyTag, 'keyBits') || 256);
  const hashSize = Number(readAttr(encKeyTag, 'hashSize') || 64);
  const encVerifierInput = decodeBase64(readAttr(encKeyTag, 'encryptedVerifierHashInput'));
  const encVerifierHash = decodeBase64(readAttr(encKeyTag, 'encryptedVerifierHashValue'));
  const encKeyValue = decodeBase64(readAttr(encKeyTag, 'encryptedKeyValue'));

  if (
    keyDataSalt.byteLength < 16 ||
    pwSalt.byteLength < 16 ||
    encVerifierInput.byteLength < 16 ||
    encVerifierHash.byteLength < 32 ||
    encKeyValue.byteLength < 32 ||
    !Number.isFinite(spinCount) ||
    spinCount < 1 ||
    spinCount > 5_000_000 ||
    keyBits !== 256
  ) {
    throw new DocxEncryptionError(
      'DOCX_INVALID_PASSWORD',
      '加密 DOCX 密钥描述符缺失或参数异常 (DOCX_INVALID_PASSWORD)'
    );
  }

  const spunHash = deriveAgileSpunPasswordHash(password, pwSalt, spinCount);
  const kVerifierInput = deriveAgileKeyFromSpunHash(
    spunHash,
    BLOCK_KEY_VERIFIER_HASH_INPUT,
    32
  );
  const kVerifierHash = deriveAgileKeyFromSpunHash(
    spunHash,
    BLOCK_KEY_VERIFIER_HASH_VALUE,
    32
  );
  const kEncryptedKey = deriveAgileKeyFromSpunHash(
    spunHash,
    BLOCK_KEY_ENCRYPTED_KEY_VALUE,
    32
  );

  const verifierInput = aes256CbcDecryptRaw(kVerifierInput, pwSalt, encVerifierInput).subarray(
    0,
    16
  );
  const storedVerifierHash = aes256CbcDecryptRaw(
    kVerifierHash,
    pwSalt,
    encVerifierHash
  ).subarray(0, Math.min(64, hashSize));
  const actualVerifierHash = sha512Bytes(verifierInput).subarray(0, storedVerifierHash.byteLength);

  if (!constantTimeEquals(actualVerifierHash, storedVerifierHash)) {
    throw new DocxEncryptionError(
      'DOCX_INVALID_PASSWORD',
      'DOCX 密码错误，密钥校验未通过 (DOCX_INVALID_PASSWORD)'
    );
  }

  const secretKey = aes256CbcDecryptRaw(kEncryptedKey, pwSalt, encKeyValue).subarray(0, 32);

  // Verify `<dataIntegrity>` HMAC-SHA512 when present
  const encHmacKeyB64 = readAttr(dataIntTag, 'encryptedHmacKey');
  const encHmacValB64 = readAttr(dataIntTag, 'encryptedHmacValue');
  if (encHmacKeyB64 && encHmacValB64) {
    const encHmacKey = decodeBase64(encHmacKeyB64);
    const encHmacVal = decodeBase64(encHmacValB64);
    const ivHmacKey = deriveAgileSegmentIv(keyDataSalt, BLOCK_KEY_DATA_INTEGRITY_HMAC_KEY, 16);
    const ivHmacVal = deriveAgileSegmentIv(keyDataSalt, BLOCK_KEY_DATA_INTEGRITY_HMAC_VAL, 16);
    const hmacKey = aes256CbcDecryptRaw(secretKey, ivHmacKey, encHmacKey).subarray(0, 64);
    const storedHmacVal = aes256CbcDecryptRaw(secretKey, ivHmacVal, encHmacVal).subarray(0, 64);
    const expectedHmacVal = hmacSha512Bytes(hmacKey, encryptedPackage);
    if (!constantTimeEquals(storedHmacVal, expectedHmacVal)) {
      throw new DocxEncryptionError(
        'DOCX_INVALID_PASSWORD',
        'DOCX 数据完整性 HMAC-SHA512 校验失败 (DOCX_INVALID_PASSWORD)'
      );
    }
  }

  const pkgDv = new DataView(
    encryptedPackage.buffer,
    encryptedPackage.byteOffset,
    encryptedPackage.byteLength
  );
  const origLenLo = pkgDv.getUint32(0, true);
  const origLenHi = pkgDv.getUint32(4, true);
  const originalLen = origLenHi * 0x100000000 + origLenLo;

  const ciphertextBody = encryptedPackage.subarray(8);
  const out = new Uint8Array(originalLen);
  let cipherOff = 0;
  let plainOff = 0;
  let segIdx = 0;

  while (cipherOff < ciphertextBody.byteLength && plainOff < originalLen) {
    const remainingPlain = originalLen - plainOff;
    const plainChunkLen = Math.min(AGILE_SEGMENT_BYTES, remainingPlain);
    const cipherChunkLen = Math.max(16, Math.ceil(plainChunkLen / 16) * 16);
    const segCipher = ciphertextBody.subarray(
      cipherOff,
      Math.min(ciphertextBody.byteLength, cipherOff + cipherChunkLen)
    );
    const segIv = deriveAgileSegmentIv(keyDataSalt, uint32LeBytes(segIdx), 16);
    const decSeg = aes256CbcDecryptRaw(secretKey, segIv, segCipher);
    out.set(decSeg.subarray(0, plainChunkLen), plainOff);
    cipherOff += cipherChunkLen;
    plainOff += plainChunkLen;
    segIdx++;
  }

  return out;
}
