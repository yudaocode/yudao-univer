import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFNumber,
  type PDFObject,
  PDFRawStream,
  PDFRef,
  PDFStream,
  PDFString,
} from 'pdf-lib';
import type { IPdfSecurityConfig, IPdfSecurityPermissionFlags } from '../types/pdf-data';

export type PdfSecurityErrorCode =
  | 'PDF_PASSWORD_REQUIRED'
  | 'PDF_INVALID_PASSWORD'
  | 'PDF_UNSUPPORTED_ENCRYPTION';

export class PdfSecurityError extends Error {
  readonly code: PdfSecurityErrorCode;

  constructor(code: PdfSecurityErrorCode, message: string) {
    super(message);
    this.name = 'PdfSecurityError';
    this.code = code;
  }
}

export interface IPdfEncryptionInspection {
  encrypted: boolean;
  requiresOpenPassword: boolean;
  filter?: string;
  version?: number;
  revision?: number;
  keyLength?: number;
  permissionFlagsRaw?: number;
  permissions: Required<IPdfSecurityPermissionFlags>;
}

/**
 * ISO 32000-1 §7.6.3.3 standard 32-byte password padding string.
 */
export const PDF_PASSWORD_PADDING = new Uint8Array([
  0x28, 0xbf, 0x4e, 0x5e, 0x4e, 0x75, 0x8a, 0x41,
  0x64, 0x00, 0x4e, 0x56, 0xff, 0xfa, 0x01, 0x08,
  0x2e, 0x2e, 0x00, 0xb6, 0xd0, 0x68, 0x3e, 0x80,
  0x2f, 0x0c, 0xa9, 0xfe, 0x64, 0x53, 0x69, 0x7a,
]);

const DEFAULT_ALL_PERMISSIONS: Required<IPdfSecurityPermissionFlags> = Object.freeze({
  print: true,
  highResPrint: true,
  modify: true,
  copy: true,
  annotate: true,
  fillForms: true,
  assemble: true,
});

const MD5_SHIFTS = [
  7, 12, 17, 22, 7, 12, 17, 22, 7, 12, 17, 22, 7, 12, 17, 22,
  5, 9, 14, 20, 5, 9, 14, 20, 5, 9, 14, 20, 5, 9, 14, 20,
  4, 11, 16, 23, 4, 11, 16, 23, 4, 11, 16, 23, 4, 11, 16, 23,
  6, 10, 15, 21, 6, 10, 15, 21, 6, 10, 15, 21, 6, 10, 15, 21,
];

const MD5_K = (() => {
  const table = new Uint32Array(64);
  for (let i = 0; i < 64; i++) {
    table[i] = Math.floor(Math.abs(Math.sin(i + 1)) * 4294967296) >>> 0;
  }
  return table;
})();

function rotl32(x: number, n: number): number {
  return ((x << n) | (x >>> (32 - n))) >>> 0;
}

/**
 * Pure TypeScript RFC 1321 MD5 digest (16 bytes), 100% browser- and Node-safe with zero external dependencies.
 */
export function md5Bytes(data: Uint8Array): Uint8Array {
  const msgLen = data.byteLength;
  const rem = (msgLen + 9) % 64;
  const padZeroes = rem === 0 ? 0 : 64 - rem;
  const totalLen = msgLen + 9 + padZeroes;
  const buf = new Uint8Array(totalLen);
  buf.set(data, 0);
  buf[msgLen] = 0x80;

  const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  const bitLenLow = (msgLen * 8) >>> 0;
  const bitLenHigh = Math.floor((msgLen * 8) / 4294967296) >>> 0;
  view.setUint32(totalLen - 8, bitLenLow, true);
  view.setUint32(totalLen - 4, bitLenHigh, true);

  let a0 = 0x67452301;
  let b0 = 0xefcdab89;
  let c0 = 0x98badcfe;
  let d0 = 0x10325476;

  const M = new Uint32Array(16);
  for (let offset = 0; offset < totalLen; offset += 64) {
    for (let j = 0; j < 16; j++) {
      M[j] = view.getUint32(offset + j * 4, true);
    }

    let A = a0;
    let B = b0;
    let C = c0;
    let D = d0;

    for (let i = 0; i < 64; i++) {
      let F: number;
      let g: number;
      if (i < 16) {
        F = (B & C) | (~B & D);
        g = i;
      } else if (i < 32) {
        F = (D & B) | (~D & C);
        g = (5 * i + 1) % 16;
      } else if (i < 48) {
        F = B ^ C ^ D;
        g = (3 * i + 5) % 16;
      } else {
        F = C ^ (B | ~D);
        g = (7 * i) % 16;
      }

      const sum = (A + F + MD5_K[i] + M[g]) >>> 0;
      A = D;
      D = C;
      C = B;
      B = (B + rotl32(sum, MD5_SHIFTS[i])) >>> 0;
    }

    a0 = (a0 + A) >>> 0;
    b0 = (b0 + B) >>> 0;
    c0 = (c0 + C) >>> 0;
    d0 = (d0 + D) >>> 0;
  }

  const out = new Uint8Array(16);
  const outView = new DataView(out.buffer);
  outView.setUint32(0, a0, true);
  outView.setUint32(4, b0, true);
  outView.setUint32(8, c0, true);
  outView.setUint32(12, d0, true);
  return out;
}

/**
 * Pure TypeScript RC4 (ARCFOUR) symmetric stream cipher over `Uint8Array`.
 */
export function rc4Bytes(key: Uint8Array, data: Uint8Array): Uint8Array {
  const keyLen = key.byteLength;
  if (keyLen === 0) return data.slice();

  const S = new Uint8Array(256);
  for (let i = 0; i < 256; i++) {
    S[i] = i;
  }

  let j = 0;
  for (let i = 0; i < 256; i++) {
    j = (j + S[i] + key[i % keyLen]) & 0xff;
    const tmp = S[i];
    S[i] = S[j];
    S[j] = tmp;
  }

  const out = new Uint8Array(data.byteLength);
  let i = 0;
  j = 0;
  for (let k = 0; k < data.byteLength; k++) {
    i = (i + 1) & 0xff;
    j = (j + S[i]) & 0xff;
    const tmp = S[i];
    S[i] = S[j];
    S[j] = tmp;
    out[k] = data[k] ^ S[(S[i] + S[j]) & 0xff];
  }
  return out;
}

export function bytesToHex(bytes: Uint8Array): string {
  let hex = '';
  for (let i = 0; i < bytes.byteLength; i++) {
    hex += bytes[i].toString(16).padStart(2, '0').toUpperCase();
  }
  return hex;
}

export function hexToBytes(hexRaw: string): Uint8Array {
  const cleaned = hexRaw.replace(/\s+/g, '');
  const padded = cleaned.length % 2 === 1 ? `${cleaned}0` : cleaned;
  const out = new Uint8Array(padded.length / 2);
  for (let i = 0; i < out.byteLength; i++) {
    out[i] = parseInt(padded.slice(i * 2, i * 2 + 2), 16) || 0;
  }
  return out;
}

function encodePasswordToBytes(password?: string): Uint8Array {
  if (!password) return new Uint8Array(0);
  let hasHighCodePoint = false;
  for (let i = 0; i < password.length; i++) {
    if (password.charCodeAt(i) > 0xff) {
      hasHighCodePoint = true;
      break;
    }
  }
  if (hasHighCodePoint) {
    return new TextEncoder().encode(password);
  }
  const out = new Uint8Array(password.length);
  for (let i = 0; i < password.length; i++) {
    out[i] = password.charCodeAt(i) & 0xff;
  }
  return out;
}

export function padPdfPassword(password?: string | Uint8Array): Uint8Array {
  const raw =
    password instanceof Uint8Array ? password : encodePasswordToBytes(password);
  const out = new Uint8Array(32);
  const copyLen = Math.min(32, raw.byteLength);
  out.set(raw.subarray(0, copyLen), 0);
  if (copyLen < 32) {
    out.set(PDF_PASSWORD_PADDING.subarray(0, 32 - copyLen), copyLen);
  }
  return out;
}

/**
 * Encodes `IPdfSecurityPermissionFlags` into the signed 32-bit PDF `/P` permission bitmask
 * per ISO 32000-1 §7.6.3.2 Table 22.
 */
export function encodePdfPermissionFlags(
  permissions?: IPdfSecurityPermissionFlags,
  revision: 2 | 3 = 3
): number {
  const allowPrint = permissions?.print !== false;
  const allowModify = permissions?.modify !== false;
  const allowCopy = permissions?.copy !== false;
  const allowAnnotate = permissions?.annotate !== false;
  const allowFillForms = permissions?.fillForms !== false;
  const allowAssemble = permissions?.assemble !== false;
  const allowHighResPrint =
    permissions?.highResPrint !== undefined ? Boolean(permissions.highResPrint) : allowPrint;

  // Bits 7..8 and 13..32 MUST be 1; bits 1..2 MUST be 0; bit 10 (accessibility extract) set to 1
  let mask = 0xfffff0c0 | (1 << 9);
  if (allowPrint) mask |= 1 << 2; // bit 3
  if (allowModify) mask |= 1 << 3; // bit 4
  if (allowCopy) mask |= 1 << 4; // bit 5
  if (allowAnnotate) mask |= 1 << 5; // bit 6

  if (revision >= 3) {
    if (allowFillForms) mask |= 1 << 8; // bit 9
    if (allowAssemble) mask |= 1 << 10; // bit 11
    if (allowHighResPrint && allowPrint) mask |= 1 << 11; // bit 12
  } else {
    mask |= (1 << 8) | (1 << 10) | (1 << 11);
  }

  return mask | 0;
}

/**
 * Decodes signed 32-bit PDF `/P` permission bitmask into structured `IPdfSecurityPermissionFlags`.
 */
export function decodePdfPermissionFlags(
  pMask: number,
  revision = 3
): Required<IPdfSecurityPermissionFlags> {
  const print = (pMask & (1 << 2)) !== 0;
  const modify = (pMask & (1 << 3)) !== 0;
  const copy = (pMask & (1 << 4)) !== 0;
  const annotate = (pMask & (1 << 5)) !== 0;
  const fillForms = revision >= 3 ? (pMask & (1 << 8)) !== 0 : annotate;
  const assemble = revision >= 3 ? (pMask & (1 << 10)) !== 0 : modify;
  const highResPrint = revision >= 3 ? print && (pMask & (1 << 11)) !== 0 : print;

  return {
    print,
    highResPrint,
    modify,
    copy,
    annotate,
    fillForms,
    assemble,
  };
}

export function isPdfSecurityActive(security?: IPdfSecurityConfig | null): boolean {
  if (!security || security.enabled === false) return false;
  if (security.enabled === true) return true;
  if (security.userPassword && security.userPassword.length > 0) return true;
  if (security.ownerPassword && security.ownerPassword.length > 0) return true;
  if (security.permissions && Object.keys(security.permissions).length > 0) return true;
  return false;
}

/**
 * ISO 32000-1 §7.6.3.4 Algorithm 3: Computing the `/O` value (32 bytes).
 */
export function computeOwnerPasswordValue(
  userPassword: string,
  ownerPassword: string,
  revision: 2 | 3,
  keyLengthBits: number
): Uint8Array {
  const effectiveOwner = ownerPassword || userPassword || '';
  const ownerPad = padPdfPassword(effectiveOwner);
  let hash = md5Bytes(ownerPad);
  if (revision >= 3) {
    for (let i = 0; i < 50; i++) {
      hash = md5Bytes(hash);
    }
  }
  const keyByteLen = revision >= 3 ? Math.max(5, Math.min(16, keyLengthBits >>> 3)) : 5;
  const userPad = padPdfPassword(userPassword);
  let encrypted = rc4Bytes(hash.subarray(0, keyByteLen), userPad);

  if (revision >= 3) {
    const derivedKey = new Uint8Array(keyByteLen);
    for (let iter = 1; iter <= 19; iter++) {
      for (let k = 0; k < keyByteLen; k++) {
        derivedKey[k] = hash[k] ^ iter;
      }
      encrypted = rc4Bytes(derivedKey, encrypted);
    }
  }
  return encrypted;
}

/**
 * ISO 32000-1 §7.6.3.3 Algorithm 2: Computing the file encryption key from a 32-byte padded password.
 */
export function computeFileEncryptionKeyFromPadded(
  paddedUserPassword: Uint8Array,
  oValue: Uint8Array,
  pFlagsSigned: number,
  fileId: Uint8Array,
  revision: 2 | 3,
  keyLengthBits: number
): Uint8Array {
  const buf = new Uint8Array(32 + oValue.byteLength + 4 + fileId.byteLength);
  let offset = 0;
  buf.set(paddedUserPassword.subarray(0, 32), offset);
  offset += 32;
  buf.set(oValue, offset);
  offset += oValue.byteLength;
  buf[offset++] = pFlagsSigned & 0xff;
  buf[offset++] = (pFlagsSigned >>> 8) & 0xff;
  buf[offset++] = (pFlagsSigned >>> 16) & 0xff;
  buf[offset++] = (pFlagsSigned >>> 24) & 0xff;
  buf.set(fileId, offset);

  let hash = md5Bytes(buf);
  const keyByteLen = revision >= 3 ? Math.max(5, Math.min(16, keyLengthBits >>> 3)) : 5;
  if (revision >= 3) {
    for (let i = 0; i < 50; i++) {
      hash = md5Bytes(hash.subarray(0, keyByteLen));
    }
  }
  return hash.subarray(0, keyByteLen);
}

/**
 * ISO 32000-1 §7.6.3.4 Algorithm 4 & Algorithm 5: Computing the `/U` value (32 bytes).
 */
export function computeUserPasswordValue(
  encryptionKey: Uint8Array,
  fileId: Uint8Array,
  revision: 2 | 3
): Uint8Array {
  if (revision === 2) {
    return rc4Bytes(encryptionKey, PDF_PASSWORD_PADDING);
  }

  const hashInput = new Uint8Array(32 + fileId.byteLength);
  hashInput.set(PDF_PASSWORD_PADDING, 0);
  hashInput.set(fileId, 32);
  let check = rc4Bytes(encryptionKey, md5Bytes(hashInput));

  const keyLen = encryptionKey.byteLength;
  const derivedKey = new Uint8Array(keyLen);
  for (let iter = 1; iter <= 19; iter++) {
    for (let k = 0; k < keyLen; k++) {
      derivedKey[k] = encryptionKey[k] ^ iter;
    }
    check = rc4Bytes(derivedKey, check);
  }

  const out = new Uint8Array(32);
  out.set(check.subarray(0, 16), 0);
  out.set(PDF_PASSWORD_PADDING.subarray(0, 16), 16);
  return out;
}

/**
 * ISO 32000-1 §7.6.3.4 Algorithm 6: Authenticating user password against `/U`.
 * Returns the file encryption key on match, or `null` on mismatch.
 */
function authenticatePaddedUserPassword(
  paddedPassword: Uint8Array,
  oValue: Uint8Array,
  uValue: Uint8Array,
  pFlagsSigned: number,
  fileId: Uint8Array,
  revision: 2 | 3,
  keyLengthBits: number
): Uint8Array | null {
  const candidateKey = computeFileEncryptionKeyFromPadded(
    paddedPassword,
    oValue,
    pFlagsSigned,
    fileId,
    revision,
    keyLengthBits
  );
  const expectedU = computeUserPasswordValue(candidateKey, fileId, revision);
  const compareLen = revision >= 3 ? 16 : 32;
  if (uValue.byteLength < compareLen) return null;
  let diff = 0;
  for (let i = 0; i < compareLen; i++) {
    diff |= expectedU[i] ^ uValue[i];
  }
  return diff === 0 ? candidateKey : null;
}

/**
 * ISO 32000-1 §7.6.3.4 Algorithm 7: Authenticating owner password against `/O`.
 * Returns the file encryption key on match, or `null` on mismatch.
 */
function authenticateOwnerPassword(
  ownerPassword: string,
  oValue: Uint8Array,
  uValue: Uint8Array,
  pFlagsSigned: number,
  fileId: Uint8Array,
  revision: 2 | 3,
  keyLengthBits: number
): Uint8Array | null {
  const ownerPad = padPdfPassword(ownerPassword);
  let hash = md5Bytes(ownerPad);
  if (revision >= 3) {
    for (let i = 0; i < 50; i++) {
      hash = md5Bytes(hash);
    }
  }
  const keyByteLen = revision >= 3 ? Math.max(5, Math.min(16, keyLengthBits >>> 3)) : 5;

  let recoveredUserPad: Uint8Array;
  if (revision >= 3) {
    recoveredUserPad = oValue.slice(0, 32);
    const derivedKey = new Uint8Array(keyByteLen);
    for (let iter = 19; iter >= 0; iter--) {
      for (let k = 0; k < keyByteLen; k++) {
        derivedKey[k] = hash[k] ^ iter;
      }
      recoveredUserPad = rc4Bytes(derivedKey, recoveredUserPad);
    }
  } else {
    recoveredUserPad = rc4Bytes(hash.subarray(0, 5), oValue.subarray(0, 32));
  }

  return authenticatePaddedUserPassword(
    recoveredUserPad,
    oValue,
    uValue,
    pFlagsSigned,
    fileId,
    revision,
    keyLengthBits
  );
}

/**
 * ISO 32000-1 §7.6.2 Algorithm 1: Derives per-object RC4 key for `(objectNumber, generationNumber)`.
 */
export function buildObjectEncryptionKey(
  encryptionKey: Uint8Array,
  objectNumber: number,
  generationNumber: number
): Uint8Array {
  const n = encryptionKey.byteLength;
  const buf = new Uint8Array(n + 5);
  buf.set(encryptionKey, 0);
  buf[n] = objectNumber & 0xff;
  buf[n + 1] = (objectNumber >>> 8) & 0xff;
  buf[n + 2] = (objectNumber >>> 16) & 0xff;
  buf[n + 3] = generationNumber & 0xff;
  buf[n + 4] = (generationNumber >>> 8) & 0xff;
  const digest = md5Bytes(buf);
  return digest.subarray(0, Math.min(n + 5, 16));
}

/**
 * Decodes raw bytes from a PDF literal string contents (without outer `(` and `)`)
 * per ISO 32000-1 §7.3.4.2, avoiding pdf-lib's `CharCodes.Backspace` escape quirk.
 */
function decodePdfLiteralBodyBytes(body: string): Uint8Array {
  const bytes: number[] = [];
  for (let i = 0; i < body.length; i++) {
    const ch = body.charCodeAt(i) & 0xff;
    if (ch !== 0x5c) {
      bytes.push(ch);
      continue;
    }
    if (i + 1 >= body.length) break;
    const next = body.charCodeAt(++i) & 0xff;
    if (next === 0x0d) {
      // Line continuation \<CR> or \<CR><LF>
      if (i + 1 < body.length && (body.charCodeAt(i + 1) & 0xff) === 0x0a) i++;
    } else if (next === 0x0a) {
      // Line continuation \<LF>
    } else if (next === 0x6e) {
      bytes.push(0x0a); // \n
    } else if (next === 0x72) {
      bytes.push(0x0d); // \r
    } else if (next === 0x74) {
      bytes.push(0x09); // \t
    } else if (next === 0x62) {
      bytes.push(0x08); // \b
    } else if (next === 0x66) {
      bytes.push(0x0c); // \f
    } else if (next >= 0x30 && next <= 0x37) {
      let oct = String.fromCharCode(next);
      for (let k = 0; k < 2 && i + 1 < body.length; k++) {
        const peek = body.charCodeAt(i + 1) & 0xff;
        if (peek >= 0x30 && peek <= 0x37) {
          oct += String.fromCharCode(peek);
          i++;
        } else {
          break;
        }
      }
      bytes.push(parseInt(oct, 8) & 0xff);
    } else {
      bytes.push(next);
    }
  }
  return new Uint8Array(bytes);
}

function extractPdfStringRawBytes(strObj: PDFString | PDFHexString): Uint8Array {
  if (strObj instanceof PDFHexString) {
    return strObj.asBytes();
  }
  const serialized = strObj.asString();
  const inner =
    serialized.startsWith('(') && serialized.endsWith(')')
      ? serialized.slice(1, -1)
      : serialized;
  return decodePdfLiteralBodyBytes(inner);
}

function isSignatureDict(dict: PDFDict): boolean {
  const typeVal = dict.get(PDFName.of('Type'));
  if (typeVal instanceof PDFName && typeVal.asString() === '/Sig') return true;
  const ftVal = dict.get(PDFName.of('FT'));
  if (ftVal instanceof PDFName && ftVal.asString() === '/Sig') return true;
  return false;
}

function transformPdfObjectStringsWithRc4(obj: PDFObject, objKey: Uint8Array): PDFObject {
  if (obj instanceof PDFHexString || obj instanceof PDFString) {
    const raw = extractPdfStringRawBytes(obj);
    const transformed = rc4Bytes(objKey, raw);
    return PDFHexString.of(bytesToHex(transformed));
  }
  if (obj instanceof PDFArray) {
    for (let i = 0; i < obj.size(); i++) {
      const item = obj.get(i);
      const next = transformPdfObjectStringsWithRc4(item, objKey);
      if (next !== item) {
        obj.set(i, next);
      }
    }
    return obj;
  }
  if (obj instanceof PDFDict) {
    const isSig = isSignatureDict(obj);
    for (const [key, val] of obj.entries()) {
      if (isSig && key.asString() === '/Contents') {
        continue;
      }
      const next = transformPdfObjectStringsWithRc4(val, objKey);
      if (next !== val) {
        obj.set(key, next);
      }
    }
    return obj;
  }
  return obj;
}

function extractOrCreateDocumentFileId(pdfDoc: PDFDocument): Uint8Array {
  const existingId = pdfDoc.context.trailerInfo.ID;
  if (existingId) {
    const idArr =
      existingId instanceof PDFArray
        ? existingId
        : pdfDoc.context.lookupMaybe(existingId, PDFArray);
    if (idArr && idArr.size() > 0) {
      const first = idArr.get(0);
      if (first instanceof PDFHexString || first instanceof PDFString) {
        const bytes = extractPdfStringRawBytes(first);
        if (bytes.byteLength > 0) {
          const hex = bytesToHex(bytes);
          pdfDoc.context.trailerInfo.ID = pdfDoc.context.obj([
            PDFHexString.of(hex),
            PDFHexString.of(hex),
          ]);
          return bytes;
        }
      }
    }
  }

  // Generate deterministic-friendly 16-byte document ID via MD5 over object count + timestamp/random seed
  const seedBytes = new Uint8Array(32);
  if (typeof globalThis.crypto !== 'undefined' && typeof globalThis.crypto.getRandomValues === 'function') {
    globalThis.crypto.getRandomValues(seedBytes);
  } else {
    const fallbackText = `univer-pdf-${Date.now()}-${Math.random()}-${pdfDoc.getPageCount()}`;
    const enc = new TextEncoder().encode(fallbackText);
    seedBytes.set(enc.subarray(0, Math.min(32, enc.byteLength)));
  }
  const fileId = md5Bytes(seedBytes);
  const idHex = bytesToHex(fileId);
  pdfDoc.context.trailerInfo.ID = pdfDoc.context.obj([
    PDFHexString.of(idHex),
    PDFHexString.of(idHex),
  ]);
  return fileId;
}

/**
 * Encrypts all indirect objects (strings & streams) inside an in-memory `pdf-lib` `PDFDocument`
 * using ISO 32000-1 §7.6.3 Standard Security Handler (`V=2, R=3` 128-bit RC4 or `V=1, R=2` 40-bit RC4).
 * Caller MUST save with `{ useObjectStreams: false }` so indirect object numbers match traditional PDF xref.
 */
export async function applyPdfSecurityToDocument(
  pdfDoc: PDFDocument,
  security: IPdfSecurityConfig
): Promise<void> {
  if (security.enabled === false) return;

  await pdfDoc.flush();

  const keyLength: 40 | 128 = security.keyLength === 40 ? 40 : 128;
  const version: 1 | 2 = keyLength === 40 ? 1 : 2;
  const revision: 2 | 3 = keyLength === 40 ? 2 : 3;

  const userPassword = security.userPassword ?? '';
  const ownerPassword =
    security.ownerPassword && security.ownerPassword.length > 0
      ? security.ownerPassword
      : userPassword.length > 0
        ? userPassword
        : 'univer-pdf-owner-guard';

  const fileId = extractOrCreateDocumentFileId(pdfDoc);
  const pSigned = encodePdfPermissionFlags(security.permissions, revision);
  const oBytes = computeOwnerPasswordValue(userPassword, ownerPassword, revision, keyLength);
  const encryptionKey = computeFileEncryptionKeyFromPadded(
    padPdfPassword(userPassword),
    oBytes,
    pSigned,
    fileId,
    revision,
    keyLength
  );
  const uBytes = computeUserPasswordValue(encryptionKey, fileId, revision);

  const idRef = pdfDoc.context.trailerInfo.ID instanceof PDFRef ? pdfDoc.context.trailerInfo.ID : null;

  for (const [ref, obj] of pdfDoc.context.enumerateIndirectObjects()) {
    if (idRef && ref.objectNumber === idRef.objectNumber && ref.generationNumber === idRef.generationNumber) {
      continue;
    }

    const objKey = buildObjectEncryptionKey(encryptionKey, ref.objectNumber, ref.generationNumber);

    if (obj instanceof PDFRawStream) {
      transformPdfObjectStringsWithRc4(obj.dict, objKey);
      const encryptedStream = rc4Bytes(objKey, obj.contents);
      obj.dict.set(PDFName.of('Length'), PDFNumber.of(encryptedStream.byteLength));
      pdfDoc.context.assign(ref, PDFRawStream.of(obj.dict, encryptedStream));
    } else if (obj instanceof PDFStream) {
      transformPdfObjectStringsWithRc4(obj.dict, objKey);
      const encodedContents = obj.getContents();
      const encryptedStream = rc4Bytes(objKey, encodedContents);
      obj.dict.set(PDFName.of('Length'), PDFNumber.of(encryptedStream.byteLength));
      pdfDoc.context.assign(ref, PDFRawStream.of(obj.dict, encryptedStream));
    } else {
      const next = transformPdfObjectStringsWithRc4(obj, objKey);
      if (next !== obj) {
        pdfDoc.context.assign(ref, next);
      }
    }
  }

  const encryptDict = pdfDoc.context.obj({
    Filter: PDFName.of('Standard'),
    V: PDFNumber.of(version),
    R: PDFNumber.of(revision),
    Length: PDFNumber.of(keyLength),
    P: PDFNumber.of(pSigned),
    O: PDFHexString.of(bytesToHex(oBytes)),
    U: PDFHexString.of(bytesToHex(uBytes)),
  });
  const encryptRef = pdfDoc.context.register(encryptDict);
  pdfDoc.context.trailerInfo.Encrypt = encryptRef;
}

/**
 * Encrypts raw PDF bytes using PDF Standard Security Handler (`V=2, R=3` 128-bit RC4 by default).
 */
export async function encryptPdfBytes(
  pdfBytes: Uint8Array,
  security: IPdfSecurityConfig
): Promise<Uint8Array> {
  if (!security || security.enabled === false) {
    return pdfBytes.slice();
  }
  const cleanBytes = inspectPdfEncryption(pdfBytes).encrypted
    ? await decryptPdfBytes(pdfBytes, security.ownerPassword || security.userPassword || '')
    : pdfBytes;

  const pdfDoc = await PDFDocument.load(cleanBytes, { updateMetadata: false });
  await applyPdfSecurityToDocument(pdfDoc, security);
  return await pdfDoc.save({ useObjectStreams: false, updateFieldAppearances: false });
}

interface IParsedRawEncryptMetadata {
  filter: string;
  version: number;
  revision: number;
  keyLength: number;
  pSigned: number;
  oBytes: Uint8Array;
  uBytes: Uint8Array;
  fileId: Uint8Array;
}

function bytesToLatin1(bytes: Uint8Array): string {
  let out = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.byteLength; i += chunk) {
    out += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return out;
}

function extractBalancedPdfDict(text: string, startIdx: number): string | null {
  const openIdx = text.indexOf('<<', startIdx);
  if (openIdx < 0) return null;
  let depth = 0;
  let inLiteral = false;
  let literalDepth = 0;

  for (let i = openIdx; i < text.length; i++) {
    const ch = text.charCodeAt(i);
    if (inLiteral) {
      if (ch === 0x5c) {
        i++;
        continue;
      }
      if (ch === 0x28) literalDepth++;
      else if (ch === 0x29) {
        literalDepth--;
        if (literalDepth <= 0) {
          inLiteral = false;
        }
      }
      continue;
    }

    if (ch === 0x28) {
      inLiteral = true;
      literalDepth = 1;
      continue;
    }
    if (ch === 0x25) {
      // Skip PDF `%...` comment until EOL
      while (i < text.length && text.charCodeAt(i) !== 0x0a && text.charCodeAt(i) !== 0x0d) {
        i++;
      }
      continue;
    }
    if (ch === 0x3c && text.charCodeAt(i + 1) === 0x3c) {
      depth++;
      i++;
      continue;
    }
    if (ch === 0x3e && text.charCodeAt(i + 1) === 0x3e) {
      depth--;
      i++;
      if (depth === 0) {
        return text.slice(openIdx, i + 1);
      }
    }
  }
  return null;
}

function parsePdfStringTokenAfterKey(dictText: string, keyName: string): Uint8Array | null {
  const re = new RegExp(`\\/${keyName}(?![A-Za-z0-9_.+-])\\s*`);
  const match = re.exec(dictText);
  if (!match) return null;
  let pos = match.index + match[0].length;
  while (pos < dictText.length && /\s/.test(dictText[pos])) pos++;
  if (pos >= dictText.length) return null;

  if (dictText[pos] === '<' && dictText[pos + 1] !== '<') {
    const close = dictText.indexOf('>', pos + 1);
    if (close < 0) return null;
    return hexToBytes(dictText.slice(pos + 1, close));
  }

  if (dictText[pos] === '(') {
    let depth = 1;
    let i = pos + 1;
    while (i < dictText.length && depth > 0) {
      const ch = dictText.charCodeAt(i);
      if (ch === 0x5c) {
        i += 2;
        continue;
      }
      if (ch === 0x28) depth++;
      else if (ch === 0x29) depth--;
      i++;
    }
    if (depth === 0) {
      return decodePdfLiteralBodyBytes(dictText.slice(pos + 1, i - 1));
    }
  }
  return null;
}

function parseFirstPdfArrayStringBytes(dictText: string, keyName: string): Uint8Array | null {
  const re = new RegExp(`\\/${keyName}(?![A-Za-z0-9_.+-])\\s*\\[`);
  const match = re.exec(dictText);
  if (!match) return null;
  let pos = match.index + match[0].length;
  while (pos < dictText.length && /\s/.test(dictText[pos])) pos++;
  if (pos >= dictText.length) return null;

  if (dictText[pos] === '<' && dictText[pos + 1] !== '<') {
    const close = dictText.indexOf('>', pos + 1);
    if (close >= 0) return hexToBytes(dictText.slice(pos + 1, close));
  } else if (dictText[pos] === '(') {
    let depth = 1;
    let i = pos + 1;
    while (i < dictText.length && depth > 0) {
      const ch = dictText.charCodeAt(i);
      if (ch === 0x5c) {
        i += 2;
        continue;
      }
      if (ch === 0x28) depth++;
      else if (ch === 0x29) depth--;
      i++;
    }
    if (depth === 0) {
      return decodePdfLiteralBodyBytes(dictText.slice(pos + 1, i - 1));
    }
  }
  return null;
}

function parseRawEncryptFromPdfBytes(pdfBytes: Uint8Array): IParsedRawEncryptMetadata | null {
  if (!pdfBytes || pdfBytes.byteLength < 16) return null;
  const rawText = bytesToLatin1(pdfBytes);

  // Locate trailer dictionary (preferring the last trailer in incremental PDFs) or XRef stream dict
  let containerDict: string | null = null;
  let searchEnd = rawText.length;
  while (searchEnd > 0) {
    const trailerIdx = rawText.lastIndexOf('trailer', searchEnd - 1);
    if (trailerIdx < 0) break;
    const prevCh = trailerIdx > 0 ? rawText[trailerIdx - 1] : '\n';
    const afterCh = rawText[trailerIdx + 7] ?? ' ';
    if (/[\s\r\n>]/.test(prevCh) && /[\s\r\n<]/.test(afterCh)) {
      const candidate = extractBalancedPdfDict(rawText, trailerIdx + 7);
      if (candidate && /\/Encrypt\b/.test(candidate)) {
        containerDict = candidate;
        break;
      }
      if (candidate && !containerDict) {
        containerDict = candidate;
      }
    }
    searchEnd = trailerIdx;
  }

  if (!containerDict || !/\/Encrypt\b/.test(containerDict)) {
    const xrefMatch = /<<[\s\S]{0,2048}?\/Type\s*\/XRef[\s\S]{0,2048}?>>/.exec(rawText);
    if (xrefMatch && /\/Encrypt\b/.test(xrefMatch[0])) {
      containerDict = xrefMatch[0];
    }
  }

  if (!containerDict || !/\/Encrypt\b/.test(containerDict)) {
    return null;
  }

  let encryptDictText: string | null = null;
  const refMatch = /\/Encrypt\s+(\d+)\s+(\d+)\s+R\b/.exec(containerDict);
  if (refMatch) {
    const objNum = refMatch[1];
    const genNum = refMatch[2];
    const objRe = new RegExp(`(?:^|[\\r\\n\\s])${objNum}\\s+${genNum}\\s+obj\\b`, 'g');
    let lastObjMatch: RegExpExecArray | null = null;
    let m: RegExpExecArray | null;
    while ((m = objRe.exec(rawText)) !== null) {
      lastObjMatch = m;
    }
    if (lastObjMatch) {
      encryptDictText = extractBalancedPdfDict(rawText, lastObjMatch.index + lastObjMatch[0].length);
    }
  } else if (/\/Encrypt\s*<</.test(containerDict)) {
    const inlineIdx = containerDict.search(/\/Encrypt\s*<</);
    encryptDictText = extractBalancedPdfDict(containerDict, inlineIdx);
  }

  if (!encryptDictText) return null;

  const filterMatch = /\/Filter\s*\/([A-Za-z0-9_.+-]+)/.exec(encryptDictText);
  const vMatch = /\/V\s+(-?\d+)/.exec(encryptDictText);
  const rMatch = /\/R\s+(-?\d+)/.exec(encryptDictText);
  const lenMatch = /\/Length\s+(\d+)/.exec(encryptDictText);
  const pMatch = /\/P\s+(-?\d+)/.exec(encryptDictText);

  const filter = filterMatch ? filterMatch[1] : 'Standard';
  const version = vMatch ? parseInt(vMatch[1], 10) : 1;
  const revision = rMatch ? parseInt(rMatch[1], 10) : version >= 2 ? 3 : 2;
  const keyLength = lenMatch ? parseInt(lenMatch[1], 10) : version >= 2 ? 128 : 40;
  const pSigned = pMatch ? parseInt(pMatch[1], 10) | 0 : -4;
  const oBytes = parsePdfStringTokenAfterKey(encryptDictText, 'O') ?? new Uint8Array(0);
  const uBytes = parsePdfStringTokenAfterKey(encryptDictText, 'U') ?? new Uint8Array(0);

  let fileId = parseFirstPdfArrayStringBytes(containerDict, 'ID');
  if (!fileId) {
    const idRefMatch = /\/ID\s+(\d+)\s+(\d+)\s+R\b/.exec(containerDict);
    if (idRefMatch) {
      const idObjRe = new RegExp(`(?:^|[\\r\\n\\s])${idRefMatch[1]}\\s+${idRefMatch[2]}\\s+obj\\b([\\s\\S]{0,512}?)endobj`);
      const idObjM = idObjRe.exec(rawText);
      if (idObjM) {
        fileId = parseFirstPdfArrayStringBytes(`/ID ${idObjM[1]}`, 'ID');
      }
    }
  }

  return {
    filter,
    version,
    revision,
    keyLength,
    pSigned,
    oBytes,
    uBytes,
    fileId: fileId ?? new Uint8Array(0),
  };
}

function extractEncryptMetadataFromDoc(doc: PDFDocument): IParsedRawEncryptMetadata | null {
  const encEntry = doc.context.trailerInfo.Encrypt;
  if (!encEntry) return null;
  const encDict = encEntry instanceof PDFDict ? encEntry : doc.context.lookupMaybe(encEntry, PDFDict);
  if (!encDict) return null;

  const filterObj = encDict.get(PDFName.of('Filter'));
  const filter = filterObj instanceof PDFName ? filterObj.decodeText() : 'Standard';
  const vObj = encDict.get(PDFName.of('V'));
  const version = vObj instanceof PDFNumber ? vObj.asNumber() : 1;
  const rObj = encDict.get(PDFName.of('R'));
  const revision = rObj instanceof PDFNumber ? rObj.asNumber() : version >= 2 ? 3 : 2;
  const lenObj = encDict.get(PDFName.of('Length'));
  const keyLength = lenObj instanceof PDFNumber ? lenObj.asNumber() : version >= 2 ? 128 : 40;
  const pObj = encDict.get(PDFName.of('P'));
  const pSigned = pObj instanceof PDFNumber ? pObj.asNumber() | 0 : -4;

  const oObj = encDict.get(PDFName.of('O'));
  const oBytes =
    oObj instanceof PDFHexString || oObj instanceof PDFString
      ? extractPdfStringRawBytes(oObj)
      : new Uint8Array(0);
  const uObj = encDict.get(PDFName.of('U'));
  const uBytes =
    uObj instanceof PDFHexString || uObj instanceof PDFString
      ? extractPdfStringRawBytes(uObj)
      : new Uint8Array(0);

  let fileId: Uint8Array = new Uint8Array(0);
  const idEntry = doc.context.trailerInfo.ID;
  const idArr = idEntry instanceof PDFArray ? idEntry : doc.context.lookupMaybe(idEntry, PDFArray);
  if (idArr && idArr.size() > 0) {
    const first = idArr.get(0);
    if (first instanceof PDFHexString || first instanceof PDFString) {
      fileId = extractPdfStringRawBytes(first);
    }
  }

  return {
    filter,
    version,
    revision,
    keyLength,
    pSigned,
    oBytes,
    uBytes,
    fileId,
  };
}

/**
 * Inspects a PDF binary (`Uint8Array`) for `/Encrypt` dictionary metadata,
 * open-password requirement, and decoded `/P` permissions without mutating the input.
 */
export function inspectPdfEncryption(pdfBytes: Uint8Array): IPdfEncryptionInspection {
  const meta = parseRawEncryptFromPdfBytes(pdfBytes);
  if (!meta) {
    return {
      encrypted: false,
      requiresOpenPassword: false,
      permissions: { ...DEFAULT_ALL_PERMISSIONS },
    };
  }

  let requiresOpenPassword = true;
  if (
    meta.filter === 'Standard' &&
    (meta.version === 1 || meta.version === 2) &&
    (meta.revision === 2 || meta.revision === 3) &&
    meta.oBytes.byteLength >= 32 &&
    meta.uBytes.byteLength >= 16
  ) {
    const emptyKey = authenticatePaddedUserPassword(
      padPdfPassword(''),
      meta.oBytes,
      meta.uBytes,
      meta.pSigned,
      meta.fileId,
      meta.revision as 2 | 3,
      meta.keyLength
    );
    requiresOpenPassword = emptyKey === null;
  }

  return {
    encrypted: true,
    requiresOpenPassword,
    filter: meta.filter,
    version: meta.version,
    revision: meta.revision,
    keyLength: meta.keyLength,
    permissionFlagsRaw: meta.pSigned,
    permissions: decodePdfPermissionFlags(meta.pSigned, meta.revision),
  };
}

/**
 * Authenticates `password` (`""`, `userPassword`, or `ownerPassword`) against `/U` and `/O`,
 * decrypts all indirect object strings & streams, strips `/Encrypt` from trailer, and returns
 * clean unencrypted PDF bytes ready for `PDFDocument.load` and `importPdfBytesToUnit`.
 */
export async function decryptPdfBytes(
  pdfBytes: Uint8Array,
  password?: string
): Promise<Uint8Array> {
  let meta = parseRawEncryptFromPdfBytes(pdfBytes);
  const doc = await PDFDocument.load(pdfBytes, {
    ignoreEncryption: true,
    updateMetadata: false,
  });

  if (!meta && doc.isEncrypted) {
    meta = extractEncryptMetadataFromDoc(doc);
  }

  if (!meta) {
    return pdfBytes.slice();
  }

  if (
    meta.filter !== 'Standard' ||
    (meta.version !== 1 && meta.version !== 2) ||
    (meta.revision !== 2 && meta.revision !== 3)
  ) {
    throw new PdfSecurityError(
      'PDF_UNSUPPORTED_ENCRYPTION',
      `Unsupported PDF encryption handler (Filter=/${meta.filter}, V=${meta.version}, R=${meta.revision}).`
    );
  }

  const rev = meta.revision as 2 | 3;
  const emptyOpenKey = authenticatePaddedUserPassword(
    padPdfPassword(''),
    meta.oBytes,
    meta.uBytes,
    meta.pSigned,
    meta.fileId,
    rev,
    meta.keyLength
  );
  const requiresOpenPassword = emptyOpenKey === null;

  const candidatePw = password ?? '';
  if (requiresOpenPassword && candidatePw.length === 0) {
    throw new PdfSecurityError(
      'PDF_PASSWORD_REQUIRED',
      'Encrypted PDF document requires an open password.'
    );
  }

  let encryptionKey: Uint8Array | null = null;
  if (candidatePw.length === 0 && emptyOpenKey) {
    encryptionKey = emptyOpenKey;
  } else {
    encryptionKey = authenticatePaddedUserPassword(
      padPdfPassword(candidatePw),
      meta.oBytes,
      meta.uBytes,
      meta.pSigned,
      meta.fileId,
      rev,
      meta.keyLength
    );
    if (!encryptionKey) {
      encryptionKey = authenticateOwnerPassword(
        candidatePw,
        meta.oBytes,
        meta.uBytes,
        meta.pSigned,
        meta.fileId,
        rev,
        meta.keyLength
      );
    }
  }

  if (!encryptionKey) {
    throw new PdfSecurityError(
      'PDF_INVALID_PASSWORD',
      'Incorrect password for encrypted PDF document.'
    );
  }

  const encryptRef =
    doc.context.trailerInfo.Encrypt instanceof PDFRef ? doc.context.trailerInfo.Encrypt : null;
  const idRef =
    doc.context.trailerInfo.ID instanceof PDFRef ? doc.context.trailerInfo.ID : null;

  for (const [ref, obj] of doc.context.enumerateIndirectObjects()) {
    if (
      encryptRef &&
      ref.objectNumber === encryptRef.objectNumber &&
      ref.generationNumber === encryptRef.generationNumber
    ) {
      continue;
    }
    if (
      idRef &&
      ref.objectNumber === idRef.objectNumber &&
      ref.generationNumber === idRef.generationNumber
    ) {
      continue;
    }

    const objKey = buildObjectEncryptionKey(encryptionKey, ref.objectNumber, ref.generationNumber);

    if (obj instanceof PDFRawStream) {
      transformPdfObjectStringsWithRc4(obj.dict, objKey);
      const decryptedStream = rc4Bytes(objKey, obj.contents);
      obj.dict.set(PDFName.of('Length'), PDFNumber.of(decryptedStream.byteLength));
      doc.context.assign(ref, PDFRawStream.of(obj.dict, decryptedStream));
    } else if (obj instanceof PDFStream) {
      transformPdfObjectStringsWithRc4(obj.dict, objKey);
      const decryptedStream = rc4Bytes(objKey, obj.getContents());
      obj.dict.set(PDFName.of('Length'), PDFNumber.of(decryptedStream.byteLength));
      doc.context.assign(ref, PDFRawStream.of(obj.dict, decryptedStream));
    } else {
      const next = transformPdfObjectStringsWithRc4(obj, objKey);
      if (next !== obj) {
        doc.context.assign(ref, next);
      }
    }
  }

  delete doc.context.trailerInfo.Encrypt;
  if (encryptRef) {
    doc.context.delete(encryptRef);
  }

  return await doc.save({ useObjectStreams: false, updateFieldAppearances: false });
}

/**
 * Verifies PDF encryption status and returns unencrypted PDF bytes (throwing `PdfSecurityError`
 * if an open password is required and missing or if the provided password is invalid).
 */
export async function verifyAndDecryptPdfBytes(
  pdfBytes: Uint8Array,
  password?: string
): Promise<Uint8Array> {
  const inspection = inspectPdfEncryption(pdfBytes);
  if (!inspection.encrypted) {
    return pdfBytes;
  }
  return decryptPdfBytes(pdfBytes, password);
}
