import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFRawStream,
  PDFRef,
  PDFString,
  rgb,
  StandardFonts,
} from 'pdf-lib';
import type { IPdfUnitData } from '../types/pdf-data';
import { exportPdfBytes, type IPdfExportOptions } from './pdf-exporter';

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

function toUtf8Bytes(input: Uint8Array | string): Uint8Array {
  if (input instanceof Uint8Array) return input;
  return new TextEncoder().encode(input);
}

function bytesToHex(bytes: Uint8Array): string {
  let hex = '';
  for (let i = 0; i < bytes.length; i++) {
    hex += bytes[i].toString(16).padStart(2, '0');
  }
  return hex;
}

/**
 * Pure-TypeScript synchronous FIPS 180-4 SHA-256 digest (`Uint8Array`),
 * operating in any browser, worker, or server JS runtime with zero Node `crypto` imports.
 */
export function sha256BytesSync(input: Uint8Array | string): Uint8Array {
  const msg = toUtf8Bytes(input);
  const msgLen = msg.byteLength;
  const bitLenHi = Math.floor((msgLen * 8) / 0x100000000);
  const bitLenLo = (msgLen * 8) >>> 0;

  const paddedLen = Math.ceil((msgLen + 9) / 64) * 64;
  const padded = new Uint8Array(paddedLen);
  padded.set(msg, 0);
  padded[msgLen] = 0x80;

  const view = new DataView(padded.buffer);
  view.setUint32(paddedLen - 8, bitLenHi, false);
  view.setUint32(paddedLen - 4, bitLenLo, false);

  let h0 = 0x6a09e667;
  let h1 = 0xbb67ae85;
  let h2 = 0x3c6ef372;
  let h3 = 0xa54ff53a;
  let h4 = 0x510e527f;
  let h5 = 0x9b05688c;
  let h6 = 0x1f83d9ab;
  let h7 = 0x5be0cd19;

  const w = new Uint32Array(64);

  for (let offset = 0; offset < paddedLen; offset += 64) {
    for (let i = 0; i < 16; i++) {
      w[i] = view.getUint32(offset + i * 4, false);
    }
    for (let i = 16; i < 64; i++) {
      const s0 = (rotr32(w[i - 15], 7) ^ rotr32(w[i - 15], 18) ^ (w[i - 15] >>> 3)) >>> 0;
      const s1 = (rotr32(w[i - 2], 17) ^ rotr32(w[i - 2], 19) ^ (w[i - 2] >>> 10)) >>> 0;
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
      const S1 = (rotr32(e, 6) ^ rotr32(e, 11) ^ rotr32(e, 25)) >>> 0;
      const ch = ((e & f) ^ (~e & g)) >>> 0;
      const temp1 = (h + S1 + ch + SHA256_K[i] + w[i]) >>> 0;
      const S0 = (rotr32(a, 2) ^ rotr32(a, 13) ^ rotr32(a, 22)) >>> 0;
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

  const out = new Uint8Array(32);
  const outView = new DataView(out.buffer);
  outView.setUint32(0, h0, false);
  outView.setUint32(4, h1, false);
  outView.setUint32(8, h2, false);
  outView.setUint32(12, h3, false);
  outView.setUint32(16, h4, false);
  outView.setUint32(20, h5, false);
  outView.setUint32(24, h6, false);
  outView.setUint32(28, h7, false);
  return out;
}

/**
 * Pure-TypeScript synchronous lowercase hex SHA-256 digest.
 */
export function sha256HexSync(input: Uint8Array | string): string {
  return bytesToHex(sha256BytesSync(input));
}

/**
 * Asynchronous SHA-256 hex digest using standard WebCrypto `SubtleCrypto` when available,
 * falling back seamlessly to `sha256HexSync` in restricted runtimes.
 */
export async function sha256Hex(input: Uint8Array | string): Promise<string> {
  const bytes = toUtf8Bytes(input);
  const subtle = typeof globalThis !== 'undefined' ? globalThis.crypto?.subtle : undefined;
  if (subtle && typeof subtle.digest === 'function') {
    try {
      const copy = new Uint8Array(bytes.byteLength);
      copy.set(bytes);
      const digestBuf = await subtle.digest('SHA-256', copy.buffer);
      return bytesToHex(new Uint8Array(digestBuf));
    } catch {
      return sha256HexSync(bytes);
    }
  }
  return sha256HexSync(bytes);
}

/**
 * Deterministic key-sorted JSON serializer ensuring canonical digest stability regardless of property insertion order.
 */
export function canonicalJsonStringify(value: unknown): string {
  if (value === null || value === undefined) return 'null';
  if (typeof value === 'boolean' || typeof value === 'number') {
    return Number.isNaN(value as number) ? 'null' : JSON.stringify(value);
  }
  if (typeof value === 'string') return JSON.stringify(value);
  if (value instanceof Uint8Array) {
    return JSON.stringify(`uint8:${bytesToHex(value)}`);
  }
  if (Array.isArray(value)) {
    return `[${value.map((item) => canonicalJsonStringify(item)).join(',')}]`;
  }
  if (typeof value === 'object') {
    const record = value as Record<string, unknown>;
    const keys = Object.keys(record)
      .filter((k) => record[k] !== undefined)
      .sort();
    return `{${keys.map((k) => `${JSON.stringify(k)}:${canonicalJsonStringify(record[k])}`).join(',')}}`;
  }
  return JSON.stringify(String(value));
}

export interface IPdfAuditSealOptions {
  signer: string;
  reason?: string;
  organization?: string;
  signedAt?: string;
  /** Stamps a subtle tamper-evident verification footer/badge across exported pages (default `true`) */
  stampAuditFooter?: boolean;
  exportOptions?: IPdfExportOptions;
}

export interface IPdfSignedAuditResult {
  pdfBytes: Uint8Array;
  digestHex: string;
  signedAt: string;
}

export interface IPdfAuditVerificationResult {
  signed: boolean;
  validSignatureStructure: boolean;
  signer?: string;
  organization?: string;
  reason?: string;
  signedAt?: string;
  digestHex?: string;
}

interface IEmbeddedAuditSealRecord {
  v: 1;
  alg: 'SHA-256';
  signer: string;
  organization?: string;
  reason?: string;
  signedAt: string;
  payloadDigestHex: string;
  contentDigestHex: string;
  pageCount: number;
  digestHex: string;
}

const AUDIT_SUBJECT_PREFIX = 'UNIVER-PDF-AUDIT-SEAL:SHA256:';
const AUDIT_INFO_KEY = 'UniverAuditSeal';

function computePdfPageStreamsDigestHex(pdfDoc: PDFDocument): string {
  const pages = pdfDoc.getPages();
  const chunks: Uint8Array[] = [];
  let totalLen = 0;

  const pushChunk = (arr: Uint8Array) => {
    chunks.push(arr);
    totalLen += arr.byteLength;
  };

  for (let i = 0; i < pages.length; i++) {
    const p = pages[i];
    const { width, height } = p.getSize();
    pushChunk(toUtf8Bytes(`P${i}:${Math.round(width * 100)}x${Math.round(height * 100)}|`));

    const contentsObj = p.node.get(PDFName.of('Contents'));
    const appendStreamRef = (obj: unknown) => {
      const resolved = obj instanceof PDFRef ? pdfDoc.context.lookup(obj) : obj;
      if (resolved instanceof PDFRawStream) {
        pushChunk(resolved.contents);
      } else if (resolved instanceof PDFArray) {
        for (let idx = 0; idx < resolved.size(); idx++) {
          appendStreamRef(resolved.get(idx));
        }
      } else if (resolved) {
        pushChunk(toUtf8Bytes(resolved.toString()));
      }
    };
    appendStreamRef(contentsObj);
    pushChunk(toUtf8Bytes(';'));
  }

  const merged = new Uint8Array(totalLen);
  let offset = 0;
  for (const c of chunks) {
    merged.set(c, offset);
    offset += c.byteLength;
  }
  return sha256HexSync(merged);
}

function computeCanonicalEnvelopeDigestHex(params: {
  signer: string;
  organization?: string;
  reason?: string;
  signedAt: string;
  payloadDigestHex: string;
  contentDigestHex: string;
  pageCount: number;
}): string {
  return sha256HexSync(
    canonicalJsonStringify({
      v: 1,
      alg: 'SHA-256',
      signer: params.signer,
      organization: params.organization ?? '',
      reason: params.reason ?? '',
      signedAt: params.signedAt,
      payloadDigestHex: params.payloadDigestHex,
      contentDigestHex: params.contentDigestHex,
      pageCount: params.pageCount,
    })
  );
}

/**
 * Exports a PDF binary sealed with a deterministic SHA-256 cryptographic audit digest
 * over the canonical template snapshot, bound data, rendered page streams, and signer metadata.
 */
export async function exportSignedPdfWithAuditSeal(
  unitData: IPdfUnitData,
  data: Record<string, unknown> | undefined,
  sealOptions: IPdfAuditSealOptions
): Promise<IPdfSignedAuditResult> {
  const signer = (sealOptions?.signer || '').trim();
  if (!signer) {
    throw new Error('[UniverPdfs] Audit seal requires a non-empty `signer` identity.');
  }

  const signedAt = sealOptions.signedAt || new Date().toISOString();
  const effectiveData = data !== undefined ? data : (unitData.metadata?.sampleData ?? null);

  const canonicalPayload = canonicalJsonStringify({
    schema: 'univer-pdf-audit-payload-v1',
    unitId: unitData.id,
    name: unitData.name,
    document: unitData.document,
    editState: unitData.editState,
    data: effectiveData,
    signer,
    organization: sealOptions.organization ?? '',
    reason: sealOptions.reason ?? '',
    signedAt,
  });
  const payloadDigestHex = await sha256Hex(canonicalPayload);

  const basePdfBytes = await exportPdfBytes(unitData, data, sealOptions.exportOptions);
  const workingDoc = await PDFDocument.load(basePdfBytes);

  if (sealOptions.stampAuditFooter !== false) {
    const fontBold = await workingDoc.embedFont(StandardFonts.HelveticaBold);
    const fontReg = await workingDoc.embedFont(StandardFonts.Helvetica);
    const pages = workingDoc.getPages();
    const asciiSigner = signer.replace(/[^\x20-\x7E]/g, '').trim();
    const signerTag = asciiSigner || `ID#${sha256HexSync(signer).slice(0, 8)}`;

    for (let i = 0; i < pages.length; i++) {
      const page = pages[i];
      const pageWidth = page.getWidth();
      const barLeft = Math.min(16, pageWidth * 0.04);
      const barWidth = Math.max(80, pageWidth - barLeft * 2);

      page.drawRectangle({
        x: barLeft,
        y: 3.5,
        width: barWidth,
        height: 10.5,
        color: rgb(0.97, 0.98, 0.99),
        borderColor: rgb(0.76, 0.82, 0.9),
        borderWidth: 0.45,
        opacity: 0.94,
      });

      page.drawText('SHA-256 SEAL', {
        x: barLeft + 4,
        y: 6.4,
        size: 5.5,
        font: fontBold,
        color: rgb(0.11, 0.25, 0.68),
      });

      const detailText = `Signer: ${signerTag} | ${signedAt} | Payload SHA-256: ${payloadDigestHex.slice(0, 24)}...`;
      page.drawText(detailText, {
        x: barLeft + 48,
        y: 6.4,
        size: 5.3,
        font: fontReg,
        color: rgb(0.28, 0.34, 0.42),
        maxWidth: Math.max(40, barWidth - 52),
      });
    }
  }

  // Persist page streams into deterministic Flate-encoded PDFRawStreams prior to computing stream digest
  const preSealBytes = await workingDoc.save({ updateFieldAppearances: false });
  const finalizedDoc = await PDFDocument.load(preSealBytes);
  const pageCount = finalizedDoc.getPageCount();
  const contentDigestHex = computePdfPageStreamsDigestHex(finalizedDoc);

  const digestHex = computeCanonicalEnvelopeDigestHex({
    signer,
    organization: sealOptions.organization,
    reason: sealOptions.reason,
    signedAt,
    payloadDigestHex,
    contentDigestHex,
    pageCount,
  });

  // Cross-verify sync pure-TS digest with async SubtleCrypto when available
  const subtleCheckHex = await sha256Hex(digestHex);
  if (subtleCheckHex !== sha256HexSync(digestHex)) {
    throw new Error('[UniverPdfs] SHA-256 runtime self-test mismatch.');
  }

  const record: IEmbeddedAuditSealRecord = {
    v: 1,
    alg: 'SHA-256',
    signer,
    ...(sealOptions.organization ? { organization: sealOptions.organization } : {}),
    ...(sealOptions.reason ? { reason: sealOptions.reason } : {}),
    signedAt,
    payloadDigestHex,
    contentDigestHex,
    pageCount,
    digestHex,
  };

  finalizedDoc.setAuthor(signer);
  finalizedDoc.setSubject(`${AUDIT_SUBJECT_PREFIX}${digestHex}`);
  finalizedDoc.setKeywords([
    'univer-pdf-audit-seal',
    `sha256:${digestHex}`,
    `signer:${signer}`,
    ...(sealOptions.organization ? [`org:${sealOptions.organization}`] : []),
  ]);

  const infoRef = finalizedDoc.context.trailerInfo.Info;
  if (infoRef) {
    const infoDict = finalizedDoc.context.lookup(infoRef, PDFDict);
    infoDict.set(PDFName.of(AUDIT_INFO_KEY), PDFHexString.fromText(JSON.stringify(record)));
  }

  const signedPdfBytes = await finalizedDoc.save({ updateFieldAppearances: false });
  return {
    pdfBytes: signedPdfBytes,
    digestHex,
    signedAt,
  };
}

/**
 * Parses an exported PDF binary via `PDFDocument.load`, inspects the embedded `/UniverAuditSeal`
 * metadata dictionary & subject digest, and cryptographically verifies page content stream integrity.
 */
export async function verifyPdfAuditSeal(pdfBytes: Uint8Array): Promise<IPdfAuditVerificationResult> {
  try {
    const doc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
    const subject = doc.getSubject() ?? '';
    const infoRef = doc.context.trailerInfo.Info;

    let rawSealJson: string | null = null;
    if (infoRef) {
      const infoDict = doc.context.lookupMaybe(infoRef, PDFDict);
      const customEntry = infoDict?.get(PDFName.of(AUDIT_INFO_KEY));
      if (customEntry instanceof PDFHexString || customEntry instanceof PDFString) {
        rawSealJson = customEntry.decodeText();
      }
    }

    if (!rawSealJson) {
      if (subject.startsWith(AUDIT_SUBJECT_PREFIX)) {
        const fallbackDigest = subject.slice(AUDIT_SUBJECT_PREFIX.length).trim();
        return {
          signed: true,
          validSignatureStructure: false,
          signer: doc.getAuthor(),
          digestHex: fallbackDigest || undefined,
        };
      }
      return {
        signed: false,
        validSignatureStructure: false,
      };
    }

    let parsed: Partial<IEmbeddedAuditSealRecord>;
    try {
      parsed = JSON.parse(rawSealJson);
    } catch {
      return {
        signed: true,
        validSignatureStructure: false,
      };
    }

    const hex64Re = /^[0-9a-f]{64}$/;
    const hasRequiredFields =
      parsed.v === 1 &&
      parsed.alg === 'SHA-256' &&
      typeof parsed.signer === 'string' &&
      parsed.signer.trim().length > 0 &&
      typeof parsed.signedAt === 'string' &&
      !Number.isNaN(Date.parse(parsed.signedAt)) &&
      typeof parsed.payloadDigestHex === 'string' &&
      hex64Re.test(parsed.payloadDigestHex) &&
      typeof parsed.contentDigestHex === 'string' &&
      hex64Re.test(parsed.contentDigestHex) &&
      typeof parsed.digestHex === 'string' &&
      hex64Re.test(parsed.digestHex) &&
      typeof parsed.pageCount === 'number' &&
      parsed.pageCount === doc.getPageCount();

    if (!hasRequiredFields) {
      return {
        signed: true,
        validSignatureStructure: false,
        signer: typeof parsed.signer === 'string' ? parsed.signer : undefined,
        organization: typeof parsed.organization === 'string' ? parsed.organization : undefined,
        reason: typeof parsed.reason === 'string' ? parsed.reason : undefined,
        signedAt: typeof parsed.signedAt === 'string' ? parsed.signedAt : undefined,
        digestHex: typeof parsed.digestHex === 'string' ? parsed.digestHex : undefined,
      };
    }

    const actualContentDigestHex = computePdfPageStreamsDigestHex(doc);
    const recomputedDigestHex = computeCanonicalEnvelopeDigestHex({
      signer: parsed.signer!,
      organization: parsed.organization,
      reason: parsed.reason,
      signedAt: parsed.signedAt!,
      payloadDigestHex: parsed.payloadDigestHex!,
      contentDigestHex: actualContentDigestHex,
      pageCount: doc.getPageCount(),
    });

    const subjectMatches = subject === `${AUDIT_SUBJECT_PREFIX}${parsed.digestHex}`;
    const authorMatches = (doc.getAuthor() ?? '') === parsed.signer;
    const valid =
      actualContentDigestHex === parsed.contentDigestHex &&
      recomputedDigestHex === parsed.digestHex &&
      subjectMatches &&
      authorMatches;

    return {
      signed: true,
      validSignatureStructure: valid,
      signer: parsed.signer,
      ...(parsed.organization ? { organization: parsed.organization } : {}),
      ...(parsed.reason ? { reason: parsed.reason } : {}),
      signedAt: parsed.signedAt,
      digestHex: parsed.digestHex,
    };
  } catch {
    return {
      signed: false,
      validSignatureStructure: false,
    };
  }
}

export {
  exportSignedPdfWithAuditSeal as signPdfWithAuditDigest,
  verifyPdfAuditSeal as verifyPdfAuditDigest,
};
