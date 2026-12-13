import { generateRandomId, Tools } from '@univerjs/core';
import {
  decodePDFRawStream,
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFNumber,
  type PDFObject,
  PDFRawStream,
  PDFRef,
  PDFString,
} from 'pdf-lib';
import type {
  IPdfBookmarkItem,
  IPdfLayer,
  IPdfListElement,
  IPdfPageElement,
  IPdfTableElement,
  IPdfTextElement,
  IPdfUnitData,
} from '../types/pdf-data';
import {
  extractPdfTableThemeFromElement,
  PdfElementType,
  resolvePdfTableThemePreset,
} from '../types/pdf-data';
import { importAcroFormPdfToUnit } from './pdf-advanced-tools';
import {
  decryptPdfBytes,
  inspectPdfEncryption,
  type IPdfEncryptionInspection,
  PdfSecurityError,
  type PdfSecurityErrorCode,
  verifyAndDecryptPdfBytes,
} from './pdf-security';

export {
  decryptPdfBytes,
  inspectPdfEncryption,
  type IPdfEncryptionInspection,
  PdfSecurityError,
  type PdfSecurityErrorCode,
  verifyAndDecryptPdfBytes,
};

export interface IPdfImportBytesOptions {
  /** Optional open/owner password for encrypted PDFs */
  password?: string;
  /** Optional explicit unit ID */
  unitId?: string;
  /** Optional document name override */
  name?: string;
  /** Alias for `name` */
  title?: string;
  /** Optional source file name recorded on `sourceDocumentRef.fileName` */
  fileName?: string;
  /**
   * When `true`, also promotes extracted native text spans into editable `TEXT` elements
   * on pages that have no editable elements yet. Defaults to `false` (spans preserved in `nativeTextSpansByPage`).
   */
  promoteNativeTextToElements?: boolean;
}

function hasPdfMagicHeader(bytes: Uint8Array): boolean {
  if (!bytes || bytes.byteLength < 5) return false;
  const maxScan = Math.min(bytes.byteLength - 5, 1024);
  for (let i = 0; i <= maxScan; i++) {
    if (
      bytes[i] === 0x25 &&
      bytes[i + 1] === 0x50 &&
      bytes[i + 2] === 0x44 &&
      bytes[i + 3] === 0x46 &&
      bytes[i + 4] === 0x2d
    ) {
      return true;
    }
  }
  return false;
}

function decodePdfTextValue(obj: unknown): string {
  if (obj instanceof PDFHexString || obj instanceof PDFString || obj instanceof PDFName) {
    return obj.decodeText();
  }
  return '';
}

function extractOutlinesBookmarksFromDoc(doc: PDFDocument): IPdfBookmarkItem[] {
  const outlinesRef = doc.catalog.get(PDFName.of('Outlines'));
  const outlinesDict = doc.context.lookupMaybe(outlinesRef, PDFDict);
  if (!outlinesDict) return [];

  const pages = doc.getPages();
  const pageRefKeyToIdx = new Map<string, number>();
  pages.forEach((p, idx) => {
    pageRefKeyToIdx.set(`${p.ref.objectNumber}:${p.ref.generationNumber}`, idx);
  });

  const resolveDest = (itemDict: PDFDict): { pageIndex: number; topPt?: number } => {
    let destObj = itemDict.get(PDFName.of('Dest'));
    if (!destObj) {
      const actionDict = doc.context.lookupMaybe(itemDict.get(PDFName.of('A')), PDFDict);
      if (actionDict) {
        destObj = actionDict.get(PDFName.of('D'));
      }
    }
    const destArr = doc.context.lookupMaybe(destObj, PDFArray);
    if (!destArr || destArr.size() === 0) return { pageIndex: 0 };

    const pRef = destArr.get(0);
    let pageIndex = 0;
    if (pRef instanceof PDFRef) {
      pageIndex = pageRefKeyToIdx.get(`${pRef.objectNumber}:${pRef.generationNumber}`) ?? 0;
    } else if (pRef instanceof PDFNumber) {
      pageIndex = Math.max(0, Math.min(pages.length - 1, Math.floor(pRef.asNumber())));
    }

    let topPt: number | undefined;
    if (destArr.size() >= 4) {
      const yObj = destArr.get(3);
      if (yObj instanceof PDFNumber && pages[pageIndex]) {
        const pageHeight = pages[pageIndex].getHeight();
        topPt = Math.round(Math.max(0, pageHeight - yObj.asNumber()) * 100) / 100;
      }
    }
    return { pageIndex, topPt };
  };

  const visited = new Set<string>();
  const walkLevel = (firstRef: PDFObject | undefined): IPdfBookmarkItem[] => {
    const list: IPdfBookmarkItem[] = [];
    let cur: PDFObject | undefined = firstRef;
    while (cur) {
      if (cur instanceof PDFRef) {
        const key = `${cur.objectNumber}:${cur.generationNumber}`;
        if (visited.has(key)) break;
        visited.add(key);
      }
      const itemDict = cur instanceof PDFDict ? cur : doc.context.lookupMaybe(cur, PDFDict);
      if (!itemDict) break;

      const title = decodePdfTextValue(itemDict.get(PDFName.of('Title'))) || 'Bookmark';
      const { pageIndex, topPt } = resolveDest(itemDict);
      const childFirst = itemDict.get(PDFName.of('First'));
      const children = childFirst ? walkLevel(childFirst) : [];

      const bm: IPdfBookmarkItem = {
        id: `bm-${generateRandomId(6)}`,
        title,
        pageIndex,
        ...(topPt !== undefined ? { topOffsetPt: topPt, topPt } : {}),
        ...(children.length > 0 ? { children } : {}),
      };
      list.push(bm);

      const nextRef = itemDict.get(PDFName.of('Next'));
      if (!nextRef || nextRef === cur) break;
      cur = nextRef;
    }
    return list;
  };

  return walkLevel(outlinesDict.get(PDFName.of('First')));
}

function extractLayersFromDoc(doc: PDFDocument): IPdfLayer[] {
  const ocProps = doc.context.lookupMaybe(doc.catalog.get(PDFName.of('OCProperties')), PDFDict);
  if (!ocProps) return [];
  const ocgsArr = doc.context.lookupMaybe(ocProps.get(PDFName.of('OCGs')), PDFArray);
  if (!ocgsArr || ocgsArr.size() === 0) return [];

  const defaultCfg = doc.context.lookupMaybe(ocProps.get(PDFName.of('D')), PDFDict);
  const offRefKeys = new Set<string>();
  const lockedRefKeys = new Set<string>();

  if (defaultCfg) {
    const offArr = doc.context.lookupMaybe(defaultCfg.get(PDFName.of('OFF')), PDFArray);
    if (offArr) {
      for (let i = 0; i < offArr.size(); i++) {
        const r = offArr.get(i);
        if (r instanceof PDFRef) offRefKeys.add(`${r.objectNumber}:${r.generationNumber}`);
      }
    }
    const lockedArr = doc.context.lookupMaybe(defaultCfg.get(PDFName.of('Locked')), PDFArray);
    if (lockedArr) {
      for (let i = 0; i < lockedArr.size(); i++) {
        const r = lockedArr.get(i);
        if (r instanceof PDFRef) lockedRefKeys.add(`${r.objectNumber}:${r.generationNumber}`);
      }
    }
  }

  const out: IPdfLayer[] = [];
  for (let i = 0; i < ocgsArr.size(); i++) {
    const entry = ocgsArr.get(i);
    const key = entry instanceof PDFRef ? `${entry.objectNumber}:${entry.generationNumber}` : '';
    const dict = entry instanceof PDFDict ? entry : doc.context.lookupMaybe(entry, PDFDict);
    if (!dict) continue;
    const name = decodePdfTextValue(dict.get(PDFName.of('Name'))) || `Layer ${i + 1}`;
    let printable = true;
    const usage = doc.context.lookupMaybe(dict.get(PDFName.of('Usage')), PDFDict);
    if (usage) {
      const printDict = doc.context.lookupMaybe(usage.get(PDFName.of('Print')), PDFDict);
      if (printDict && decodePdfTextValue(printDict.get(PDFName.of('PrintState'))) === 'OFF') {
        printable = false;
      }
    }
    out.push({
      id: `layer-${generateRandomId(6)}`,
      name,
      visible: key ? !offRefKeys.has(key) : true,
      locked: key ? lockedRefKeys.has(key) : false,
      printable,
    });
  }
  return out;
}

/**
 * Verifies & decrypts an input PDF binary (supporting Standard Security Handler RC4 encryption)
 * and imports pages, native text spans, AcroForm widgets, `/Outlines` bookmarks, and `/OCProperties` layers
 * into an editable `IPdfUnitData` snapshot.
 */
export async function importPdfBytesToUnit(
  pdfBytes: Uint8Array,
  options?: IPdfImportBytesOptions
): Promise<IPdfUnitData> {
  if (!hasPdfMagicHeader(pdfBytes)) {
    throw new Error('Invalid PDF binary: missing %PDF- header signature.');
  }

  const encryptionInspection = inspectPdfEncryption(pdfBytes);
  const decryptedBytes = await verifyAndDecryptPdfBytes(pdfBytes, options?.password);

  const unitTitle = options?.name ?? options?.title;
  const unit = await importAcroFormPdfToUnit(decryptedBytes, {
    unitId: options?.unitId,
    title: unitTitle,
  });

  if (options?.fileName && unit.sourceDocumentRef) {
    unit.sourceDocumentRef.fileName = options.fileName;
  }

  try {
    const doc = await PDFDocument.load(decryptedBytes, { updateMetadata: false });
    const parsedBookmarks = extractOutlinesBookmarksFromDoc(doc);
    if (parsedBookmarks.length > 0) {
      unit.bookmarks = Tools.deepClone(parsedBookmarks);
      unit.metadata = {
        ...(unit.metadata ?? {}),
        bookmarks: Tools.deepClone(parsedBookmarks),
      };
    }

    const parsedLayers = extractLayersFromDoc(doc);
    if (parsedLayers.length > 0) {
      unit.layers = Tools.deepClone(parsedLayers);
    }

    // Recover native TABLE (`themeId`, `themeOptions`) & LIST (`listPreset`, `startNumber`, `itemLevels`)
    // structured elements from ISO 32000-1 `/PieceInfo -> /UniverPdf -> /Private` when present
    const pieceInfo = doc.context.lookupMaybe(doc.catalog.get(PDFName.of('PieceInfo')), PDFDict);
    const univerPiece = pieceInfo
      ? doc.context.lookupMaybe(pieceInfo.get(PDFName.of('UniverPdf')), PDFDict)
      : undefined;
    const privateStreamObj = univerPiece
      ? doc.context.lookup(univerPiece.get(PDFName.of('Private')))
      : undefined;
    if (privateStreamObj instanceof PDFRawStream) {
      const decodedBytes = decodePDFRawStream(privateStreamObj).decode();
      const parsedPayload = JSON.parse(new TextDecoder('utf-8').decode(decodedBytes)) as {
        version?: number;
        elementsByPageIndex?: Record<string, IPdfPageElement[]>;
      };
      const byPageIndex = parsedPayload?.elementsByPageIndex ?? {};
      for (const [rawIdx, list] of Object.entries(byPageIndex)) {
        const pIdx = Number(rawIdx);
        if (!Number.isInteger(pIdx) || pIdx < 0 || pIdx >= unit.document.pageOrder.length) continue;
        if (!Array.isArray(list) || list.length === 0) continue;
        const pid = unit.document.pageOrder[pIdx];
        if (!unit.editState.elementsByPage[pid]) unit.editState.elementsByPage[pid] = {};
        if (!unit.editState.elementOrderByPage[pid]) unit.editState.elementOrderByPage[pid] = [];
        const pageSpans = unit.editState.nativeTextSpansByPage?.[pid] ?? [];

        for (const rawEl of list) {
          if (!rawEl || (rawEl.type !== PdfElementType.TABLE && rawEl.type !== PdfElementType.LIST)) {
            continue;
          }
          const restored = Tools.deepClone(rawEl);
          const elId =
            restored.id && !unit.editState.elementsByPage[pid][restored.id]
              ? restored.id
              : `el-${generateRandomId(6)}`;
          restored.id = elId;

          if (restored.type === PdfElementType.TABLE) {
            const tbl = restored as IPdfTableElement;
            const extracted = extractPdfTableThemeFromElement(tbl);
            if (extracted.themeId !== null) {
              tbl.themeId = extracted.themeId;
            }
            if (extracted.hasExplicitTheme) {
              tbl.themeOptions = { ...extracted.themeOptions };
              const preset = extracted.themeId
                ? resolvePdfTableThemePreset(extracted.themeId)
                : undefined;
              tbl.metadata = {
                ...(tbl.metadata ?? {}),
                ...(extracted.themeId ? { themePresetId: extracted.themeId } : {}),
                tableTheme: {
                  styleId: extracted.themeId,
                  options: { ...extracted.themeOptions },
                },
                ...(preset ? { tableThemePreset: Tools.deepClone(preset) } : {}),
              };
            }
          } else if (restored.type === PdfElementType.LIST) {
            const lst = restored as IPdfListElement;
            const preset = lst.listPreset ?? lst.presetId;
            if (preset) {
              lst.listPreset = preset;
              lst.presetId = preset;
            }
          }

          unit.editState.elementsByPage[pid][elId] = restored;
          if (!unit.editState.elementOrderByPage[pid].includes(elId)) {
            unit.editState.elementOrderByPage[pid].push(elId);
          }

          // Suppress overlapping native text spans inside the recovered structured element box
          const bLeft = restored.transform.left - 2;
          const bTop = restored.transform.top - 2;
          const bRight = restored.transform.left + restored.transform.width + 2;
          const bBottom = restored.transform.top + restored.transform.height + 2;
          for (const sp of pageSpans) {
            const cx = sp.left + sp.width / 2;
            const cy = sp.top + sp.height / 2;
            if (cx >= bLeft && cx <= bRight && cy >= bTop && cy <= bBottom) {
              sp.suppressed = true;
            }
          }
        }
      }
      if (unit.metadata?.nativeTextSpansByPage && unit.editState.nativeTextSpansByPage) {
        unit.metadata.nativeTextSpansByPage = Tools.deepClone(unit.editState.nativeTextSpansByPage);
      }
    }

    if (unitTitle === undefined) {
      const docTitle = doc.getTitle();
      if (docTitle) {
        unit.name = docTitle;
      } else if (options?.fileName) {
        unit.name = options.fileName.replace(/\.pdf$/i, '');
      }
    }
  } catch {
    // Non-fatal catalog metadata inspection
  }

  if (encryptionInspection.encrypted) {
    unit.metadata = {
      ...(unit.metadata ?? {}),
      importedEncryptionInfo: {
        encrypted: true,
        requiresOpenPassword: encryptionInspection.requiresOpenPassword,
        keyLength: encryptionInspection.keyLength,
        permissions: { ...encryptionInspection.permissions },
      },
    };
  }

  if (options?.promoteNativeTextToElements) {
    const spansByPage = unit.editState.nativeTextSpansByPage ?? {};
    for (const pageId of unit.document.pageOrder) {
      const pageSpans = spansByPage[pageId] ?? [];
      if (!unit.editState.elementsByPage[pageId]) {
        unit.editState.elementsByPage[pageId] = {};
      }
      if (!unit.editState.elementOrderByPage[pageId]) {
        unit.editState.elementOrderByPage[pageId] = [];
      }
      for (const span of pageSpans) {
        if (span.suppressed) continue;
        span.suppressed = true;
        const elId = `el-${generateRandomId(6)}`;
        const textEl: IPdfTextElement = {
          id: elId,
          type: PdfElementType.TEXT,
          name: 'Imported Text',
          content: span.text,
          metadata: { promotedFromNativeSpanId: span.id },
          transform: {
            left: span.left,
            top: span.top,
            width: span.width,
            height: span.height,
            angle: 0,
          },
          style: {
            fontFamily: 'Inter, PingFang SC, Microsoft YaHei, sans-serif',
            fontSize: span.fontSize,
            fontWeight: 'normal',
            color: '#1B1C1F',
            textAlign: 'left',
            verticalAlign: 'middle',
            lineHeight: 1.2,
            padding: 0,
          },
        };
        unit.editState.elementsByPage[pageId][elId] = textEl;
        unit.editState.elementOrderByPage[pageId].push(elId);
      }
    }
    if (unit.metadata?.nativeTextSpansByPage) {
      unit.metadata.nativeTextSpansByPage = Tools.deepClone(spansByPage);
    }
  }

  return unit;
}
