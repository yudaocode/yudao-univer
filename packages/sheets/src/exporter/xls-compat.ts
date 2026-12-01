import {
  CellValueType,
  generateRandomId,
  type ICellData,
  type IRange,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  LocaleType,
  type Nullable,
} from '@univerjs/core';
import { cellCoordsToA1, colIndexToLetter } from '../utils/sheet-dataset-engine';

const OLE2_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;
const ENDOFCHAIN = -2; // 0xFFFFFFFE
const FREESECT = -1; // 0xFFFFFFFF
const FATSECT = -3; // 0xFFFFFFFD

function escapeXml(str: string): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function unescapeXml(str: string): string {
  return String(str ?? '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

function decodeUtf16Le(bytes: Uint8Array, start: number, charCount: number): string {
  let out = '';
  const end = Math.min(bytes.length - 1, start + charCount * 2);
  for (let p = start; p < end; p += 2) {
    out += String.fromCharCode(bytes[p] | (bytes[p + 1] << 8));
  }
  return out;
}

function decodeLatin1(bytes: Uint8Array, start: number, charCount: number): string {
  let out = '';
  const end = Math.min(bytes.length, start + charCount);
  for (let p = start; p < end; p++) {
    out += String.fromCharCode(bytes[p]);
  }
  return out;
}

/**
 * Decodes a 32-bit BIFF8 `RK` value into an IEEE-754 number:
 * - bit 1 === 1: signed 30-bit integer (`rk >> 2`)
 * - bit 1 === 0: top 30 bits of 64-bit IEEE-754 float
 * - bit 0 === 1: divide result by 100
 */
export function decodeBiffRkNumber(rk: number): number {
  let val: number;
  if ((rk & 0x02) !== 0) {
    val = rk >> 2;
  } else {
    const buf = new ArrayBuffer(8);
    const dv = new DataView(buf);
    dv.setUint32(0, 0, true);
    dv.setUint32(4, (rk & 0xfffffffc) >>> 0, true);
    val = dv.getFloat64(0, true);
  }
  if ((rk & 0x01) !== 0) {
    val /= 100;
  }
  return val;
}

function extractWorkbookStreamFromCfb(bytes: Uint8Array): Uint8Array {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const sectorShift = view.getUint16(30, true) || 9;
  const miniSectorShift = view.getUint16(32, true) || 6;
  const sectorSize = 1 << sectorShift;
  const miniSectorSize = 1 << miniSectorShift;
  const firstDirSec = view.getInt32(48, true);
  const miniCutoff = view.getUint32(56, true) || 4096;
  const firstMiniFatSec = view.getInt32(60, true);
  let difatSec = view.getInt32(68, true);
  const difatCount = view.getUint32(72, true);

  const sectorOffset = (secId: number) => 512 + secId * sectorSize;

  // 1. Collect FAT sector indices from header DIFAT[0..108] + chained DIFAT sectors
  const fatSectors: number[] = [];
  for (let i = 0; i < 109; i++) {
    const sec = view.getInt32(76 + i * 4, true);
    if (sec >= 0) fatSectors.push(sec);
  }
  let guardDifat = 0;
  while (difatSec >= 0 && guardDifat++ < difatCount + 4) {
    const off = sectorOffset(difatSec);
    if (off + sectorSize > bytes.length) break;
    const entriesPerDifat = sectorSize / 4 - 1;
    for (let i = 0; i < entriesPerDifat; i++) {
      const sec = view.getInt32(off + i * 4, true);
      if (sec >= 0) fatSectors.push(sec);
    }
    difatSec = view.getInt32(off + entriesPerDifat * 4, true);
  }

  // 2. Build flat FAT array
  const intsPerSector = sectorSize / 4;
  const fat: number[] = [];
  for (const fSec of fatSectors) {
    const off = sectorOffset(fSec);
    if (off + sectorSize > bytes.length) continue;
    for (let i = 0; i < intsPerSector; i++) {
      fat.push(view.getInt32(off + i * 4, true));
    }
  }

  const readSectorChain = (startSec: number, byteLen?: number): Uint8Array => {
    if (startSec < 0) return new Uint8Array(0);
    const chunks: Uint8Array[] = [];
    let total = 0;
    let cur = startSec;
    const seen = new Set<number>();
    while (cur >= 0 && cur < fat.length && !seen.has(cur)) {
      seen.add(cur);
      const off = sectorOffset(cur);
      if (off >= bytes.length) break;
      const sliceEnd = Math.min(bytes.length, off + sectorSize);
      const part = bytes.subarray(off, sliceEnd);
      chunks.push(part);
      total += part.length;
      if (byteLen !== undefined && total >= byteLen) break;
      const next = fat[cur];
      if (next === undefined || next === ENDOFCHAIN || next === FREESECT || next === FATSECT) {
        break;
      }
      cur = next;
    }
    const targetLen = byteLen !== undefined ? Math.min(total, byteLen) : total;
    const out = new Uint8Array(targetLen);
    let pos = 0;
    for (const ch of chunks) {
      const copyLen = Math.min(ch.length, targetLen - pos);
      if (copyLen <= 0) break;
      out.set(ch.subarray(0, copyLen), pos);
      pos += copyLen;
    }
    return out;
  };

  // 3. Read Directory stream (`128`-byte entries)
  const dirStream = readSectorChain(firstDirSec);
  if (dirStream.length < 128) {
    throw new Error('无效的 OLE2 .xls 复合文档：目录流为空');
  }
  const dirView = new DataView(dirStream.buffer, dirStream.byteOffset, dirStream.byteLength);

  interface IDirEntry {
    name: string;
    objType: number;
    startSec: number;
    size: number;
  }
  const entries: IDirEntry[] = [];
  for (let pos = 0; pos + 128 <= dirStream.length; pos += 128) {
    const objType = dirStream[pos + 66];
    if (objType === 0) continue;
    const nameByteLen = Math.min(64, dirView.getUint16(pos + 64, true));
    const charCount = Math.max(0, Math.floor(nameByteLen / 2) - 1);
    const name = decodeUtf16Le(dirStream, pos, charCount).replace(/\0+$/, '');
    const startSec = dirView.getInt32(pos + 116, true);
    const size = dirView.getUint32(pos + 120, true);
    entries.push({ name, objType, startSec, size });
  }

  const rootEntry = entries.find((e) => e.objType === 5);
  const wbEntry = entries.find(
    (e) =>
      e.objType === 2 &&
      (e.name.toLowerCase() === 'workbook' || e.name.toLowerCase() === 'book')
  );
  if (!wbEntry) {
    throw new Error('无效的 BIFF8 .xls 文件：未找到 Workbook 或 Book 数据流');
  }

  if (wbEntry.size >= miniCutoff || !rootEntry || firstMiniFatSec < 0) {
    return readSectorChain(wbEntry.startSec, wbEntry.size);
  }

  // Read from MiniStream via MiniFAT
  const miniFatBytes = readSectorChain(firstMiniFatSec);
  const miniFatView = new DataView(
    miniFatBytes.buffer,
    miniFatBytes.byteOffset,
    miniFatBytes.byteLength
  );
  const miniFat: number[] = [];
  for (let i = 0; i + 4 <= miniFatBytes.length; i += 4) {
    miniFat.push(miniFatView.getInt32(i, true));
  }
  const miniContainer = readSectorChain(rootEntry.startSec, rootEntry.size);
  const out = new Uint8Array(wbEntry.size);
  let curMini = wbEntry.startSec;
  let written = 0;
  const seenMini = new Set<number>();
  while (curMini >= 0 && written < wbEntry.size && !seenMini.has(curMini)) {
    seenMini.add(curMini);
    const mOff = curMini * miniSectorSize;
    if (mOff >= miniContainer.length) break;
    const take = Math.min(miniSectorSize, wbEntry.size - written, miniContainer.length - mOff);
    out.set(miniContainer.subarray(mOff, mOff + take), written);
    written += take;
    const next = miniFat[curMini];
    if (next === undefined || next < 0) break;
    curMini = next;
  }
  return out;
}

function parseSstStrings(chunks: Uint8Array[]): string[] {
  if (chunks.length === 0 || chunks[0].length < 8) return [];
  const firstView = new DataView(chunks[0].buffer, chunks[0].byteOffset, chunks[0].byteLength);
  const uniqueCount = firstView.getUint32(4, true);

  let chunkIdx = 0;
  let offset = 8;

  const advanceIfEnd = () => {
    while (chunkIdx < chunks.length && offset >= chunks[chunkIdx].length) {
      chunkIdx++;
      offset = 0;
    }
  };

  const readUint8 = (): number => {
    advanceIfEnd();
    if (chunkIdx >= chunks.length) return 0;
    return chunks[chunkIdx][offset++];
  };

  const readUint16 = (): number => {
    const b0 = readUint8();
    const b1 = readUint8();
    return b0 | (b1 << 8);
  };

  const readUint32 = (): number => {
    const lo = readUint16();
    const hi = readUint16();
    return (lo | (hi << 16)) >>> 0;
  };

  const skipBytes = (count: number) => {
    let rem = count;
    while (rem > 0 && chunkIdx < chunks.length) {
      advanceIfEnd();
      if (chunkIdx >= chunks.length) break;
      const avail = chunks[chunkIdx].length - offset;
      const step = Math.min(rem, avail);
      offset += step;
      rem -= step;
    }
  };

  const out: string[] = [];
  for (let s = 0; s < uniqueCount; s++) {
    advanceIfEnd();
    if (chunkIdx >= chunks.length) break;
    const cch = readUint16();
    const grbit = readUint8();
    let isUtf16 = (grbit & 0x01) !== 0;
    const hasExt = (grbit & 0x04) !== 0;
    const isRich = (grbit & 0x08) !== 0;
    const richRuns = isRich ? readUint16() : 0;
    const extLen = hasExt ? readUint32() : 0;

    let chars = '';
    let remainingChars = cch;
    while (remainingChars > 0 && chunkIdx < chunks.length) {
      if (offset >= chunks[chunkIdx].length) {
        chunkIdx++;
        offset = 0;
        if (chunkIdx >= chunks.length) break;
        // First byte of a CONTINUE record splitting character data is the new compression flag
        const contGrbit = chunks[chunkIdx][offset++];
        isUtf16 = (contGrbit & 0x01) !== 0;
      }
      const curChunk = chunks[chunkIdx];
      const availBytes = curChunk.length - offset;
      if (isUtf16) {
        const takeChars = Math.min(remainingChars, Math.floor(availBytes / 2));
        if (takeChars <= 0) break;
        chars += decodeUtf16Le(curChunk, offset, takeChars);
        offset += takeChars * 2;
        remainingChars -= takeChars;
      } else {
        const takeChars = Math.min(remainingChars, availBytes);
        if (takeChars <= 0) break;
        chars += decodeLatin1(curChunk, offset, takeChars);
        offset += takeChars;
        remainingChars -= takeChars;
      }
    }

    skipBytes(richRuns * 4 + extLen);
    out.push(chars);
  }

  return out;
}

function parseBiff8StreamToWorkbook(
  stream: Uint8Array,
  workbookName: string
): IWorkbookData {
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  const boundSheets: Array<{ name: string }> = [];
  const sstChunks: Uint8Array[] = [];
  let inSst = false;

  interface IRawSheet {
    name: string;
    cellData: Record<number, Record<number, ICellData>>;
    maxRow: number;
    maxCol: number;
  }
  const parsedSheets: IRawSheet[] = [];
  let currentSheet: IRawSheet | null = null;
  let sheetSeq = 0;

  // Pass 1: Collect BOUNDSHEET & SST from Workbook Globals
  let pos = 0;
  let substreamType = 0;
  while (pos + 4 <= stream.length) {
    const recId = view.getUint16(pos, true);
    const recLen = view.getUint16(pos + 2, true);
    const bodyStart = pos + 4;
    if (bodyStart + recLen > stream.length) break;
    const body = stream.subarray(bodyStart, bodyStart + recLen);

    if (recId === 0x0809 && recLen >= 4) {
      substreamType = view.getUint16(bodyStart + 2, true);
      inSst = false;
    } else if (substreamType === 0x0005) {
      if (recId === 0x0085 && recLen >= 8) {
        const cch = body[6];
        const grbit = body[7];
        const isUtf16 = (grbit & 0x01) !== 0;
        const name = isUtf16
          ? decodeUtf16Le(body, 8, cch)
          : decodeLatin1(body, 8, cch);
        boundSheets.push({ name: name || `Sheet${boundSheets.length + 1}` });
        inSst = false;
      } else if (recId === 0x00fc) {
        sstChunks.length = 0;
        sstChunks.push(body);
        inSst = true;
      } else if (recId === 0x003c && inSst) {
        sstChunks.push(body);
      } else {
        inSst = false;
      }
    }
    pos = bodyStart + recLen;
  }

  const sstStrings = parseSstStrings(sstChunks);

  // Pass 2: Parse Worksheet substreams (`0x0010`)
  pos = 0;
  substreamType = 0;
  while (pos + 4 <= stream.length) {
    const recId = view.getUint16(pos, true);
    const recLen = view.getUint16(pos + 2, true);
    const bodyStart = pos + 4;
    if (bodyStart + recLen > stream.length) break;
    const body = stream.subarray(bodyStart, bodyStart + recLen);

    if (recId === 0x0809 && recLen >= 4) {
      substreamType = view.getUint16(bodyStart + 2, true);
      if (substreamType === 0x0010) {
        const meta = boundSheets[sheetSeq];
        currentSheet = {
          name: meta?.name || `Sheet${sheetSeq + 1}`,
          cellData: {},
          maxRow: 0,
          maxCol: 0,
        };
        parsedSheets.push(currentSheet);
        sheetSeq++;
      } else {
        currentSheet = null;
      }
    } else if (recId === 0x000a) {
      currentSheet = null;
    } else if (currentSheet) {
      const putCell = (r: number, c: number, cell: ICellData) => {
        if (!currentSheet!.cellData[r]) currentSheet!.cellData[r] = {};
        currentSheet!.cellData[r][c] = cell;
        if (r > currentSheet!.maxRow) currentSheet!.maxRow = r;
        if (c > currentSheet!.maxCol) currentSheet!.maxCol = c;
      };

      if (recId === 0x0200 && recLen >= 10) {
        // DIMENSION
        const lastRowPlus1 =
          recLen >= 14 ? view.getUint32(bodyStart + 4, true) : view.getUint16(bodyStart + 2, true);
        const lastColPlus1 =
          recLen >= 14 ? view.getUint16(bodyStart + 10, true) : view.getUint16(bodyStart + 6, true);
        if (lastRowPlus1 > 0) currentSheet.maxRow = Math.max(currentSheet.maxRow, lastRowPlus1 - 1);
        if (lastColPlus1 > 0) currentSheet.maxCol = Math.max(currentSheet.maxCol, lastColPlus1 - 1);
      } else if (recId === 0x00fd && recLen >= 10) {
        // LABELSST
        const r = view.getUint16(bodyStart, true);
        const c = view.getUint16(bodyStart + 2, true);
        const isst = view.getUint32(bodyStart + 6, true);
        putCell(r, c, { v: sstStrings[isst] ?? '', t: CellValueType.STRING });
      } else if (recId === 0x0204 && recLen >= 8) {
        // LABEL
        const r = view.getUint16(bodyStart, true);
        const c = view.getUint16(bodyStart + 2, true);
        const cch = view.getUint16(bodyStart + 6, true);
        let text = '';
        if (recLen >= 9 && (body[8] === 0 || body[8] === 1)) {
          text =
            body[8] === 1
              ? decodeUtf16Le(body, 9, cch)
              : decodeLatin1(body, 9, cch);
        } else {
          text = decodeLatin1(body, 8, cch);
        }
        putCell(r, c, { v: text, t: CellValueType.STRING });
      } else if (recId === 0x0203 && recLen >= 14) {
        // NUMBER (IEEE-754 float64)
        const r = view.getUint16(bodyStart, true);
        const c = view.getUint16(bodyStart + 2, true);
        const num = view.getFloat64(bodyStart + 6, true);
        putCell(r, c, { v: num, t: CellValueType.NUMBER });
      } else if (recId === 0x027e && recLen >= 10) {
        // RK
        const r = view.getUint16(bodyStart, true);
        const c = view.getUint16(bodyStart + 2, true);
        const rk = view.getUint32(bodyStart + 6, true);
        putCell(r, c, { v: decodeBiffRkNumber(rk), t: CellValueType.NUMBER });
      } else if (recId === 0x00bd && recLen >= 12) {
        // MULRK
        const r = view.getUint16(bodyStart, true);
        const colFirst = view.getUint16(bodyStart + 2, true);
        const colLast = view.getUint16(bodyStart + recLen - 2, true);
        const count = Math.max(0, Math.min(colLast - colFirst + 1, Math.floor((recLen - 6) / 6)));
        for (let k = 0; k < count; k++) {
          const rk = view.getUint32(bodyStart + 4 + k * 6 + 2, true);
          putCell(r, colFirst + k, { v: decodeBiffRkNumber(rk), t: CellValueType.NUMBER });
        }
      }
    }

    pos = bodyStart + recLen;
  }

  if (parsedSheets.length === 0) {
    parsedSheets.push({ name: 'Sheet1', cellData: {}, maxRow: 0, maxCol: 0 });
  }

  const sheetOrder: string[] = [];
  const sheets: Record<string, Partial<IWorksheetData>> = {};
  parsedSheets.forEach((sh, idx) => {
    const sid = `sheet-${idx + 1}`;
    sheetOrder.push(sid);
    sheets[sid] = {
      id: sid,
      name: sh.name,
      cellData: sh.cellData,
      rowCount: Math.max(50, sh.maxRow + 20),
      columnCount: Math.max(26, sh.maxCol + 6),
    };
  });

  return {
    id: `wb-${generateRandomId(6)}`,
    name: workbookName,
    appVersion: '1.6.204',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder,
    sheets: sheets as Record<string, IWorksheetData>,
  };
}

function convertSpreadsheetMlFormulaToA1(
  rawFormula: string,
  curRow0: number,
  curCol0: number
): string {
  const trimmed = rawFormula.trim();
  const withEq = trimmed.startsWith('=') ? trimmed : `=${trimmed}`;
  if (!/\bR(?:\[-?\d+\]|\d+)?C(?:\[-?\d+\]|\d+)?\b/.test(withEq)) {
    return withEq;
  }

  return withEq.replace(
    /\bR(\[(-?\d+)\]|(\d+))?C(\[(-?\d+)\]|(\d+))?\b/g,
    (_full, _rWrap, rRelStr: string | undefined, rAbsStr: string | undefined, _cWrap, cRelStr: string | undefined, cAbsStr: string | undefined) => {
      const targetRow =
        rRelStr !== undefined
          ? Math.max(0, curRow0 + Number(rRelStr))
          : rAbsStr !== undefined
            ? Math.max(0, Number(rAbsStr) - 1)
            : curRow0;
      const targetCol =
        cRelStr !== undefined
          ? Math.max(0, curCol0 + Number(cRelStr))
          : cAbsStr !== undefined
            ? Math.max(0, Number(cAbsStr) - 1)
            : curCol0;
      return `${colIndexToLetter(targetCol)}${targetRow + 1}`;
    }
  );
}

function parseSpreadsheetMlXmlToWorkbook(xml: string, workbookName: string): IWorkbookData {
  const styles: Record<string, IStyleData> = {};

  for (const sm of xml.matchAll(
    /<(?:ss:)?Style\b([^>]*)>([\s\S]*?)<\/(?:ss:)?Style>/gi
  )) {
    const sAttrs = sm[1];
    const sInner = sm[2];
    const styleId = sAttrs.match(/\b(?:ss:)?ID="([^"]+)"/i)?.[1];
    if (!styleId || styleId === 'Default') continue;
    const st: IStyleData = {};

    const fontTag = sInner.match(/<(?:ss:)?Font\b([^>]*)\/?>/i)?.[1] ?? '';
    if (/\b(?:ss:)?Bold="(?:1|true)"/i.test(fontTag)) st.bl = 1;
    if (/\b(?:ss:)?Italic="(?:1|true)"/i.test(fontTag)) st.it = 1;
    const fSize = fontTag.match(/\b(?:ss:)?Size="([0-9.]+)"/i)?.[1];
    if (fSize) st.fs = Number(fSize);
    const fColor = fontTag.match(/\b(?:ss:)?Color="([^"]+)"/i)?.[1];
    if (fColor) st.cl = { rgb: fColor };

    const intTag = sInner.match(/<(?:ss:)?Interior\b([^>]*)\/?>/i)?.[1] ?? '';
    const bgColor = intTag.match(/\b(?:ss:)?Color="([^"]+)"/i)?.[1];
    if (bgColor) st.bg = { rgb: bgColor };

    const alignTag = sInner.match(/<(?:ss:)?Alignment\b([^>]*)\/?>/i)?.[1] ?? '';
    const hAlign = alignTag.match(/\b(?:ss:)?Horizontal="([^"]+)"/i)?.[1]?.toLowerCase();
    if (hAlign === 'center') st.ht = 2;
    else if (hAlign === 'right') st.ht = 3;
    else if (hAlign === 'left') st.ht = 1;

    if (Object.keys(st).length > 0) {
      styles[styleId] = st;
    }
  }

  const sheetOrder: string[] = [];
  const sheets: Record<string, Partial<IWorksheetData>> = {};
  let wsIdx = 1;

  for (const wm of xml.matchAll(
    /<(?:ss:)?Worksheet\b([^>]*)>([\s\S]*?)<\/(?:ss:)?Worksheet>/gi
  )) {
    const wAttrs = wm[1];
    const wBody = wm[2];
    const wsName = unescapeXml(
      wAttrs.match(/\b(?:ss:)?Name="([^"]*)"/i)?.[1] || `Sheet${wsIdx}`
    );
    const sid = `sheet-${wsIdx++}`;
    sheetOrder.push(sid);

    const cellData: Record<number, Record<number, ICellData>> = {};
    const mergeData: IRange[] = [];
    const columnData: Record<number, { w: number }> = {};
    const rowData: Record<number, { h?: number }> = {};
    let maxRow = 0;
    let maxCol = 0;

    let colCursor = 0;
    for (const cm of wBody.matchAll(/<(?:ss:)?Column\b([^>]*)\/?>/gi)) {
      const cAttrs = cm[1];
      const idxAttr = cAttrs.match(/\b(?:ss:)?Index="(\d+)"/i)?.[1];
      if (idxAttr) colCursor = Math.max(0, Number(idxAttr) - 1);
      const wAttr = cAttrs.match(/\b(?:ss:)?Width="([0-9.]+)"/i)?.[1];
      if (wAttr) columnData[colCursor] = { w: Math.round(Number(wAttr)) };
      colCursor++;
    }

    let rowCursor = 0;
    for (const rm of wBody.matchAll(
      /<(?:ss:)?Row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:ss:)?Row>)/gi
    )) {
      const rAttrs = rm[1];
      const rBody = rm[2] ?? '';
      const rIdxAttr = rAttrs.match(/\b(?:ss:)?Index="(\d+)"/i)?.[1];
      if (rIdxAttr) rowCursor = Math.max(0, Number(rIdxAttr) - 1);
      const rHeightAttr = rAttrs.match(/\b(?:ss:)?Height="([0-9.]+)"/i)?.[1];
      if (rHeightAttr) rowData[rowCursor] = { h: Math.round(Number(rHeightAttr)) };

      let cellCol = 0;
      for (const cellMatch of rBody.matchAll(
        /<(?:ss:)?Cell\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:ss:)?Cell>)/gi
      )) {
        const cAttrs = cellMatch[1];
        const cInner = cellMatch[2] ?? '';
        const cIdxAttr = cAttrs.match(/\b(?:ss:)?Index="(\d+)"/i)?.[1];
        if (cIdxAttr) cellCol = Math.max(0, Number(cIdxAttr) - 1);

        const mergeAcross = Number(cAttrs.match(/\b(?:ss:)?MergeAcross="(\d+)"/i)?.[1] ?? 0);
        const mergeDown = Number(cAttrs.match(/\b(?:ss:)?MergeDown="(\d+)"/i)?.[1] ?? 0);
        const styleId = cAttrs.match(/\b(?:ss:)?StyleID="([^"]+)"/i)?.[1];
        const formulaAttr = cAttrs.match(/\b(?:ss:)?Formula="([^"]*)"/i)?.[1];

        const dataMatch = cInner.match(
          /<(?:ss:)?Data\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:ss:)?Data>)/i
        );
        const dataType = dataMatch?.[1]?.match(/\b(?:ss:)?Type="([^"]+)"/i)?.[1] ?? 'String';
        const rawDataText = dataMatch?.[2] !== undefined ? unescapeXml(dataMatch[2]) : undefined;

        const cell: ICellData = {};
        if (styleId && styles[styleId]) {
          cell.s = styleId;
        }
        if (formulaAttr) {
          cell.f = convertSpreadsheetMlFormulaToA1(unescapeXml(formulaAttr), rowCursor, cellCol);
        }
        if (rawDataText !== undefined) {
          if (dataType.toLowerCase() === 'number') {
            const num = Number(rawDataText);
            cell.v = Number.isFinite(num) ? num : rawDataText;
            cell.t = Number.isFinite(num) ? CellValueType.NUMBER : CellValueType.STRING;
          } else if (dataType.toLowerCase() === 'boolean') {
            cell.v = rawDataText === '1' || rawDataText.toLowerCase() === 'true' ? 1 : 0;
            cell.t = CellValueType.BOOLEAN;
          } else {
            cell.v = rawDataText;
            cell.t = CellValueType.STRING;
          }
        }

        if (cell.v !== undefined || cell.f !== undefined || cell.s !== undefined) {
          if (!cellData[rowCursor]) cellData[rowCursor] = {};
          cellData[rowCursor][cellCol] = cell;
        }

        if (mergeAcross > 0 || mergeDown > 0) {
          mergeData.push({
            startRow: rowCursor,
            endRow: rowCursor + mergeDown,
            startColumn: cellCol,
            endColumn: cellCol + mergeAcross,
          });
        }

        maxRow = Math.max(maxRow, rowCursor + mergeDown);
        maxCol = Math.max(maxCol, cellCol + mergeAcross);
        cellCol += 1 + mergeAcross;
      }

      rowCursor++;
    }

    sheets[sid] = {
      id: sid,
      name: wsName,
      cellData,
      mergeData,
      columnData,
      rowData,
      rowCount: Math.max(50, maxRow + 20),
      columnCount: Math.max(26, maxCol + 6),
    };
  }

  if (sheetOrder.length === 0) {
    sheetOrder.push('sheet-1');
    sheets['sheet-1'] = { id: 'sheet-1', name: 'Sheet1', cellData: {} };
  }

  return {
    id: `wb-${generateRandomId(6)}`,
    name: workbookName,
    appVersion: '1.6.204',
    locale: LocaleType.ZH_CN,
    styles,
    sheetOrder,
    sheets: sheets as Record<string, IWorksheetData>,
  };
}

function stripHtmlTags(raw: string): string {
  return unescapeXml(raw.replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, '')).trim();
}

function parseHtmlTableXlsToWorkbook(html: string, workbookName: string): IWorkbookData {
  const sheetOrder: string[] = [];
  const sheets: Record<string, Partial<IWorksheetData>> = {};
  let tIdx = 1;

  for (const tm of html.matchAll(/<table\b([^>]*)>([\s\S]*?)<\/table>/gi)) {
    const tAttrs = tm[1];
    const tBody = tm[2];
    const captionMatch = tBody.match(/<caption[^>]*>([\s\S]*?)<\/caption>/i)?.[1];
    const attrName =
      tAttrs.match(/\bdata-sheet-name="([^"]+)"/i)?.[1] ??
      tAttrs.match(/\bid="([^"]+)"/i)?.[1];
    const sheetName = attrName
      ? unescapeXml(attrName)
      : captionMatch
        ? stripHtmlTags(captionMatch)
        : `Sheet${tIdx}`;
    const sid = `sheet-${tIdx++}`;
    sheetOrder.push(sid);

    const cellData: Record<number, Record<number, ICellData>> = {};
    const mergeData: IRange[] = [];
    const occupied = new Set<string>();
    let r = 0;
    let maxCol = 0;

    for (const trMatch of tBody.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/gi)) {
      const trBody = trMatch[1];
      let c = 0;

      for (const tdMatch of trBody.matchAll(/<(td|th)\b([^>]*)>([\s\S]*?)<\/\1>/gi)) {
        while (occupied.has(`${r}:${c}`)) c++;
        const tag = tdMatch[1].toLowerCase();
        const attrs = tdMatch[2];
        const inner = tdMatch[3];

        const colSpan = Math.max(1, Number(attrs.match(/\bcolspan=["']?(\d+)/i)?.[1] ?? 1));
        const rowSpan = Math.max(1, Number(attrs.match(/\browspan=["']?(\d+)/i)?.[1] ?? 1));
        const formulaAttr =
          attrs.match(/\b(?:data-formula|x:fmla)=["']([^"']+)["']/i)?.[1];
        const styleAttr = attrs.match(/\bstyle=["']([^"']+)["']/i)?.[1] ?? '';

        const text = stripHtmlTags(inner);
        const asNum = text !== '' ? Number(text.replace(/,/g, '')) : Number.NaN;
        const cell: ICellData = {};
        if (formulaAttr) {
          const cleanF = unescapeXml(formulaAttr);
          cell.f = cleanF.startsWith('=') ? cleanF : `=${cleanF}`;
        }
        if (text !== '' && Number.isFinite(asNum) && !/^0\d+/.test(text)) {
          cell.v = asNum;
          cell.t = CellValueType.NUMBER;
        } else {
          cell.v = text;
          cell.t = CellValueType.STRING;
        }

        const st: IStyleData = {};
        if (tag === 'th' || /font-weight\s*:\s*(?:bold|700|600)/i.test(styleAttr)) {
          st.bl = 1;
        }
        const bgMatch = styleAttr.match(/background(?:-color)?\s*:\s*(#[0-9a-fA-F]{3,8})/i)?.[1];
        if (bgMatch) st.bg = { rgb: bgMatch };
        const fgMatch = styleAttr.match(/(?:^|;)\s*color\s*:\s*(#[0-9a-fA-F]{3,8})/i)?.[1];
        if (fgMatch) st.cl = { rgb: fgMatch };
        if (Object.keys(st).length > 0) cell.s = st;

        if (!cellData[r]) cellData[r] = {};
        cellData[r][c] = cell;

        if (rowSpan > 1 || colSpan > 1) {
          mergeData.push({
            startRow: r,
            endRow: r + rowSpan - 1,
            startColumn: c,
            endColumn: c + colSpan - 1,
          });
          for (let dr = 0; dr < rowSpan; dr++) {
            for (let dc = 0; dc < colSpan; dc++) {
              if (dr !== 0 || dc !== 0) {
                occupied.add(`${r + dr}:${c + dc}`);
              }
            }
          }
        }

        maxCol = Math.max(maxCol, c + colSpan - 1);
        c += colSpan;
      }
      r++;
    }

    sheets[sid] = {
      id: sid,
      name: sheetName,
      cellData,
      mergeData,
      rowCount: Math.max(50, r + 20),
      columnCount: Math.max(26, maxCol + 6),
    };
  }

  if (sheetOrder.length === 0) {
    sheetOrder.push('sheet-1');
    sheets['sheet-1'] = { id: 'sheet-1', name: 'Sheet1', cellData: {} };
  }

  return {
    id: `wb-${generateRandomId(6)}`,
    name: workbookName,
    appVersion: '1.6.204',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder,
    sheets: sheets as Record<string, IWorksheetData>,
  };
}

/**
 * Legacy `.xls` Importer auto-detecting and parsing:
 * 1. Binary OLE2 Compound Document + BIFF8 (`0xD0 0xCF 0x11 0xE0`),
 * 2. Bare BIFF8 stream (`BOF` `0x0809`),
 * 3. Excel 2003 SpreadsheetML XML (`<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet">`),
 * 4. HTML-table `.xls` (`<table><tr><td>...`).
 */
export function importLegacyXlsToWorkbook(
  bytes: Uint8Array,
  workbookName = 'Imported Legacy Workbook'
): IWorkbookData {
  if (!bytes || bytes.length === 0) {
    throw new Error('无效的 .xls 文件：内容为空');
  }

  // 1. OLE2 CFB Binary BIFF8 container (`0xD0 0xCF 0x11 0xE0`)
  if (
    bytes.length >= 512 &&
    bytes[0] === OLE2_MAGIC[0] &&
    bytes[1] === OLE2_MAGIC[1] &&
    bytes[2] === OLE2_MAGIC[2] &&
    bytes[3] === OLE2_MAGIC[3]
  ) {
    const wbStream = extractWorkbookStreamFromCfb(bytes);
    return parseBiff8StreamToWorkbook(wbStream, workbookName);
  }

  // 2. Bare BIFF8 stream starting with BOF (`0x0809`)
  if (bytes.length >= 16 && bytes[0] === 0x09 && bytes[1] === 0x08) {
    return parseBiff8StreamToWorkbook(bytes, workbookName);
  }

  const text = new TextDecoder('utf-8').decode(bytes).replace(/^\uFEFF/, '');
  const trimmed = text.trim();

  // 3. Excel 2003 SpreadsheetML XML
  if (
    /<(?:ss:)?Workbook\b/i.test(trimmed) ||
    trimmed.includes('urn:schemas-microsoft-com:office:spreadsheet')
  ) {
    return parseSpreadsheetMlXmlToWorkbook(trimmed, workbookName);
  }

  // 4. HTML-table `.xls`
  if (/<table\b/i.test(trimmed)) {
    return parseHtmlTableXlsToWorkbook(trimmed, workbookName);
  }

  throw new Error('无法识别的 .xls 文件格式（需为 BIFF8 复合文档、Excel 2003 XML 或 HTML 表格）');
}

function resolveStyleObj(
  cell: Nullable<ICellData>,
  stylesMap: Record<string, Nullable<IStyleData>>
): Nullable<IStyleData> {
  if (!cell?.s) return null;
  return typeof cell.s === 'string' ? (stylesMap[cell.s] ?? null) : cell.s;
}

/**
 * Generates clean UTF-8 Excel 2003 SpreadsheetML XML `.xls` bytes preserving multiple sheets,
 * styles, merged cells (`ss:MergeAcross` / `ss:MergeDown`), numbers, strings, booleans, and `ss:Formula`.
 */
export function exportWorkbookToLegacyXlsBytes(workbookData: IWorkbookData): Uint8Array {
  const stylesMap = workbookData.styles ?? {};
  const sheetIds =
    workbookData.sheetOrder && workbookData.sheetOrder.length > 0
      ? workbookData.sheetOrder
      : Object.keys(workbookData.sheets ?? {});

  const styleXmlMap = new Map<string, string>();
  const styleSignatureToId = new Map<string, string>();
  let styleSeq = 1;

  const ensureStyleId = (st: Nullable<IStyleData>): string | null => {
    if (!st) return null;
    const fontAttrs: string[] = [];
    if (st.bl === 1) fontAttrs.push('ss:Bold="1"');
    if (st.it === 1) fontAttrs.push('ss:Italic="1"');
    if (st.fs) fontAttrs.push(`ss:Size="${st.fs}"`);
    if (st.cl?.rgb) fontAttrs.push(`ss:Color="${escapeXml(st.cl.rgb)}"`);

    const interiorXml = st.bg?.rgb
      ? `<Interior ss:Color="${escapeXml(st.bg.rgb)}" ss:Pattern="Solid"/>`
      : '';
    const hAlign =
      st.ht === 2 ? 'Center' : st.ht === 3 ? 'Right' : st.ht === 1 ? 'Left' : '';
    const alignXml = hAlign ? `<Alignment ss:Horizontal="${hAlign}" ss:Vertical="Center"/>` : '';
    const fontXml = fontAttrs.length > 0 ? `<Font ${fontAttrs.join(' ')}/>` : '';
    const inner = `${alignXml}${fontXml}${interiorXml}`;
    if (!inner) return null;

    const existing = styleSignatureToId.get(inner);
    if (existing) return existing;
    const sid = `s${styleSeq++}`;
    styleSignatureToId.set(inner, sid);
    styleXmlMap.set(sid, `<Style ss:ID="${sid}">${inner}</Style>`);
    return sid;
  };

  const worksheetsXml: string[] = [];
  for (let idx = 0; idx < sheetIds.length; idx++) {
    const sid = sheetIds[idx];
    const sheet = workbookData.sheets?.[sid];
    if (!sheet) continue;
    const wsName = escapeXml(sheet.name || `Sheet${idx + 1}`);
    const cells = sheet.cellData ?? {};
    const merges = sheet.mergeData ?? [];

    const mergeMaster = new Map<string, { across: number; down: number }>();
    const mergeCovered = new Set<string>();
    for (const m of merges) {
      const across = Math.max(0, m.endColumn - m.startColumn);
      const down = Math.max(0, m.endRow - m.startRow);
      if (across === 0 && down === 0) continue;
      mergeMaster.set(`${m.startRow}:${m.startColumn}`, { across, down });
      for (let r = m.startRow; r <= m.endRow; r++) {
        for (let c = m.startColumn; c <= m.endColumn; c++) {
          if (r !== m.startRow || c !== m.startColumn) {
            mergeCovered.add(`${r}:${c}`);
          }
        }
      }
    }

    const colXmlList = Object.entries(sheet.columnData ?? {})
      .map(([k, v]) => ({ col: Number(k), w: v?.w }))
      .filter((x) => !Number.isNaN(x.col) && typeof x.w === 'number')
      .sort((a, b) => a.col - b.col)
      .map((c) => `<Column ss:Index="${c.col + 1}" ss:Width="${Math.round(c.w ?? 88)}"/>`);

    const rowIndices = Array.from(
      new Set<number>([
        ...Object.keys(cells).map(Number).filter((n) => !Number.isNaN(n)),
        ...merges.map((m) => m.startRow),
      ])
    ).sort((a, b) => a - b);

    const rowsXml: string[] = [];
    for (const r of rowIndices) {
      const rowObj = cells[r] ?? {};
      const colIndices = Array.from(
        new Set<number>([
          ...Object.keys(rowObj).map(Number).filter((n) => !Number.isNaN(n)),
          ...merges.filter((m) => m.startRow === r).map((m) => m.startColumn),
        ])
      ).sort((a, b) => a - b);

      const cellXmls: string[] = [];
      let expectedNextCol = 0;

      for (const c of colIndices) {
        if (mergeCovered.has(`${r}:${c}`)) continue;
        const cell = rowObj[c];
        const mSpan = mergeMaster.get(`${r}:${c}`);
        if (!cell && !mSpan) continue;

        const attrs: string[] = [];
        if (c !== expectedNextCol) {
          attrs.push(`ss:Index="${c + 1}"`);
        }
        const styleId = ensureStyleId(resolveStyleObj(cell, stylesMap));
        if (styleId) attrs.push(`ss:StyleID="${styleId}"`);
        if (mSpan) {
          if (mSpan.across > 0) attrs.push(`ss:MergeAcross="${mSpan.across}"`);
          if (mSpan.down > 0) attrs.push(`ss:MergeDown="${mSpan.down}"`);
        }
        if (cell?.f) {
          const fStr = cell.f.startsWith('=') ? cell.f : `=${cell.f}`;
          attrs.push(`ss:Formula="${escapeXml(fStr)}"`);
        }

        let dataXml = '';
        if (cell?.v !== undefined && cell?.v !== null && cell?.v !== '') {
          if (typeof cell.v === 'number' && Number.isFinite(cell.v)) {
            dataXml = `<Data ss:Type="Number">${cell.v}</Data>`;
          } else if (typeof cell.v === 'boolean' || cell.t === CellValueType.BOOLEAN) {
            dataXml = `<Data ss:Type="Boolean">${cell.v ? 1 : 0}</Data>`;
          } else {
            dataXml = `<Data ss:Type="String">${escapeXml(String(cell.v))}</Data>`;
          }
        }

        const attrStr = attrs.length > 0 ? ` ${attrs.join(' ')}` : '';
        cellXmls.push(dataXml ? `<Cell${attrStr}>${dataXml}</Cell>` : `<Cell${attrStr}/>`);
        expectedNextCol = c + 1 + (mSpan?.across ?? 0);
      }

      const rAttrs: string[] = [`ss:Index="${r + 1}"`];
      const rh = sheet.rowData?.[r]?.h;
      if (typeof rh === 'number') rAttrs.push(`ss:Height="${Math.round(rh)}"`);
      rowsXml.push(`<Row ${rAttrs.join(' ')}>${cellXmls.join('')}</Row>`);
    }

    worksheetsXml.push(
      `<Worksheet ss:Name="${wsName}"><Table>${colXmlList.join('')}${rowsXml.join('')}</Table></Worksheet>`
    );
  }

  const xmlDoc = `<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
  <Styles>
    <Style ss:ID="Default" ss:Name="Normal"/>
    ${Array.from(styleXmlMap.values()).join('\n    ')}
  </Styles>
  ${worksheetsXml.join('\n  ')}
</Workbook>`;

  return new TextEncoder().encode(xmlDoc);
}

/**
 * Encodes a workbook into a genuine binary OLE2 Compound File Binary (`0xD0 0xCF 0x11 0xE0`)
 * container wrapping a BIFF8 `Workbook` stream (`BOF`, `BOUNDSHEET`, `SST`, `DIMENSION`,
 * `LABELSST`, `NUMBER`, `EOF`), useful for legacy BIFF8 interoperability & testing.
 */
export function encodeWorkbookToBiff8XlsBytes(workbookData: Partial<IWorkbookData>): Uint8Array {
  const sheetIds =
    workbookData.sheetOrder && workbookData.sheetOrder.length > 0
      ? workbookData.sheetOrder
      : Object.keys(workbookData.sheets ?? {});
  const safeSheetIds = sheetIds.length > 0 ? sheetIds : ['sheet-1'];

  const sstList: string[] = [];
  const sstMap = new Map<string, number>();
  const getSstIndex = (s: string): number => {
    const hit = sstMap.get(s);
    if (hit !== undefined) return hit;
    const idx = sstList.length;
    sstList.push(s);
    sstMap.set(s, idx);
    return idx;
  };

  // Pre-scan string cells to build SST
  for (const sid of safeSheetIds) {
    const sh = workbookData.sheets?.[sid];
    for (const rowObj of Object.values(sh?.cellData ?? {})) {
      for (const cell of Object.values((rowObj ?? {}) as Record<string, ICellData>)) {
        if (cell?.v !== undefined && cell?.v !== null && typeof cell.v !== 'number') {
          getSstIndex(String(cell.v));
        }
      }
    }
  }

  const makeRec = (recId: number, payload: Uint8Array): Uint8Array => {
    const out = new Uint8Array(4 + payload.length);
    const dv = new DataView(out.buffer);
    dv.setUint16(0, recId, true);
    dv.setUint16(2, payload.length, true);
    out.set(payload, 4);
    return out;
  };

  const makeBof = (substreamType: number): Uint8Array => {
    const p = new Uint8Array(16);
    const dv = new DataView(p.buffer);
    dv.setUint16(0, 0x0600, true); // BIFF8
    dv.setUint16(2, substreamType, true);
    dv.setUint16(4, 0x0dbb, true);
    dv.setUint16(6, 0x07cc, true);
    return makeRec(0x0809, p);
  };

  const makeEof = () => makeRec(0x000a, new Uint8Array(0));

  // Build Worksheet substreams first so we know exact `lbPlyPos` offsets
  const sheetSubstreams: Uint8Array[] = [];
  for (let i = 0; i < safeSheetIds.length; i++) {
    const sid = safeSheetIds[i];
    const sh = workbookData.sheets?.[sid];
    const recs: Uint8Array[] = [makeBof(0x0010)];
    const cells = sh?.cellData ?? {};
    let maxR = 0;
    let maxC = 0;

    for (const [rk, rowObj] of Object.entries(cells)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      for (const [ck, cell] of Object.entries(rowObj as Record<string, ICellData>)) {
        const c = Number(ck);
        if (Number.isNaN(c) || !cell || cell.v === undefined || cell.v === null) continue;
        maxR = Math.max(maxR, r);
        maxC = Math.max(maxC, c);
      }
    }

    const dimBuf = new Uint8Array(14);
    const dimDv = new DataView(dimBuf.buffer);
    dimDv.setUint32(0, 0, true);
    dimDv.setUint32(4, maxR + 1, true);
    dimDv.setUint16(8, 0, true);
    dimDv.setUint16(10, maxC + 1, true);
    recs.push(makeRec(0x0200, dimBuf));

    for (const [rk, rowObj] of Object.entries(cells)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      for (const [ck, cell] of Object.entries(rowObj as Record<string, ICellData>)) {
        const c = Number(ck);
        if (Number.isNaN(c) || !cell || cell.v === undefined || cell.v === null) continue;
        if (typeof cell.v === 'number' && Number.isFinite(cell.v)) {
          const numBuf = new Uint8Array(14);
          const dv = new DataView(numBuf.buffer);
          dv.setUint16(0, r, true);
          dv.setUint16(2, c, true);
          dv.setUint16(4, 0, true);
          dv.setFloat64(6, cell.v, true);
          recs.push(makeRec(0x0203, numBuf));
        } else {
          const isst = getSstIndex(String(cell.v));
          const lblBuf = new Uint8Array(10);
          const dv = new DataView(lblBuf.buffer);
          dv.setUint16(0, r, true);
          dv.setUint16(2, c, true);
          dv.setUint16(4, 0, true);
          dv.setUint32(6, isst, true);
          recs.push(makeRec(0x00fd, lblBuf));
        }
      }
    }

    recs.push(makeEof());
    const subLen = recs.reduce((acc, r) => acc + r.length, 0);
    const sub = new Uint8Array(subLen);
    let p = 0;
    for (const r of recs) {
      sub.set(r, p);
      p += r.length;
    }
    sheetSubstreams.push(sub);
  }

  // Build SST record
  const sstItemBufs: Uint8Array[] = sstList.map((str) => {
    const buf = new Uint8Array(3 + str.length * 2);
    const dv = new DataView(buf.buffer);
    dv.setUint16(0, str.length, true);
    buf[2] = 0x01; // UTF-16LE
    for (let k = 0; k < str.length; k++) {
      dv.setUint16(3 + k * 2, str.charCodeAt(k), true);
    }
    return buf;
  });
  const sstBodyLen = 8 + sstItemBufs.reduce((s, b) => s + b.length, 0);
  const sstBody = new Uint8Array(sstBodyLen);
  const sstDv = new DataView(sstBody.buffer);
  sstDv.setUint32(0, sstList.length, true);
  sstDv.setUint32(4, sstList.length, true);
  let sstOff = 8;
  for (const b of sstItemBufs) {
    sstBody.set(b, sstOff);
    sstOff += b.length;
  }
  const sstRec = makeRec(0x00fc, sstBody);

  // Build BOUNDSHEET records
  const boundRecs: Array<{ buf: Uint8Array; dv: DataView }> = safeSheetIds.map((sid, idx) => {
    const title = (workbookData.sheets?.[sid]?.name || `Sheet${idx + 1}`).slice(0, 31);
    const payload = new Uint8Array(8 + title.length * 2);
    const dv = new DataView(payload.buffer);
    payload[6] = title.length;
    payload[7] = 0x01; // UTF-16LE
    for (let k = 0; k < title.length; k++) {
      dv.setUint16(8 + k * 2, title.charCodeAt(k), true);
    }
    const rec = makeRec(0x0085, payload);
    return { buf: rec, dv: new DataView(rec.buffer) };
  });

  const bofGlobals = makeBof(0x0005);
  const eofGlobals = makeEof();
  const globalsLen =
    bofGlobals.length +
    boundRecs.reduce((s, r) => s + r.buf.length, 0) +
    sstRec.length +
    eofGlobals.length;

  let curSheetOffset = globalsLen;
  boundRecs.forEach((br, idx) => {
    br.dv.setUint32(4, curSheetOffset, true);
    curSheetOffset += sheetSubstreams[idx].length;
  });

  const rawWbLen = curSheetOffset;
  // Pad stream to >= 4096 bytes so it uses regular 512-byte FAT sectors cleanly
  const paddedWbLen = Math.max(4096, Math.ceil(rawWbLen / 512) * 512);
  const wbStream = new Uint8Array(paddedWbLen);
  let wPos = 0;
  wbStream.set(bofGlobals, wPos);
  wPos += bofGlobals.length;
  for (const br of boundRecs) {
    wbStream.set(br.buf, wPos);
    wPos += br.buf.length;
  }
  wbStream.set(sstRec, wPos);
  wPos += sstRec.length;
  wbStream.set(eofGlobals, wPos);
  wPos += eofGlobals.length;
  for (const sub of sheetSubstreams) {
    wbStream.set(sub, wPos);
    wPos += sub.length;
  }

  // Wrap `wbStream` in a valid OLE2 CFB container (512-byte sectors):
  // Sector 0: FAT, Sector 1: Directory, Sectors 2..(2 + wbSectorCount - 1): Workbook stream
  const wbSectorCount = paddedWbLen / 512;
  const totalSectors = 2 + wbSectorCount;
  const cfb = new Uint8Array(512 * (1 + totalSectors));
  const cfbDv = new DataView(cfb.buffer);

  // Header (`0..511`)
  OLE2_MAGIC.forEach((b, i) => {
    cfb[i] = b;
  });
  cfbDv.setUint16(24, 0x003e, true); // Minor version
  cfbDv.setUint16(26, 0x0003, true); // Major version 3 (512-byte sectors)
  cfbDv.setUint16(28, 0xfffe, true); // Little-endian byte order
  cfbDv.setUint16(30, 9, true); // Sector shift (2^9 = 512)
  cfbDv.setUint16(32, 6, true); // Mini sector shift (2^6 = 64)
  cfbDv.setUint32(44, 1, true); // Number of FAT sectors = 1
  cfbDv.setInt32(48, 1, true); // First Directory sector = 1
  cfbDv.setUint32(56, 4096, true); // Mini stream cutoff = 4096
  cfbDv.setInt32(60, ENDOFCHAIN, true); // First MiniFAT sector
  cfbDv.setUint32(64, 0, true); // Number of MiniFAT sectors
  cfbDv.setInt32(68, ENDOFCHAIN, true); // First DIFAT sector
  cfbDv.setUint32(72, 0, true); // Number of DIFAT sectors
  for (let i = 0; i < 109; i++) {
    cfbDv.setInt32(76 + i * 4, i === 0 ? 0 : FREESECT, true);
  }

  // Sector 0 (`512..1023`): FAT
  const fatOffset = 512;
  for (let i = 0; i < 128; i++) {
    cfbDv.setInt32(fatOffset + i * 4, FREESECT, true);
  }
  cfbDv.setInt32(fatOffset + 0 * 4, FATSECT, true); // Sector 0 is FAT
  cfbDv.setInt32(fatOffset + 1 * 4, ENDOFCHAIN, true); // Sector 1 is Directory
  for (let s = 0; s < wbSectorCount; s++) {
    const secIdx = 2 + s;
    const nextSec = s === wbSectorCount - 1 ? ENDOFCHAIN : secIdx + 1;
    cfbDv.setInt32(fatOffset + secIdx * 4, nextSec, true);
  }

  // Sector 1 (`1024..1535`): Directory (Entry 0 = Root Entry, Entry 1 = Workbook)
  const dirOffset = 1024;
  const writeDirName = (entryOff: number, name: string) => {
    for (let i = 0; i < name.length; i++) {
      cfbDv.setUint16(entryOff + i * 2, name.charCodeAt(i), true);
    }
    cfbDv.setUint16(entryOff + 64, (name.length + 1) * 2, true);
  };

  // Root Entry
  writeDirName(dirOffset, 'Root Entry');
  cfb[dirOffset + 66] = 5; // Root Storage
  cfb[dirOffset + 67] = 1; // Black node
  cfbDv.setInt32(dirOffset + 68, -1, true);
  cfbDv.setInt32(dirOffset + 72, -1, true);
  cfbDv.setInt32(dirOffset + 76, 1, true); // Child DID = 1 (`Workbook`)
  cfbDv.setInt32(dirOffset + 116, ENDOFCHAIN, true);
  cfbDv.setUint32(dirOffset + 120, 0, true);

  // Workbook Stream Entry
  const wbDirOff = dirOffset + 128;
  writeDirName(wbDirOff, 'Workbook');
  cfb[wbDirOff + 66] = 2; // Stream
  cfb[wbDirOff + 67] = 1;
  cfbDv.setInt32(wbDirOff + 68, -1, true);
  cfbDv.setInt32(wbDirOff + 72, -1, true);
  cfbDv.setInt32(wbDirOff + 76, -1, true);
  cfbDv.setInt32(wbDirOff + 116, 2, true); // Starts at Sector 2
  cfbDv.setUint32(wbDirOff + 120, rawWbLen, true);

  // Sectors 2..: Workbook stream bytes
  cfb.set(wbStream, 1536);

  return cfb;
}
