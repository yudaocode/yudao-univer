import { deflateSync } from 'node:zlib';
import { CanceledError, ICommandService, LocaleType, Univer } from '@univerjs/core';
import { FEnum, FUniver } from '@univerjs/core/facade';
import {
  decodePDFRawStream,
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFName,
  PDFNumber,
  PDFRawStream,
  PDFRef,
} from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  FPdfAnnotation,
  FPdfDivider,
  FPdfImage,
  FPdfList,
  FPdfParagraph,
  FPdfTable,
  FPdfTextBox,
  FPdfTextSpan,
} from '../facade';
import {
  computeDynamicFontSize,
  computePasteCascadeOffset,
  computeSmartSnapWithEqualGap,
  createDefaultPdfUnitData,
  evaluateSafeTemplateExpression,
  exportPdfBytes,
  extractAcroFormValuesFromPdfBytes,
  fromPdfmeTemplate,
  IPdfIoService,
  IPdfSelectionService,
  importAcroFormPdfToUnit,
  type IPdfBarcodeElement,
  type IPdfCheckboxElement,
  type IPdfDateTimeElement,
  type IPdfQrCodeElement,
  type IPdfRadioGroupElement,
  type IPdfSelectElement,
  type IPdfSignatureElement,
  type IPdfTableElement,
  type IPdfTextElement,
  paginatePdfTableRows,
  PdfAnnotationType,
  PdfElementType,
  PdfImageSourceType,
  PdfListKind,
  PdfTableBorderStyle,
  PdfTableCellVerticalAlign,
  PdfTextAnchor,
  renderBarcodeSvgByFormat,
  resolveMultiVariableText,
  SetPdfNativeTextSpansCommand,
  smoothSignatureStrokeQuadratic,
  toPdfmeTemplate,
  UniverPdfsPlugin,
} from '../index';

function makeSolidRgbPngDataUri(w: number, h: number, r = 44, g = 83, b = 241): string {
  const crcTable = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    crcTable[n] = c >>> 0;
  }
  const crc32 = (buf: Uint8Array): number => {
    let c = 0xffffffff;
    for (let i = 0; i < buf.length; i++) {
      c = crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
  };
  const chunk = (type: string, data: Uint8Array): Uint8Array => {
    const out = new Uint8Array(12 + data.length);
    const dv = new DataView(out.buffer);
    dv.setUint32(0, data.length, false);
    for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
    out.set(data, 8);
    dv.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)), false);
    return out;
  };
  const ihdr = new Uint8Array(13);
  const ihdrDv = new DataView(ihdr.buffer);
  ihdrDv.setUint32(0, w, false);
  ihdrDv.setUint32(4, h, false);
  ihdr[8] = 8;
  ihdr[9] = 2;
  const raw = new Uint8Array(h * (1 + w * 3));
  for (let y = 0; y < h; y++) {
    const rowStart = y * (1 + w * 3);
    raw[rowStart] = 0;
    for (let x = 0; x < w; x++) {
      const px = rowStart + 1 + x * 3;
      raw[px] = r;
      raw[px + 1] = g;
      raw[px + 2] = b;
    }
  }
  const idat = deflateSync(raw);
  const sig = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdrChunk = chunk('IHDR', ihdr);
  const idatChunk = chunk('IDAT', idat);
  const iendChunk = chunk('IEND', new Uint8Array(0));
  const png = new Uint8Array(sig.length + ihdrChunk.length + idatChunk.length + iendChunk.length);
  let offset = 0;
  for (const part of [sig, ihdrChunk, idatChunk, iendChunk]) {
    png.set(part, offset);
    offset += part.length;
  }
  return `data:image/png;base64,${Buffer.from(png).toString('base64')}`;
}

function decodePageContentStreams(doc: PDFDocument, pageIndex: number): string {
  const page = doc.getPages()[pageIndex];
  const contents = page.node.Contents();
  if (!contents) return '';
  const decodeOne = (obj: unknown): string => {
    const resolved = obj instanceof PDFRef ? doc.context.lookup(obj) : obj;
    if (resolved instanceof PDFRawStream) {
      return Buffer.from(decodePDFRawStream(resolved).decode()).toString('latin1');
    }
    return '';
  };
  if (contents instanceof PDFArray) {
    const chunks: string[] = [];
    for (let i = 0; i < contents.size(); i++) {
      chunks.push(decodeOne(contents.get(i)));
    }
    return chunks.join('\n');
  }
  return decodeOne(contents);
}

describe('@yudaocode/univer-pdfs Round 3 Deep Audit end-to-end verification suite', () => {
  it('1. emits explicit /AP /N Form XObjects + CJK /DR + /DA without /NeedAppearances, rotates widgets, and round-trips AcroForm metadata losslessly', async () => {
    const snap = createDefaultPdfUnitData({ id: 'r3-acroform', name: 'AcroForm Round 3' });
    const pageId = snap.document.pageOrder[0];
    const sigPngUri = makeSolidRgbPngDataUri(24, 10, 27, 28, 31);

    const cjkTextWidget: IPdfTextElement = {
      id: 'w-cjk-text',
      type: PdfElementType.TEXT,
      formFieldName: 'customerName',
      content: '上海远道信息科技有限公司',
      transform: { left: 40, top: 40, width: 180, height: 28, angle: 90 },
      style: { fontSize: 12, color: '#1B1C1F' },
    };
    const cjkSelectWidget: IPdfSelectElement = {
      id: 'w-cjk-select',
      type: PdfElementType.SELECT,
      fieldKey: 'regionName',
      options: ['华东大区', '华南大区', '华北大区'],
      value: '华南大区',
      transform: { left: 40, top: 90, width: 160, height: 26, angle: 0 },
    };
    const dateWidget: IPdfDateTimeElement = {
      id: 'w-date-time',
      type: PdfElementType.DATE_TIME,
      fieldKey: 'auditTime',
      dateKind: 'dateTime',
      format: 'YYYY年MM月DD日 HH:mm',
      locale: 'zh-CN',
      value: '2026-12-01T14:30:00',
      transform: { left: 40, top: 135, width: 190, height: 26, angle: 0 },
    };
    const checkWidget: IPdfCheckboxElement = {
      id: 'w-checkbox',
      type: PdfElementType.CHECKBOX,
      fieldKey: 'acceptClause',
      label: '已审阅并确认结算条款',
      checked: true,
      transform: { left: 40, top: 180, width: 176, height: 20, angle: 0 },
    };
    const radioWidget: IPdfRadioGroupElement = {
      id: 'w-radio',
      type: PdfElementType.RADIO_GROUP,
      fieldKey: 'payMethod',
      options: ['BankWire', 'CorporateCard'],
      value: 'CorporateCard',
      transform: { left: 40, top: 215, width: 180, height: 24, angle: 0 },
    };
    const sigWidget: IPdfSignatureElement = {
      id: 'w-sig',
      type: PdfElementType.SIGNATURE,
      fieldKey: 'chiefSignature',
      label: '财务总监签章',
      signerName: '王总监',
      signedAt: '2026-12-01T15:20:00Z',
      reason: '年度审计核准',
      signatureDataUri: sigPngUri,
      transform: { left: 260, top: 60, width: 180, height: 70, angle: 180 },
    };

    snap.editState.elementsByPage[pageId] = {
      [cjkTextWidget.id]: cjkTextWidget,
      [cjkSelectWidget.id]: cjkSelectWidget,
      [dateWidget.id]: dateWidget,
      [checkWidget.id]: checkWidget,
      [radioWidget.id]: radioWidget,
      [sigWidget.id]: sigWidget,
    };
    snap.editState.elementOrderByPage[pageId] = [
      cjkTextWidget.id,
      cjkSelectWidget.id,
      dateWidget.id,
      checkWidget.id,
      radioWidget.id,
      sigWidget.id,
    ];

    const pdfBytes = await exportPdfBytes(snap, undefined, { interactiveForm: true });
    const loadedDoc = await PDFDocument.load(pdfBytes);

    // 1) Verify `/AcroForm` has `/DR` (/Helv + /FCjk), `/DA`, and NO `/NeedAppearances`
    const acroFormObj = loadedDoc.catalog.lookup(PDFName.of('AcroForm'));
    expect(acroFormObj).toBeInstanceOf(PDFDict);
    const acroFormDict = acroFormObj as PDFDict;
    expect(acroFormDict.get(PDFName.of('NeedAppearances'))).toBeUndefined();
    const drDict = acroFormDict.lookup(PDFName.of('DR'), PDFDict);
    const drFontDict = drDict.lookup(PDFName.of('Font'), PDFDict);
    expect(drFontDict.get(PDFName.of('Helv'))).toBeDefined();
    expect(drFontDict.get(PDFName.of('FCjk'))).toBeDefined();
    expect(acroFormDict.get(PDFName.of('DA'))).toBeDefined();

    // 2) Verify EVERY widget annotation has an explicit `/AP << /N ... >>` Form XObject stream
    const page0 = loadedDoc.getPages()[0];
    const annots = page0.node.Annots();
    expect(annots).toBeInstanceOf(PDFArray);
    const annotCount = annots!.size();
    expect(annotCount).toBeGreaterThanOrEqual(7); // 1 text + 1 select + 1 date + 1 checkbox + 2 radio + 1 sig

    let foundRot90 = false;
    let foundSigApWithImage = false;
    for (let i = 0; i < annotCount; i++) {
      const widget = annots!.lookup(i, PDFDict);
      const apDict = widget.lookup(PDFName.of('AP'), PDFDict);
      expect(apDict).toBeInstanceOf(PDFDict);
      const nEntry = apDict.lookup(PDFName.of('N'));
      if (nEntry instanceof PDFRawStream) {
        const decoded = Buffer.from(decodePDFRawStream(nEntry).decode()).toString('latin1');
        expect(decoded.length).toBeGreaterThan(10);
        const ft = widget.lookup(PDFName.of('FT'));
        if (ft instanceof PDFName && ft.decodeText() === 'Sig') {
          const res = nEntry.dict.lookup(PDFName.of('Resources'), PDFDict);
          const xObj = res.lookupMaybe(PDFName.of('XObject'), PDFDict);
          if (xObj && xObj.entries().length > 0) {
            foundSigApWithImage = true;
          }
        }
      } else if (nEntry instanceof PDFDict) {
        const entries = nEntry.entries();
        expect(entries.length).toBeGreaterThan(0);
        for (const [, stateRef] of entries) {
          const stateStream = loadedDoc.context.lookup(stateRef);
          expect(stateStream).toBeInstanceOf(PDFRawStream);
          const decoded = Buffer.from(decodePDFRawStream(stateStream as PDFRawStream).decode()).toString('latin1');
          expect(decoded.length).toBeGreaterThan(4);
        }
      }

      const mk = widget.lookupMaybe(PDFName.of('MK'), PDFDict);
      const rot = mk?.lookupMaybe(PDFName.of('R'), PDFNumber);
      if (rot?.asNumber() === 90) {
        foundRot90 = true;
      }
    }
    expect(foundRot90).toBe(true);
    expect(foundSigApWithImage).toBe(true);

    // Signature visual must NOT be duplicated on the base page stream when `interactiveForm: true`
    const page0Resources = page0.node.Resources();
    const page0XObjects = page0Resources?.lookupMaybe(PDFName.of('XObject'), PDFDict);
    expect(page0XObjects ? page0XObjects.entries().length : 0).toBe(0);

    // 3) Add a `PDFOptionList` to verify `extractAcroFormValuesFromPdfBytes` handles `PDFOptionList` + `/FT /Sig` + CJK
    const form = loadedDoc.getForm();
    const optList = form.createOptionList('multiTags');
    optList.setOptions(['Alpha', 'Beta', 'Gamma']);
    optList.select(['Alpha', 'Gamma']);
    const withOptListBytes = await loadedDoc.save({ updateFieldAppearances: false });

    const extracted = await extractAcroFormValuesFromPdfBytes(withOptListBytes);
    expect(extracted.customerName).toBe('上海远道信息科技有限公司');
    expect(extracted.regionName).toBe('华南大区');
    expect(extracted.acceptClause).toBe(true);
    expect(extracted.payMethod).toBe('CorporateCard');
    expect(extracted.multiTags).toContain('Alpha');
    expect(extracted.multiTags).toContain('Gamma');
    expect(extracted.chiefSignature).toBe(sigPngUri);

    // 4) Lossless `importAcroFormPdfToUnit` round-trip
    const reimported = await importAcroFormPdfToUnit(pdfBytes, { title: 'Reimported AcroForm' });
    const rePageId = reimported.document.pageOrder[0];
    const reElements = Object.values(reimported.editState.elementsByPage[rePageId]);

    const reCheck = reElements.find((e): e is IPdfCheckboxElement => e.type === PdfElementType.CHECKBOX);
    expect(reCheck).toBeDefined();
    expect(reCheck!.label).toBe('已审阅并确认结算条款');
    expect(reCheck!.checked).toBe(true);
    expect(Math.round(reCheck!.transform.width)).toBe(176);

    const reDate = reElements.find((e): e is IPdfDateTimeElement => e.type === PdfElementType.DATE_TIME);
    expect(reDate).toBeDefined();
    expect(reDate!.dateKind).toBe('dateTime');
    expect(reDate!.format).toBe('YYYY年MM月DD日 HH:mm');
    expect(reDate!.locale).toBe('zh-CN');
    expect(reDate!.value).toBe('2026-12-01T14:30:00');

    const reSig = reElements.find((e): e is IPdfSignatureElement => e.type === PdfElementType.SIGNATURE);
    expect(reSig).toBeDefined();
    expect(reSig!.signerName).toBe('王总监');
    expect(reSig!.signedAt).toBe('2026-12-01T15:20:00Z');
    expect(reSig!.reason).toBe('年度审计核准');
    expect(reSig!.signatureDataUri).toBe(sigPngUri);
    expect(reSig!.transform.angle).toBe(180);

    const reText = reElements.find(
      (e): e is IPdfTextElement => e.type === PdfElementType.TEXT && e.formFieldName === 'customerName'
    );
    expect(reText).toBeDefined();
    expect(reText!.content).toBe('上海远道信息科技有限公司');
    expect(reText!.transform.angle).toBe(90);
  });

  it('2. renders underline/strikethrough/italic/justify/characterSpacing, bidirectional dynamicFontSize, safe {price * qty} expressions, and #elementName /GoTo links', async () => {
    // 1) Bidirectional `computeDynamicFontSize` (grows toward max, shrinks toward min at 0.25pt, horizontal vs vertical)
    const grown = computeDynamicFontSize({
      text: 'VIP',
      widthPt: 220,
      heightPt: 80,
      min: 8,
      max: 36,
      fit: 'vertical',
    });
    expect(grown).toBeGreaterThan(28);
    expect(grown).toBeLessThanOrEqual(36);

    const shrunk = computeDynamicFontSize({
      text: 'Long contractual paragraph requiring automatic font reduction to fit cleanly inside a compact bounding box without clipping.',
      widthPt: 140,
      heightPt: 38,
      min: 6,
      max: 24,
      fit: 'vertical',
    });
    expect(shrunk).toBeGreaterThanOrEqual(6);
    expect(shrunk).toBeLessThan(11);
    expect(Number.isInteger(shrunk * 4)).toBe(true); // 0.25pt precision

    const horizFit = computeDynamicFontSize({
      text: 'Consolidated Annual Revenue Statement',
      widthPt: 180,
      heightPt: 90,
      min: 6,
      max: 28,
      fit: 'horizontal',
    });
    const vertFit = computeDynamicFontSize({
      text: 'Consolidated Annual Revenue Statement',
      widthPt: 180,
      heightPt: 90,
      min: 6,
      max: 28,
      fit: 'vertical',
    });
    expect(horizFit).toBeLessThan(vertFit);

    // 2) Zero-`eval` safe recursive-descent expression evaluator
    expect(evaluateSafeTemplateExpression('price * qty', { price: 12.5, qty: 4 })).toEqual({
      ok: true,
      value: 50,
    });
    expect(
      resolveMultiVariableText(
        'Total: {price * qty} ({price * qty >= 50 ? "VIP-" + tier : "STD"}) Taxed: {Math.round(price * qty * 1.13)}',
        { price: 12.5, qty: 4, tier: 'GOLD' }
      )
    ).toBe('Total: 50 (VIP-GOLD) Taxed: 57');
    const protoAttempt = evaluateSafeTemplateExpression('constructor.prototype', { price: 10 });
    expect(protoAttempt).toEqual({ ok: true, value: undefined });
    const unsafeCallAttempt = evaluateSafeTemplateExpression('eval(1)', { price: 10 });
    expect(unsafeCallAttempt.ok).toBe(false);

    // 3) pdfme round-trip + multi-page PDF export with decorations, expressions & `#targetAnchor` `/GoTo`
    const snap = createDefaultPdfUnitData({ id: 'r3-text', name: 'Text Decorations & GoTo' });
    const p1Id = snap.document.pageOrder[0];
    const p2Id = 'page-2';
    snap.document.pageOrder.push(p2Id);
    snap.document.pages[p2Id] = {
      id: p2Id,
      title: 'Page 2',
      pageSize: { width: 595.28, height: 841.89 },
    };

    const asciiDecorated: IPdfTextElement = {
      id: 'txt-ascii',
      name: 'introClause',
      type: PdfElementType.TEXT,
      content:
        'Amount {price * qty} USD justified multi word sentence ensuring word spacing and vector underline plus strikethrough lines render cleanly.',
      linkUrl: '#appendixTarget',
      dynamicFontSize: { min: 7, max: 14, fit: 'vertical' },
      transform: { left: 40, top: 50, width: 260, height: 80, angle: 0 },
      style: {
        fontFamily: 'Times-Roman',
        fontSize: 12,
        fontWeight: 'bold',
        italic: true,
        underline: true,
        strikethrough: true,
        characterSpacing: 1.25,
        textAlign: 'justify',
        color: '#1B1C1F',
      },
    };
    const cjkDecorated: IPdfTextElement = {
      id: 'txt-cjk',
      type: PdfElementType.TEXT,
      content: '中文斜体下划线与删除线字距测试',
      dynamicFontSize: { min: 8, max: 20, fit: 'horizontal' },
      transform: { left: 40, top: 150, width: 280, height: 36, angle: 0 },
      style: {
        fontSize: 14,
        italic: true,
        underline: true,
        strikethrough: true,
        characterSpacing: 1.5,
        color: '#2C53F1',
      },
    };
    const targetAnchor: IPdfTextElement = {
      id: 'txt-target-p2',
      name: 'appendixTarget',
      type: PdfElementType.TEXT,
      content: 'Appendix Target Section',
      transform: { left: 72, top: 120, width: 200, height: 28, angle: 0 },
      style: { fontSize: 14, fontWeight: 'bold' },
    };

    snap.editState.elementsByPage[p1Id] = {
      [asciiDecorated.id]: asciiDecorated,
      [cjkDecorated.id]: cjkDecorated,
    };
    snap.editState.elementOrderByPage[p1Id] = [asciiDecorated.id, cjkDecorated.id];
    snap.editState.elementsByPage[p2Id] = { [targetAnchor.id]: targetAnchor };
    snap.editState.elementOrderByPage[p2Id] = [targetAnchor.id];

    const pdfme = toPdfmeTemplate(snap);
    const roundTripped = fromPdfmeTemplate(pdfme);
    const rtP1Els = Object.values(
      roundTripped.editState.elementsByPage[roundTripped.document.pageOrder[0]]
    ) as IPdfTextElement[];
    const rtAscii = rtP1Els[0];
    const rtCjk = rtP1Els[1];
    expect(rtAscii.dynamicFontSize).toEqual({ min: 7, max: 14, fit: 'vertical' });
    expect(rtCjk.dynamicFontSize).toEqual({ min: 8, max: 20, fit: 'horizontal' });
    expect(rtAscii.style?.strikethrough).toBe(true);
    expect(rtAscii.style?.underline).toBe(true);
    expect(rtAscii.style?.italic).toBe(true);
    expect(rtAscii.style?.characterSpacing).toBe(1.25);
    expect(rtAscii.style?.textAlign).toBe('justify');

    const bytes = await exportPdfBytes(snap, { price: 25, qty: 6 }, { cjkTextMode: 'cid-vector' });
    const doc = await PDFDocument.load(bytes);
    const p1Stream = decodePageContentStreams(doc, 0);

    // Bold+Italic standard font (`Times-BoldItalic`), `1.25 Tc`, justified `Tw`, CJK oblique `0.2126`, and vector lines
    const p1Fonts = doc.getPages()[0].node.Resources()?.lookup(PDFName.of('Font'), PDFDict);
    const fontBaseNames = (p1Fonts?.entries() ?? []).map(([, ref]) => {
      const fDict = doc.context.lookup(ref, PDFDict);
      const bn = fDict.get(PDFName.of('BaseFont'));
      return bn ? bn.toString() : '';
    });
    expect(fontBaseNames.some((n) => n.includes('Times-BoldItalic'))).toBe(true);
    expect(p1Stream).toContain('1.25 Tc');
    expect(p1Stream).toContain(' Tw');
    expect(p1Stream).toContain('0.2126'); // CJK italic skew matrix
    expect(p1Stream.toUpperCase()).toContain(Buffer.from('Amount 150 USD', 'latin1').toString('hex').toUpperCase());

    // `#appendixTarget` resolves to `/Annot /Subtype /Link /A << /S /GoTo /D [page2Ref /XYZ 72 topY null] >>`
    const p1Annots = doc.getPages()[0].node.Annots();
    expect(p1Annots).toBeInstanceOf(PDFArray);
    const linkAnnot = p1Annots!.lookup(0, PDFDict);
    const actionDict = linkAnnot.lookup(PDFName.of('A'), PDFDict);
    expect(actionDict.get(PDFName.of('S'))?.toString()).toBe('/GoTo');
    const destArr = actionDict.lookup(PDFName.of('D'), PDFArray);
    expect(destArr.get(0)).toEqual(doc.getPages()[1].ref);
    expect(destArr.get(1)?.toString()).toBe('/XYZ');
    expect((destArr.get(2) as PDFNumber).asNumber()).toBeCloseTo(72, 1);
    expect((destArr.get(3) as PDFNumber).asNumber()).toBeCloseTo(841.89 - 120, 1);
  });

  it('3. supports options-object & positional Facade overloads, detached FPdfImageBuilder, z-order stacking, subclass methods, and commitActiveEditing()', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const injector = univer.__getInjector();
    const commandService = injector.get(ICommandService);
    const selectionService = injector.get(IPdfSelectionService);

    const pdf = univerAPI.createPdf({ id: 'r3-facade-unit', name: 'Facade Overloads' });
    const page = pdf.getPages()[0];

    // Enum extensions on `FEnum.get()`
    const enums = FEnum.get();
    expect(enums.PdfImageSourceType.DATA_URI).toBe(PdfImageSourceType.DATA_URI);
    expect(enums.PdfTableBorderStyle.DASHED).toBe(PdfTableBorderStyle.DASHED);

    // Options-object AND positional overloads on `FPdfPage`
    const tbOpts = page.insertTextBox({
      text: 'Options TextBox',
      left: 36,
      top: 36,
      width: 200,
      height: 28,
    });
    const tbPos = page.insertTextBox('Positional TextBox', { left: 36, top: 72 });
    expect(tbOpts).toBeInstanceOf(FPdfTextBox);
    expect(tbPos.getText()).toBe('Positional TextBox');
    tbOpts.setTextAnchor(PdfTextAnchor.CENTER);
    expect(tbOpts.getTextAnchor()).toBe(PdfTextAnchor.CENTER);
    tbOpts.setTextStyle(0, 7, { fontWeight: 'bold', strikethrough: true, color: '#2C53F1' });
    expect(tbOpts.getTextRuns().length).toBeGreaterThanOrEqual(2);
    expect(tbOpts.getTextRuns()[0].strikethrough).toBe(true);

    // `FPdfParagraph`
    const para = page.insertParagraph({
      blocks: [{ text: 'Clause 1' }],
      left: 36,
      top: 110,
      width: 240,
      height: 48,
    });
    expect(para).toBeInstanceOf(FPdfParagraph);
    para.appendBlock('Clause 3');
    para.insertBlock(1, 'Clause 2', { fontWeight: 'bold' });
    para.setBlockText(0, 'Clause 1 Revised');
    para.setBlockStyle(2, { italic: true });
    expect(para.getBlocks().map((b) => b.text)).toEqual(['Clause 1 Revised', 'Clause 2', 'Clause 3']);
    para.removeBlock(1);
    expect(para.getBlocks()).toHaveLength(2);
    expect(page.getParagraphs().length).toBeGreaterThanOrEqual(1);

    // `FPdfList` with 0..8 item levels & startNumber
    const list = page.insertList({
      items: ['Root Item', 'Child Item'],
      kind: PdfListKind.ORDERED,
      startNumber: 3,
      left: 36,
      top: 170,
    });
    expect(list).toBeInstanceOf(FPdfList);
    list.insertItem(1, 'Nested Step', 2);
    list.changeItemLevel(2, 99); // clamped to 8
    list.setItemText(0, 'Root Step Updated');
    list.setStartNumber(5);
    expect(list.getStartNumber()).toBe(5);
    expect([list.getItemLevel(0), list.getItemLevel(1), list.getItemLevel(2)]).toEqual([0, 2, 8]);
    list.removeItem(1);
    expect(list.getItems()).toEqual(['Root Step Updated', 'Child Item']);

    // `FPdfTable` & `FPdfTableCell`
    const table = page.insertTable({
      rows: [
        ['A1', 'B1'],
        ['A2', 'B2'],
      ],
      headers: ['Col A', 'Col B'],
      left: 36,
      top: 250,
      width: 260,
      height: 80,
    });
    expect(table).toBeInstanceOf(FPdfTable);
    table.resize(3, 3);
    expect(table.getRowCount()).toBe(3);
    expect(table.getColumnCount()).toBe(3);
    table.setTheme('corporate-blue');
    expect(table.getTheme()).toBe('corporate-blue');
    table.setStyle({ showHead: false, borderStyle: 'dashed', borderWidth: 1.25 });
    expect(table.getStyle().showHead).toBe(false);
    expect(table.getStyle().borderStyle).toBe('dashed');
    const cell00 = table.getCell(0, 0);
    cell00.setStyle({ backgroundColor: '#F3F5FF', verticalAlign: PdfTableCellVerticalAlign.BOTTOM });
    expect(cell00.getStyle().backgroundColor).toBe('#F3F5FF');
    expect(cell00.getStyle().verticalAlign).toBe(PdfTableCellVerticalAlign.BOTTOM);

    // Detached `FPdfImageBuilder` -> does NOT mutate page until `page.insertImage(info, index?)`
    const pngUri = makeSolidRgbPngDataUri(8, 6);
    expect(page.getImages()).toHaveLength(0);
    const detachedInfo = page
      .newImage()
      .setSource(pngUri)
      .setAbsolutePosition(330, 36)
      .setSize(90, 60)
      .setRotation(15)
      .setCrop({ top: 0.1, right: 0.05, bottom: 0, left: 0 })
      .setOpacity(0.8)
      .build();
    expect(page.getImages()).toHaveLength(0); // Strictly detached!

    const insertedImg = page.insertImage(detachedInfo, 0);
    expect(insertedImg).toBeInstanceOf(FPdfImage);
    expect(page.getImages()).toHaveLength(1);
    expect(page.getElements()[0].getId()).toBe(insertedImg.getId()); // Inserted at z-index 0
    expect(insertedImg.getSource()).toBe(pngUri);
    expect(insertedImg.getImageSourceType()).toBe(PdfImageSourceType.DATA_URI);
    expect(insertedImg.getOpacity()).toBeCloseTo(0.8, 3);
    expect(insertedImg.getCrop()!.top).toBeCloseTo(0.1, 3);
    expect(insertedImg.toBuilder().build().opacity).toBeCloseTo(0.8, 3);

    const asyncImg = await page.insertImageAsync(pngUri, { left: 330, top: 110, width: 64, height: 48 });
    expect(asyncImg).toBeInstanceOf(FPdfImage);
    expect(page.getImages()).toHaveLength(2);

    // `FPdfDivider` & `FPdfAnnotation`
    const divider = page.insertDivider({ top: 350, strokeColor: '#4E5565', strokeWidth: 1.5 });
    expect(divider).toBeInstanceOf(FPdfDivider);
    divider.setStroke({ color: '#2C53F1', width: 2 });
    expect(divider.getStroke()).toMatchObject({ color: '#2C53F1', width: 2 });

    const annot = page.insertAnnotation({
      type: PdfAnnotationType.HIGHLIGHT,
      left: 330,
      top: 180,
      width: 80,
      height: 40,
      comment: 'Check section',
    });
    expect(annot).toBeInstanceOf(FPdfAnnotation);
    annot.setStyle({ color: '#2C53F1', opacity: 0.75 });
    expect(annot.getStyle().color).toBe('#2C53F1');
    expect(Array.isArray(annot.getInk())).toBe(true);
    expect(annot.getMarkup().bounds.width).toBe(80);

    // Z-order stacking (`bringToFront`, `sendToBack`, `bringForward`, `sendBackward`), `getTransform/setTransform`, `setVisible`
    insertedImg.bringToFront();
    expect(page.getElements()[page.getElements().length - 1].getId()).toBe(insertedImg.getId());
    insertedImg.sendBackward();
    expect(page.getElements()[page.getElements().length - 2].getId()).toBe(insertedImg.getId());
    insertedImg.bringForward();
    expect(page.getElements()[page.getElements().length - 1].getId()).toBe(insertedImg.getId());
    insertedImg.sendToBack();
    expect(page.getElements()[0].getId()).toBe(insertedImg.getId());

    tbPos.setTransform({ left: 48, top: 80, angle: 12 });
    expect(tbPos.getTransform().left).toBe(48);
    expect(tbPos.getTransform().angle).toBe(12);
    tbPos.setVisible(false);
    expect(tbPos.isVisible()).toBe(false);
    tbPos.setVisible(true);
    expect(tbPos.isVisible()).toBe(true);

    // `page.getData()` & `page.getTextSpans()` -> `FPdfTextSpan` (`getId()`, `getTextRuns()`)
    commandService.syncExecuteCommand(SetPdfNativeTextSpansCommand.id, {
      unitId: pdf.getId(),
      nativeTextSpansByPage: {
        [page.getId()]: [
          {
            id: 'span-native-r3',
            pageIndex: 0,
            text: 'Native Extractable Clause',
            left: 36,
            top: 400,
            width: 150,
            height: 14,
            fontSize: 11,
          },
        ],
      },
    });
    expect(page.getData().id).toBe(page.getId());
    const spans = page.getTextSpans();
    expect(spans.length).toBeGreaterThanOrEqual(2);
    const nativeSpan = spans.find((s) => s.getId().startsWith('span-native-r3'));
    expect(nativeSpan).toBeInstanceOf(FPdfTextSpan);
    expect(nativeSpan!.getTextRuns()[0].text).toBe('Native Extractable Clause');

    // Active inline-edit commit BEFORE `exportPdfAsync`
    let committerInvoked = 0;
    const dispCommit = selectionService.registerActiveEditorCommitter(() => {
      committerInvoked += 1;
      tbOpts.setText('Flushed Inline Textarea Edit');
    });
    const exportedBytes = await univerAPI.exportPdfAsync(pdf);
    expect(committerInvoked).toBe(1);
    expect(tbOpts.getText()).toBe('Flushed Inline Textarea Edit');
    dispCommit.dispose();

    // Dual `appendPdfAsync(source, unitId?)` AND `appendPdfAsync(targetPdf, source)` overloads
    const singlePageBytes = await exportPdfBytes(createDefaultPdfUnitData({ id: 'src-1', name: 'Single' }));
    expect(pdf.getPages()).toHaveLength(1);
    await univerAPI.appendPdfAsync(singlePageBytes, pdf.getId());
    expect(pdf.getPages()).toHaveLength(2);
    await univerAPI.appendPdfAsync(pdf, singlePageBytes);
    expect(pdf.getPages()).toHaveLength(3);
    expect(exportedBytes.byteLength).toBeGreaterThan(500);

    univer.dispose();
  });

  it('4. dispatches all 8 first-class PDF lifecycle & cancellable IO events on univerAPI.Event', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const injector = univer.__getInjector();
    const selectionService = injector.get(IPdfSelectionService);
    const ioService = injector.get(IPdfIoService);

    const eventsLog: string[] = [];
    let selectedCount = 0;
    let changedFieldValue: string | boolean = '';
    let exportedByteLen = 0;

    univerAPI.addEvent(univerAPI.Event.PdfLoaded, (params) => {
      eventsLog.push(`loaded:${params.unitId}`);
    });
    univerAPI.addEvent(univerAPI.Event.PdfPageChanged, (params) => {
      eventsLog.push(`pageChanged:${params.pageId}`);
    });
    univerAPI.addEvent(univerAPI.Event.PdfElementSelected, (params) => {
      selectedCount = params.elements.length;
      eventsLog.push(`selected:${params.elementIds.join(',')}`);
    });
    univerAPI.addEvent(univerAPI.Event.PdfFormFieldChanged, (params) => {
      changedFieldValue = params.value as string | boolean;
      eventsLog.push(`field:${params.fieldName}=${String(params.value)}`);
    });
    univerAPI.addEvent(univerAPI.Event.PdfExported, (params) => {
      exportedByteLen = params.byteLength;
      eventsLog.push(`exported:${params.unitId}`);
    });
    univerAPI.addEvent(univerAPI.Event.PdfDisposed, (params) => {
      eventsLog.push(`disposed:${params.unitId}`);
    });

    const pdf = univerAPI.createPdf({ id: 'evt-unit', name: 'Events Unit' });
    expect(eventsLog).toContain('loaded:evt-unit');

    const p1 = pdf.getPages()[0];
    const tb = p1.insertTextBox({ text: 'Initial Value', left: 40, top: 40 });
    tb.update({ formFieldName: 'orderCode', content: 'ORD-900' });
    expect(changedFieldValue).toBe('ORD-900');
    expect(eventsLog).toContain('field:orderCode=ORD-900');

    const p2 = pdf.insertPage(1);
    selectionService.setActivePage(p2.getId());
    expect(eventsLog).toContain(`pageChanged:${p2.getId()}`);

    selectionService.setActivePage(p1.getId());
    selectionService.selectElements([tb.getId()]);
    expect(selectedCount).toBe(1);
    expect(eventsLog).toContain(`selected:${tb.getId()}`);

    // Cancellable `BeforePdfExport`
    const cancelExpDisp = univerAPI.addEvent(univerAPI.Event.BeforePdfExport, (params) => {
      params.cancel = true;
    });
    await expect(pdf.exportPdf()).rejects.toThrow(CanceledError);
    cancelExpDisp.dispose();

    // Non-cancelled export fires `PdfExported`
    const bytes = await pdf.exportPdf();
    expect(bytes.byteLength).toBeGreaterThan(400);
    expect(exportedByteLen).toBe(bytes.byteLength);
    expect(eventsLog).toContain('exported:evt-unit');

    // Cancellable `BeforePdfPrint`
    const cancelPrintDisp = univerAPI.addEvent(univerAPI.Event.BeforePdfPrint, (params) => {
      params.cancel = true;
    });
    const printCancelled = ioService.runBeforePrintHooks({
      unitId: pdf.getId(),
      snapshot: pdf.save(),
      mode: 'browser',
    });
    expect(printCancelled).toBe(true);
    cancelPrintDisp.dispose();

    // `PdfDisposed`
    univerAPI.disposeUnit('evt-unit');
    expect(eventsLog).toContain('disposed:evt-unit');

    univer.dispose();
  });

  it('5. renders TABLE with showHead: false, colSpan/rowSpan cell merges without interior grid lines, per-cell verticalAlign/styles, and dashed/dotted borders', async () => {
    const rawRows: string[][] = [
      ['Merged Master Cell', 'Ignored Overlapped', 'Row0-Col2'],
      ['Ignored Row1-Col0', 'Ignored Row1-Col1', 'Row1-Col2'],
      ['Row2-Col0', 'Row2-Col1', 'Row2-Col2'],
    ];

    const baseTable: IPdfTableElement = {
      id: 'tbl-r3',
      type: PdfElementType.TABLE,
      showHead: false,
      headerHeight: 26,
      rowHeight: 24,
      borderColor: '#31363F',
      borderWidth: 1,
      borderStyle: 'dashed',
      borderWidths: { top: 1.5, right: 0.75, bottom: 2, left: 0.75 },
      merges: [{ row: 0, col: 0, rowSpan: 2, colSpan: 2 }],
      cellStyles: {
        '0:0': {
          backgroundColor: '#F3F5FF',
          color: '#2C53F1',
          fontWeight: 'bold',
          verticalAlign: 'bottom',
          borderStyle: 'dotted',
        },
      },
      metadata: {
        cellVerticalAligns: { '1:2': 'top' },
      },
      columns: [
        { id: 'c1', header: 'HIDDEN_HEAD_1', field: 'c1', widthRatio: 1, align: 'left' },
        { id: 'c2', header: 'HIDDEN_HEAD_2', field: 'c2', widthRatio: 1, align: 'center' },
        { id: 'c3', header: 'HIDDEN_HEAD_3', field: 'c3', widthRatio: 1, align: 'right', verticalAlign: 'bottom' },
      ],
      rows: rawRows,
      transform: { left: 40, top: 30, width: 420, height: 120, angle: 0 },
    };

    // 1) `paginatePdfTableRows` reclaims `headerHeight` (`26pt`) when `showHead === false`:
    // With `pageHeight = 112` and `top = 30`: `showHead: false` fits all 3 rows (`3 * 24 = 72pt`) in 1 chunk,
    // whereas `showHead: true` (`26 + 3 * 24 = 98pt > 112 - 30 - 8`) splits across 2 chunks!
    const chunksNoHead = paginatePdfTableRows(baseTable, rawRows, 112);
    const chunksWithHead = paginatePdfTableRows({ ...baseTable, showHead: true }, rawRows, 112);
    expect(chunksNoHead).toHaveLength(1);
    expect(chunksWithHead).toHaveLength(2);

    // 2) `pdfme` lossless round-trip
    const snap = createDefaultPdfUnitData({ id: 'r3-table', name: 'Table Enhancements' });
    const pageId = snap.document.pageOrder[0];
    snap.editState.elementsByPage[pageId] = { [baseTable.id]: baseTable };
    snap.editState.elementOrderByPage[pageId] = [baseTable.id];

    const rtSnap = fromPdfmeTemplate(toPdfmeTemplate(snap));
    const rtPageId = rtSnap.document.pageOrder[0];
    const rtTable = Object.values(rtSnap.editState.elementsByPage[rtPageId])[0] as IPdfTableElement;
    expect(rtTable.showHead).toBe(false);
    expect(rtTable.borderStyle).toBe('dashed');
    expect(rtTable.borderWidths).toEqual({ top: 1.5, right: 0.75, bottom: 2, left: 0.75 });
    expect(rtTable.merges).toEqual([{ row: 0, col: 0, rowSpan: 2, colSpan: 2 }]);
    expect(rtTable.cellStyles?.['0:0']?.verticalAlign).toBe('bottom');

    // 3) PDF stream verification: header omitted, overlapped merge cells suppressed, dashed & dotted operators emitted
    const mergedBytes = await exportPdfBytes(snap);
    const unmergedSnap = structuredClone(snap);
    (unmergedSnap.editState.elementsByPage[pageId][baseTable.id] as IPdfTableElement).merges = [];
    const unmergedBytes = await exportPdfBytes(unmergedSnap);

    const mergedDoc = await PDFDocument.load(mergedBytes);
    const unmergedDoc = await PDFDocument.load(unmergedBytes);
    const mergedStream = decodePageContentStreams(mergedDoc, 0);
    const unmergedStream = decodePageContentStreams(unmergedDoc, 0);

    const hex = (s: string) => Buffer.from(s, 'latin1').toString('hex').toUpperCase();
    expect(mergedStream.toUpperCase()).not.toContain(hex('HIDDEN_HEAD_1'));
    expect(mergedStream.toUpperCase()).toContain(hex('Merged Master Cell'));
    expect(mergedStream.toUpperCase()).not.toContain(hex('Ignored Overlapped'));
    expect(mergedStream).toContain('] 0 d'); // dashed/dotted PDF dash pattern operator

    const countStrokes = (s: string) => (s.match(/\bS\b/g) ?? []).length;
    expect(countStrokes(mergedStream)).toBeLessThan(countStrokes(unmergedStream));
  });

  it('6. renders independent barcode textColor vs barColor and pure-vector CMYK QRCODE with opacity and rotation', async () => {
    // 1) SVG encoder independent `textColor` vs `foregroundColor`
    const svg = renderBarcodeSvgByFormat('CODE128', 'SHIP-8899', {
      foregroundColor: '#1B1C1F',
      textColor: '#2C53F1',
      backgroundColor: '#FFFFFF',
      displayValue: true,
    });
    expect(svg).toContain('fill="#1B1C1F"');
    expect(svg).toContain('<text ');
    expect(svg).toContain('fill="#2C53F1"');

    // 2) `pdfme` round-trip + pure-vector PDF export
    const snap = createDefaultPdfUnitData({ id: 'r3-codes', name: 'Barcode & Vector QR' });
    const pageId = snap.document.pageOrder[0];

    const barcodeEl: IPdfBarcodeElement = {
      id: 'bc-1',
      type: PdfElementType.BARCODE,
      barcodeFormat: 'CODE128',
      content: 'SHIP-8899',
      displayValue: true,
      foregroundColor: '#1B1C1F',
      barColor: '#1B1C1F',
      textColor: '#2C53F1',
      backgroundColor: '#FFFFFF',
      transform: { left: 40, top: 50, width: 200, height: 64, angle: 0 },
    };
    const qrEl: IPdfQrCodeElement = {
      id: 'qr-cmyk',
      type: PdfElementType.QRCODE,
      content: 'https://yudao.iocoder.cn/verify/2026',
      foregroundColor: '#2C53F1',
      backgroundColor: '#F9FAFB',
      colorType: 'cmyk',
      opacity: 0.65,
      transform: { left: 300, top: 50, width: 110, height: 110, angle: 45 },
    };

    snap.editState.elementsByPage[pageId] = {
      [barcodeEl.id]: barcodeEl,
      [qrEl.id]: qrEl,
    };
    snap.editState.elementOrderByPage[pageId] = [barcodeEl.id, qrEl.id];

    const rt = fromPdfmeTemplate(toPdfmeTemplate(snap));
    const rtPageId = rt.document.pageOrder[0];
    const rtBarcode = Object.values(rt.editState.elementsByPage[rtPageId]).find(
      (e): e is IPdfBarcodeElement => e.type === PdfElementType.BARCODE
    );
    expect(rtBarcode?.barColor).toBe('#1B1C1F');
    expect(rtBarcode?.textColor).toBe('#2C53F1');

    const bytes = await exportPdfBytes(snap);
    const doc = await PDFDocument.load(bytes);
    const page0 = doc.getPages()[0];

    // ZERO raster XObject images on page — both BARCODE and QRCODE are 100% crisp vector paths!
    const xObjects = page0.node.Resources()?.lookupMaybe(PDFName.of('XObject'), PDFDict);
    expect(xObjects ? xObjects.entries().length : 0).toBe(0);

    // ExtGState opacity dictionary registered for `opacity: 0.65`
    const extGState = page0.node.Resources()?.lookupMaybe(PDFName.of('ExtGState'), PDFDict);
    expect(extGState ? extGState.entries().length : 0).toBeGreaterThan(0);

    const stream = decodePageContentStreams(doc, 0);
    expect(stream).toContain(' k'); // CMYK fill operator for `colorType: 'cmyk'` QRCODE
    expect(stream).toContain('0.7071'); // 45-degree rotation matrix `cm`
    expect(stream).toContain('0.1725'); // `#2C53F1` blue RGB text color vs `#1B1C1F` dark bar color
    expect(stream.toUpperCase()).toContain(Buffer.from('SHIP-8899', 'latin1').toString('hex').toUpperCase());
  });

  it('7. computes equal-gap horizontal/vertical snap guides, multi-paste cascade offsets, and quadratic signature stroke smoothing', () => {
    // 1) Equal horizontal spacing: A=[40..100], B=[130..190] (gap=30) -> dragging C (width=60) near left=222.4 snaps to left=220!
    const stationaryBoxes = [
      { id: 'a', left: 40, top: 40, width: 60, height: 40 },
      { id: 'b', left: 130, top: 40, width: 60, height: 40 },
      { id: 'v1', left: 40, top: 120, width: 60, height: 40 }, // vertical gap from `a` (top=40..80 -> 120..160) is 40
    ];
    const snapH = computeSmartSnapWithEqualGap({
      stationaryBoxes,
      candidateLeft: 222.4,
      candidateTop: 40,
      width: 60,
      height: 40,
      pageWidth: 595,
      pageHeight: 842,
      thresholdPt: 5,
    });
    expect(snapH.left).toBe(220);
    expect(snapH.guides.some((g) => g.kind === 'gap' && g.axis === 'x' && g.gapValuePt === 30)).toBe(true);

    // Equal vertical spacing: `a`=[40..80], `v1`=[120..160] (gap=40) -> dragging D near top=197.5 snaps to top=200!
    const snapV = computeSmartSnapWithEqualGap({
      stationaryBoxes,
      candidateLeft: 40,
      candidateTop: 197.5,
      width: 60,
      height: 40,
      pageWidth: 595,
      pageHeight: 842,
      thresholdPt: 5,
    });
    expect(snapV.top).toBe(200);
    expect(snapV.guides.some((g) => g.kind === 'gap' && g.axis === 'y' && g.gapValuePt === 40)).toBe(true);

    // 2) Multi-paste cascade offset (`14 * pasteStep`) + `PdfSelectionService.nextPasteStep()`
    expect(computePasteCascadeOffset(1)).toEqual({ dx: 14, dy: 14 });
    expect(computePasteCascadeOffset(3)).toEqual({ dx: 42, dy: 42 });

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverPdfsPlugin);
    const sel = univer.__getInjector().get(IPdfSelectionService);
    sel.setClipboard([
      {
        id: 'clip-1',
        type: PdfElementType.TEXT,
        content: 'Copied',
        transform: { left: 20, top: 20, width: 80, height: 24, angle: 0 },
      },
    ]);
    expect(sel.getPasteStep()).toBe(0);
    expect(sel.nextPasteStep()).toBe(1);
    expect(sel.nextPasteStep()).toBe(2);
    sel.setClipboard([]);
    expect(sel.getPasteStep()).toBe(0);
    univer.dispose();

    // 3) Handwritten signature quadratic Bezier stroke smoothing
    const smoothed = smoothSignatureStrokeQuadratic([
      { x: 10, y: 20 },
      { x: 30, y: 50 },
      { x: 60, y: 25 },
      { x: 95, y: 45 },
    ]);
    expect(smoothed[0]).toEqual({ type: 'M', x: 10, y: 20 });
    const qSegs = smoothed.filter((s) => s.type === 'Q');
    expect(qSegs.length).toBeGreaterThanOrEqual(2);
    const lastSeg = smoothed[smoothed.length - 1];
    expect(lastSeg).toEqual({ type: 'Q', cx: 60, cy: 25, x: 95, y: 45 });
  });
});
