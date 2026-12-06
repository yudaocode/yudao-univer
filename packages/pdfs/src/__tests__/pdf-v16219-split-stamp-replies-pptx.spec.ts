import {
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  RedoCommand,
  Univer,
  UniverInstanceType,
  UndoCommand,
} from '@univerjs/core';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import {
  AddPdfAnnotationReplyCommand,
  AddPdfElementCommand,
  AddPdfPageCommand,
  buildPdfApprovalStampSvg,
  convertPdfBytesToPptxBytes,
  convertPdfUnitToPptxBytes,
  createDefaultPdfUnitData,
  createPdfApprovalStampElement,
  createPdfApprovalStampSvgElement,
  DeletePdfAnnotationReplyCommand,
  encryptPdfBytes,
  exportPdfBytes,
  type IPdfAnnotationElement,
  type IPdfAnnotationReply,
  type IPdfPage,
  parsePdfPageRangeSpec,
  PDF_STANDARD_STAMP_PRESETS,
  PdfElementType,
  type PdfUnitModel,
  PPTX_EMU_PER_PT,
  SetPdfAnnotationReviewStatusCommand,
  SetPdfBookmarksCommand,
  SetPdfNativeTextSpansCommand,
  SetPdfPageCropBoxCommand,
  splitPdfBytesByRanges,
  splitPdfUnitByRanges,
  UniverPdfsPlugin,
} from '../index';

function parseStoredZipEntries(zipBytes: Uint8Array): Map<string, Uint8Array> {
  const entries = new Map<string, Uint8Array>();
  const dec = new TextDecoder();
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  let offset = 0;

  while (offset + 30 <= zipBytes.byteLength) {
    const sig = view.getUint32(offset, true);
    if (sig !== 0x04034b50) {
      break;
    }
    const compSize = view.getUint32(offset + 18, true);
    const nameLen = view.getUint16(offset + 26, true);
    const extraLen = view.getUint16(offset + 28, true);
    const nameStart = offset + 30;
    const dataStart = nameStart + nameLen + extraLen;
    const path = dec.decode(zipBytes.subarray(nameStart, nameStart + nameLen));
    const payload = zipBytes.slice(dataStart, dataStart + compSize);
    entries.set(path, payload);
    offset = dataStart + compSize;
  }

  return entries;
}

function createHarness() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverPdfsPlugin);
  const injector = univer.__getInjector();
  const commandService = injector.get(ICommandService);
  const instanceService = injector.get(IUniverInstanceService);

  const unit = instanceService.createUnit<Record<string, unknown>, PdfUnitModel>(
    UniverInstanceType.UNIVER_PDF,
    { id: 'pdf-v16219-unit', name: 'Split Stamp Replies PPTX Spec' }
  );
  instanceService.focusUnit(unit.getUnitId());

  return { univer, commandService, instanceService, unit };
}

const TINY_PNG_DATA_URL =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

describe('PDF Split/Extract, CropBox, Standard Approval Stamps, Threaded Replies & PPTX Converter (v1.6.219)', () => {
  it('parses 1-based page groups, odd/even, and everyNPages via parsePdfPageRangeSpec', () => {
    expect(parsePdfPageRangeSpec('1-3, 5, 7-9', 10)).toEqual([
      [0, 1, 2],
      [4],
      [6, 7, 8],
    ]);
    expect(parsePdfPageRangeSpec('odd', 6)).toEqual([[0, 2, 4]]);
    expect(parsePdfPageRangeSpec('even', 6)).toEqual([[1, 3, 5]]);
    expect(parsePdfPageRangeSpec('every:2', 5)).toEqual([[0, 1], [2, 3], [4]]);
    expect(parsePdfPageRangeSpec('', 5, { everyNPages: 2 })).toEqual([[0, 1], [2, 3], [4]]);
    expect(parsePdfPageRangeSpec('1-2+5, 3-4', 5)).toEqual([
      [0, 1, 4],
      [2, 3],
    ]);
    expect(parsePdfPageRangeSpec('4-', 6)).toEqual([[3, 4, 5]]);

    expect(() => parsePdfPageRangeSpec('0-2', 5)).toThrow();
    expect(() => parsePdfPageRangeSpec('3-8', 5)).toThrow();
  });

  it('splits IPdfUnitData via splitPdfUnitByRanges and splits raw/encrypted PDF bytes via splitPdfBytesByRanges', async () => {
    const { univer, commandService, unit } = createHarness();

    for (let i = 0; i < 4; i++) {
      commandService.syncExecuteCommand(AddPdfPageCommand.id);
    }
    const pageOrder = unit.getPageOrder();
    expect(pageOrder.length).toBe(5);

    pageOrder.forEach((pid, idx) => {
      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        pageId: pid,
        elementType: PdfElementType.TEXT,
        element: {
          id: `txt-p${idx + 1}`,
          content: `Page ${idx + 1} Header`,
        },
      });
    });

    commandService.syncExecuteCommand(SetPdfBookmarksCommand.id, {
      unitId: unit.getUnitId(),
      bookmarks: [
        { id: 'bm-1', title: 'Intro', pageIndex: 0 },
        { id: 'bm-2', title: 'Appendix', pageIndex: 3 },
      ],
    });

    const unitSplitParts = splitPdfUnitByRanges(unit.save(), ['1-2, 4-5']);
    expect(unitSplitParts).toHaveLength(2);
    expect(unitSplitParts[0].label).toBe('1-2');
    expect(unitSplitParts[0].pageIndices).toEqual([0, 1]);
    expect(unitSplitParts[0].unit.document.pageOrder).toHaveLength(2);
    expect(unitSplitParts[0].unit.bookmarks?.map((b) => b.pageIndex)).toEqual([0]);

    expect(unitSplitParts[1].label).toBe('4-5');
    expect(unitSplitParts[1].pageIndices).toEqual([3, 4]);
    expect(unitSplitParts[1].unit.bookmarks?.map((b) => b.pageIndex)).toEqual([0]);

    // Split arbitrary multi-page PDF bytes via pdf-lib copyPages
    const srcPdf = await PDFDocument.create();
    const font = await srcPdf.embedFont(StandardFonts.Helvetica);
    for (let i = 1; i <= 6; i++) {
      const p = srcPdf.addPage([595, 842]);
      p.drawText(`External PDF Page ${i}`, { x: 50, y: 760, size: 16, font });
    }
    const rawSixPageBytes = await srcPdf.save();

    const byteSplitParts = await splitPdfBytesByRanges(rawSixPageBytes, ['1-3, 4, 5-6']);
    expect(byteSplitParts).toHaveLength(3);
    expect(byteSplitParts.map((p) => ({ label: p.label, pageCount: p.pageCount }))).toEqual([
      { label: '1-3', pageCount: 3 },
      { label: '4', pageCount: 1 },
      { label: '5-6', pageCount: 2 },
    ]);

    for (const part of byteSplitParts) {
      const loaded = await PDFDocument.load(part.bytes);
      expect(loaded.getPageCount()).toBe(part.pageCount);
    }

    // Encrypted PDF split support with password option
    const encryptedBytes = await encryptPdfBytes(rawSixPageBytes, {
      enabled: true,
      userPassword: 'split-pass',
      ownerPassword: 'owner-pass',
      keyLength: 128,
    });
    const encryptedSplit = await splitPdfBytesByRanges(encryptedBytes, ['every:2'], {
      password: 'split-pass',
    });
    expect(encryptedSplit).toHaveLength(3);
    for (const part of encryptedSplit) {
      const loaded = await PDFDocument.load(part.bytes);
      expect(loaded.getPageCount()).toBe(2);
    }

    univer.dispose();
  });

  it('updates page.cropBox ({ leftPt, topPt, widthPt, heightPt }) with Undo/Redo and applies setCropBox on exported PDF', async () => {
    const { univer, commandService, unit } = createHarness();
    const pageId = unit.getPageOrder()[0];
    const pageSize = unit.getEffectivePageSize(pageId);

    expect(
      commandService.syncExecuteCommand(SetPdfPageCropBoxCommand.id, {
        unitId: unit.getUnitId(),
        pageId,
        cropBox: {
          leftPt: 36,
          topPt: 48,
          widthPt: 420,
          heightPt: 600,
        },
      })
    ).toBe(true);

    const updatedPage: IPdfPage | undefined = unit.getPage(pageId);
    expect(updatedPage?.cropBox).toMatchObject({
      left: 36,
      top: 48,
      width: 420,
      height: 600,
      leftPt: 36,
      topPt: 48,
      widthPt: 420,
      heightPt: 600,
    });

    const exportedBytes = await exportPdfBytes(unit.save());
    const exportedDoc = await PDFDocument.load(exportedBytes);
    const cropBox = exportedDoc.getPage(0).getCropBox();
    expect(cropBox.x).toBeCloseTo(36, 1);
    expect(cropBox.y).toBeCloseTo(pageSize.height - 48 - 600, 1);
    expect(cropBox.width).toBeCloseTo(420, 1);
    expect(cropBox.height).toBeCloseTo(600, 1);

    // Undo clears cropBox; Redo restores cropBox
    expect(await commandService.executeCommand(UndoCommand.id)).toBe(true);
    expect(unit.getPage(pageId)?.cropBox).toBeUndefined();

    expect(await commandService.executeCommand(RedoCommand.id)).toBe(true);
    expect(unit.getPage(pageId)?.cropBox?.widthPt).toBe(420);

    univer.dispose();
  });

  it('builds all 8 PDF_STANDARD_STAMP_PRESETS and exports vector approval stamps via AddPdfElementCommand', async () => {
    expect(PDF_STANDARD_STAMP_PRESETS.map((p) => p.id)).toEqual([
      'approved',
      'rejected',
      'confidential',
      'draft',
      'reviewed',
      'urgent',
      'void',
      'archived',
    ]);

    const rectSvg = buildPdfApprovalStampSvg({
      preset: 'approved',
      title: '已批准',
      subtitle: 'APPROVED',
      signer: '法务部',
      dateText: '2026-12-06',
      shape: 'rect',
    });
    expect(rectSvg).toContain('<svg');
    expect(rectSvg).toContain('<rect');
    expect(rectSvg).toContain('已批准');
    expect(rectSvg).toContain('APPROVED');
    expect(rectSvg).toContain('法务部 · 2026-12-06');

    const circleSvg = buildPdfApprovalStampSvg({
      preset: 'archived',
      title: '已归档',
      signer: '档案室',
      shape: 'circle',
    });
    expect(circleSvg).toContain('<circle');
    expect(circleSvg).toContain('<polygon');
    expect(circleSvg).toContain('已归档');

    const { univer, commandService, unit } = createHarness();
    const pageId = unit.getPageOrder()[0];

    const svgStampPayload = createPdfApprovalStampSvgElement({
      preset: 'reviewed',
      signer: 'Chief Reviewer',
      dateText: '2026-12-06',
      shape: 'pill',
    });
    expect(
      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        pageId,
        elementType: PdfElementType.SVG,
        element: svgStampPayload,
      })
    ).toBe(true);

    const stampModelPayload = createPdfApprovalStampElement({
      preset: 'urgent',
      signer: 'Ops Team',
      dateText: '2026-12-06',
    });
    expect(
      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        pageId,
        elementType: PdfElementType.STAMP,
        element: stampModelPayload,
      })
    ).toBe(true);

    const pdfBytes = await exportPdfBytes(unit.save());
    const doc = await PDFDocument.load(pdfBytes);
    expect(doc.getPageCount()).toBe(1);
    expect(pdfBytes.byteLength).toBeGreaterThan(800);

    univer.dispose();
  });

  it('executes AddPdfAnnotationReplyCommand, DeletePdfAnnotationReplyCommand, and SetPdfAnnotationReviewStatusCommand with Undo/Redo', async () => {
    const { univer, commandService, unit } = createHarness();
    const pageId = unit.getPageOrder()[0];

    commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      pageId,
      elementType: PdfElementType.ANNOTATION,
      element: {
        id: 'annot-thread-1',
        annotationType: 'stickyNote',
        author: 'Alice',
        comment: 'Please verify Clause 4.2 pricing.',
      } as Partial<IPdfAnnotationElement>,
    });

    let firstReplyId = '';
    expect(
      commandService.syncExecuteCommand(AddPdfAnnotationReplyCommand.id, {
        unitId: unit.getUnitId(),
        pageId,
        elementId: 'annot-thread-1',
        reply: {
          author: 'Bob',
          content: 'Updated unit price to match contract.',
          createdAt: '2026-12-06T09:00:00Z',
        },
        onCreated: (rep: IPdfAnnotationReply) => {
          firstReplyId = rep.id;
        },
      })
    ).toBe(true);

    expect(
      commandService.syncExecuteCommand(AddPdfAnnotationReplyCommand.id, {
        unitId: unit.getUnitId(),
        pageId,
        elementId: 'annot-thread-1',
        author: 'Carol',
        content: 'Verified and approved.',
        createdAt: '2026-12-06T09:15:00Z',
      })
    ).toBe(true);

    // Transition reviewStatus: accepted -> rejected -> completed
    for (const status of ['accepted', 'rejected', 'completed'] as const) {
      expect(
        commandService.syncExecuteCommand(SetPdfAnnotationReviewStatusCommand.id, {
          unitId: unit.getUnitId(),
          pageId,
          elementId: 'annot-thread-1',
          reviewStatus: status,
        })
      ).toBe(true);
      const cur = unit.getElement(pageId, 'annot-thread-1') as IPdfAnnotationElement;
      expect(cur.reviewStatus).toBe(status);
      expect(cur.status).toBe(status);
    }

    const withTwoReplies = unit.getElement(pageId, 'annot-thread-1') as IPdfAnnotationElement;
    expect(withTwoReplies.replies).toHaveLength(2);
    expect(withTwoReplies.replies?.[0].author).toBe('Bob');
    expect(withTwoReplies.replies?.[1].author).toBe('Carol');

    // Delete first reply
    expect(
      commandService.syncExecuteCommand(DeletePdfAnnotationReplyCommand.id, {
        unitId: unit.getUnitId(),
        pageId,
        elementId: 'annot-thread-1',
        replyId: firstReplyId,
      })
    ).toBe(true);
    expect((unit.getElement(pageId, 'annot-thread-1') as IPdfAnnotationElement).replies).toHaveLength(1);

    // Undo delete -> restores 2 replies
    expect(await commandService.executeCommand(UndoCommand.id)).toBe(true);
    expect((unit.getElement(pageId, 'annot-thread-1') as IPdfAnnotationElement).replies).toHaveLength(2);

    // Undo reviewStatus ('completed' -> 'rejected')
    expect(await commandService.executeCommand(UndoCommand.id)).toBe(true);
    expect((unit.getElement(pageId, 'annot-thread-1') as IPdfAnnotationElement).reviewStatus).toBe('rejected');

    // Redo reviewStatus ('rejected' -> 'completed') and Redo delete
    expect(await commandService.executeCommand(RedoCommand.id)).toBe(true);
    expect((unit.getElement(pageId, 'annot-thread-1') as IPdfAnnotationElement).reviewStatus).toBe('completed');
    expect(await commandService.executeCommand(RedoCommand.id)).toBe(true);
    expect((unit.getElement(pageId, 'annot-thread-1') as IPdfAnnotationElement).replies).toHaveLength(1);

    const exported = await exportPdfBytes(unit.save());
    const exportedDoc = await PDFDocument.load(exported);
    expect(exportedDoc.getPage(0).node.Annots()?.size()).toBeGreaterThanOrEqual(1);

    univer.dispose();
  });

  it('converts IPdfUnitData and PDF bytes (including encrypted PDFs) into valid OpenXML .pptx archives', async () => {
    const unitData = createDefaultPdfUnitData({
      id: 'pptx-unit',
      name: 'Quarterly Business Review',
    });
    unitData.document.pageSize = { width: 720, height: 540, preset: 'CUSTOM' };
    const page1Id = unitData.document.pageOrder[0];
    unitData.document.pages[page1Id].pageSize = { width: 720, height: 540, preset: 'CUSTOM' };

    const page2Id = 'page-slide-2';
    unitData.document.pageOrder.push(page2Id);
    unitData.document.pages[page2Id] = {
      id: page2Id,
      title: 'Slide 2',
      pageSize: { width: 720, height: 540, preset: 'CUSTOM' },
    };
    unitData.editState.elementsByPage[page2Id] = {};
    unitData.editState.elementOrderByPage[page2Id] = [];

    // Native text span on Slide 1
    unitData.editState.nativeTextSpansByPage = {
      [page1Id]: [
        {
          id: 'span-s1',
          pageId: page1Id,
          pageIndex: 0,
          text: 'Executive Summary Native Span',
          left: 48,
          top: 32,
          width: 260,
          height: 24,
          fontSize: 16,
        },
      ],
    };

    // TEXT, TABLE, RECT, LINE, ELLIPSE, IMAGE on Slide 1 & Slide 2
    unitData.editState.elementsByPage[page1Id] = {
      'el-title': {
        id: 'el-title',
        type: PdfElementType.TEXT,
        name: 'Deck Title',
        content: 'Q4 Revenue Highlights',
        transform: { left: 48, top: 72, width: 420, height: 36 },
        style: { fontSize: 22, fontWeight: 'bold', color: '#2C53F1' },
      },
      'el-tbl': {
        id: 'el-tbl',
        type: PdfElementType.TABLE,
        name: 'Metrics Table',
        transform: { left: 48, top: 140, width: 520, height: 140 },
        columns: [
          { id: 'c1', header: 'Region', field: 'region', widthRatio: 2 },
          { id: 'c2', header: 'Revenue', field: 'rev', widthRatio: 2, align: 'right' },
        ],
        rows: [
          ['APAC', '$1,280,000'],
          ['EMEA', '$940,000'],
        ],
      },
      'el-img': {
        id: 'el-img',
        type: PdfElementType.IMAGE,
        name: 'Brand Logo',
        src: TINY_PNG_DATA_URL,
        transform: { left: 600, top: 36, width: 72, height: 72 },
      },
    };
    unitData.editState.elementOrderByPage[page1Id] = ['el-title', 'el-tbl', 'el-img'];

    unitData.editState.elementsByPage[page2Id] = {
      'el-rect': {
        id: 'el-rect',
        type: PdfElementType.SHAPE,
        shapeType: 'rect',
        fillColor: '#F3F5FF',
        strokeColor: '#2C53F1',
        strokeWidth: 1.5,
        transform: { left: 60, top: 80, width: 180, height: 90 },
      },
      'el-ellipse': {
        id: 'el-ellipse',
        type: PdfElementType.ELLIPSE,
        fillColor: '#ECFDF5',
        strokeColor: '#16A34A',
        strokeWidth: 1.5,
        transform: { left: 280, top: 80, width: 140, height: 90 },
      },
      'el-line': {
        id: 'el-line',
        type: PdfElementType.LINE,
        strokeColor: '#DC2626',
        strokeWidth: 2,
        endArrow: true,
        transform: { left: 60, top: 210, width: 360, height: 12 },
      },
    };
    unitData.editState.elementOrderByPage[page2Id] = ['el-rect', 'el-ellipse', 'el-line'];

    const pptxBytes = convertPdfUnitToPptxBytes(unitData);

    // PK\x03\x04 ZIP header verification
    expect(pptxBytes[0]).toBe(0x50);
    expect(pptxBytes[1]).toBe(0x4b);
    expect(pptxBytes[2]).toBe(0x03);
    expect(pptxBytes[3]).toBe(0x04);

    const zipEntries = parseStoredZipEntries(pptxBytes);
    const dec = new TextDecoder();

    expect(zipEntries.has('[Content_Types].xml')).toBe(true);
    expect(zipEntries.has('ppt/presentation.xml')).toBe(true);
    expect(zipEntries.has('ppt/slides/slide1.xml')).toBe(true);
    expect(zipEntries.has('ppt/slides/slide2.xml')).toBe(true);
    expect(zipEntries.has('ppt/media/image1.png')).toBe(true);

    const presentationXml = dec.decode(zipEntries.get('ppt/presentation.xml')!);
    expect(presentationXml).toContain(
      `<p:sldSz cx="${720 * PPTX_EMU_PER_PT}" cy="${540 * PPTX_EMU_PER_PT}"/>`
    );

    const slide1Xml = dec.decode(zipEntries.get('ppt/slides/slide1.xml')!);
    expect(slide1Xml).toContain('<p:sp>');
    expect(slide1Xml).toContain('Executive Summary Native Span');
    expect(slide1Xml).toContain('Q4 Revenue Highlights');
    expect(slide1Xml).toContain('val="2C53F1"');
    expect(slide1Xml).toContain('sz="2200"');
    expect(slide1Xml).toContain('b="1"');
    expect(slide1Xml).toContain('<a:tbl>');
    expect(slide1Xml).toContain('Region');
    expect(slide1Xml).toContain('$1,280,000');
    expect(slide1Xml).toContain('<p:pic>');

    const slide2Xml = dec.decode(zipEntries.get('ppt/slides/slide2.xml')!);
    expect(slide2Xml).toContain('prst="rect"');
    expect(slide2Xml).toContain('prst="ellipse"');
    expect(slide2Xml).toContain('prst="line"');

    // Also test convertPdfBytesToPptxBytes on encrypted PDF bytes
    const rawPdf = await PDFDocument.create();
    const helv = await rawPdf.embedFont(StandardFonts.HelveticaBold);
    const p = rawPdf.addPage([612, 792]);
    p.drawText('Board Deck Confidential Slide', { x: 72, y: 700, size: 18, font: helv });
    const rawPdfBytes = await rawPdf.save();
    const encPdfBytes = await encryptPdfBytes(rawPdfBytes, {
      enabled: true,
      userPassword: 'deck-open-password',
      ownerPassword: 'deck-owner-password',
    });

    const convertedFromEncrypted = await convertPdfBytesToPptxBytes(encPdfBytes, {
      password: 'deck-open-password',
    });
    const encZip = parseStoredZipEntries(convertedFromEncrypted);
    const encSlide1 = dec.decode(encZip.get('ppt/slides/slide1.xml')!);
    expect(encSlide1).toContain('Board Deck Confidential Slide');
  });
});
