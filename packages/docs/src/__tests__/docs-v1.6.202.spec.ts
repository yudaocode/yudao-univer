import { inflateRawSync as nodeInflateRawSync } from 'node:zlib';
import { BooleanNumber, LocaleType, NumberUnitType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it, vi } from 'vitest';
import '../facade';
import {
  auditContractRisksOffline,
  buildStructuredDocData,
  DocIoTargetError,
  draftContractClauseByPrompt,
  evaluateSafeDocExpression,
  exportDocToPdfBytes,
  exportDocxBytes,
  IDocIoService,
  inspectDocxExportCapabilities,
  parseDocxBytesWithReport,
  readDocTemplateMetadataFromSnapshot,
  RecordDocRevisionCommand,
  ResolveDocRevisionCommand,
  UniverDocsExtPlugin,
} from '../index';

function extractStoreZipEntriesForTest(zipBytes: Uint8Array): Map<string, string> {
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  const decoder = new TextDecoder();
  let eocd = -1;
  for (let i = zipBytes.length - 22; i >= 0; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  const count = view.getUint16(eocd + 10, true);
  let cd = view.getUint32(eocd + 16, true);
  const map = new Map<string, string>();
  for (let idx = 0; idx < count; idx++) {
    const method = view.getUint16(cd + 10, true);
    const compSize = view.getUint32(cd + 20, true);
    const nameLen = view.getUint16(cd + 28, true);
    const extraLen = view.getUint16(cd + 30, true);
    const commentLen = view.getUint16(cd + 32, true);
    const lhOffset = view.getUint32(cd + 42, true);
    const name = decoder.decode(zipBytes.subarray(cd + 46, cd + 46 + nameLen));
    const localNameLen = view.getUint16(lhOffset + 26, true);
    const localExtraLen = view.getUint16(lhOffset + 28, true);
    const dataStart = lhOffset + 30 + localNameLen + localExtraLen;
    const slice = zipBytes.subarray(dataStart, dataStart + compSize);
    const raw = method === 8 ? new Uint8Array(nodeInflateRawSync(slice)) : slice;
    map.set(name, decoder.decode(raw));
    cd += 46 + nameLen + extraLen + commentLen;
  }
  return map;
}

describe('@yudaocode/univer-docs v1.6.202 enhancements', () => {
  it('1) supports Contract Track Changes (insert/delete styling, accept/reject offset updates, and genuine OOXML <w:ins>/<w:del> .docx round-trip)', async () => {
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);

    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-track',
        title: '采购合同修订稿',
        paragraphs: [{ segments: ['甲方应在五日内支付首付款。'] }],
      })
    );

    expect(doc.setTrackChanges(true, '张律师')).toBe(true);
    expect(doc.getTemplateMetadata().trackChangesEnabled).toBe(true);
    expect(doc.getTemplateMetadata().trackAuthor).toBe('张律师');

    // Mark '五日内' (index 4..7) as tracked deletion (keeps inline red strikethrough)
    expect(doc.markTrackedDeletion(4, 7)).toBe(true);
    // Insert '十个工作日内' right after '五日内' at index 7 (green underline)
    expect(doc.insertTrackedText('十个工作日内', 7)).toBe(true);

    const revs = doc.getRevisions();
    expect(revs.length).toBe(2);
    expect(revs[0]).toMatchObject({
      type: 'delete',
      author: '张律师',
      text: '五日内',
      startIndex: 4,
      endIndex: 7,
      status: 'pending',
    });
    expect(revs[1]).toMatchObject({
      type: 'insert',
      author: '张律师',
      text: '十个工作日内',
      startIndex: 7,
      endIndex: 13,
      status: 'pending',
    });

    const liveRuns = doc.save().body?.textRuns ?? [];
    expect(
      liveRuns.some((r) => r.ts?.cl?.rgb === '#dc2626' && r.ts?.st?.s === 1 && r.ts?.bg?.rgb === '#ffe4e6')
    ).toBe(true);
    expect(
      liveRuns.some((r) => r.ts?.cl?.rgb === '#15803d' && r.ts?.ul?.s === 1 && r.ts?.bg?.rgb === '#dcfce7')
    ).toBe(true);

    // Export to .docx and verify real <w:del><w:delText> & <w:ins> XML + full round-trip
    const docxBytes = await doc.exportDocx(undefined, { target: 'browser' });
    const zipEntries = extractStoreZipEntriesForTest(docxBytes);
    const documentXml = zipEntries.get('word/document.xml') || '';
    expect(documentXml).toContain('<w:del ');
    expect(documentXml).toContain('w:author="张律师"');
    expect(documentXml).toContain('<w:delText xml:space="preserve">五日内</w:delText>');
    expect(documentXml).toContain('<w:ins ');
    expect(documentXml).toContain('<w:t xml:space="preserve">十个工作日内</w:t>');

    const reimported = await parseDocxBytesWithReport(docxBytes, 'Reimported Track Changes');
    expect(reimported.warnings.some((w) => w.code === 'UNSUPPORTED_COMMENT_TRACK')).toBe(false);
    const reimportedMeta = readDocTemplateMetadataFromSnapshot(reimported.documentData);
    expect(reimportedMeta.revisions?.length).toBe(2);
    expect(reimportedMeta.revisions?.find((r) => r.type === 'delete')?.text).toBe('五日内');
    expect(reimportedMeta.revisions?.find((r) => r.type === 'insert')?.text).toBe('十个工作日内');

    // Accept the deletion -> physically removes '五日内' and shifts subsequent '十个工作日内' startIndex from 7 -> 4!
    expect(doc.acceptRevision(revs[0].id)).toBe(true);
    expect(doc.save().body?.dataStream).toBe('甲方应在十个工作日内支付首付款。\r\n');
    const afterAcceptDel = doc.getRevisions();
    expect(afterAcceptDel[0].status).toBe('accepted');
    expect(afterAcceptDel[1].startIndex).toBe(4);
    expect(afterAcceptDel[1].endIndex).toBe(10);

    // Accept the insertion -> keeps '十个工作日内', clears green highlight styling, marks 'accepted'
    expect(doc.acceptRevision(revs[1].id)).toBe(true);
    expect(doc.getRevisions().every((r) => r.status === 'accepted')).toBe(true);
    expect(
      (doc.save().body?.textRuns ?? []).some((r) => r.ts?.cl?.rgb === '#15803d')
    ).toBe(false);

    // Test reject of insert (removes inserted span) and reject of delete (restores normal styling)
    const cmdSrv = univer.__getInjector().get(
      (await import('@univerjs/core')).ICommandService
    );
    expect(
      cmdSrv.syncExecuteCommand(RecordDocRevisionCommand.id, {
        unitId: doc.getId(),
        type: 'insert',
        text: '【临时补充】',
        index: 0,
        author: '李法务',
      })
    ).toBe(true);
    expect(doc.save().body?.dataStream.startsWith('【临时补充】甲方')).toBe(true);
    const tempInsRev = doc.getRevisions().find((r) => r.text === '【临时补充】')!;
    expect(doc.rejectRevision(tempInsRev.id)).toBe(true);
    expect(doc.save().body?.dataStream.startsWith('甲方应在十个工作日内')).toBe(true);
    expect(doc.getRevisions().find((r) => r.id === tempInsRev.id)?.status).toBe('rejected');

    // Mark '首付款' as deleted, then reject all -> text stays and red strikethrough is cleared
    const idxPay = doc.save().body!.dataStream.indexOf('首付款');
    expect(doc.markTrackedDeletion(idxPay, idxPay + 3, '李法务')).toBe(true);
    expect(
      cmdSrv.syncExecuteCommand(ResolveDocRevisionCommand.id, {
        unitId: doc.getId(),
        action: 'reject',
        all: true,
      })
    ).toBe(true);
    expect(doc.save().body?.dataStream).toContain('首付款');
    expect(
      (doc.save().body?.textRuns ?? []).some((r) => r.ts?.cl?.rgb === '#dc2626')
    ).toBe(false);

    univer.dispose();
  });

  it('2) supports live reactive SDT computedExpr cascading (=price * qty -> =CNMONEY) and bidirectional visibleIf hide + restore toggling', () => {
    expect(evaluateSafeDocExpression('=ROUND(SUM(100, 200.5) * 0.13, 2)', {})).toBe('39.07');
    expect(evaluateSafeDocExpression('=CNMONEY(price * qty)', { price: '1250', qty: '4' })).toBe('伍仟元整');

    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);

    // Place `totalCn` (=CNMONEY(totalAmount)) BEFORE `totalAmount` (=price * qty) to verify topological multi-pass convergence!
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-reactive',
        title: '智能联动合同',
        paragraphs: [
          {
            segments: [
              '大写总价：',
              {
                sdt: {
                  id: 'sdt-total-cn',
                  kind: 'text',
                  alias: '大写金额',
                  tag: 'totalCn',
                  lock: 'contentLocked',
                  computedExpr: '=CNMONEY(totalAmount)',
                },
                value: '',
              },
              '；单价：',
              {
                sdt: { id: 'sdt-price', kind: 'number', alias: '单价', tag: 'price', lock: 'sdtLocked' },
                value: '1000',
              },
              '；数量：',
              {
                sdt: { id: 'sdt-qty', kind: 'number', alias: '数量', tag: 'qty', lock: 'sdtLocked' },
                value: '2',
              },
              '；含税小计：',
              {
                sdt: {
                  id: 'sdt-total',
                  kind: 'number',
                  alias: '总价',
                  tag: 'totalAmount',
                  lock: 'contentLocked',
                  computedExpr: '=price * qty',
                },
                value: '2000',
              },
              '；税额：',
              {
                sdt: {
                  id: 'sdt-tax',
                  kind: 'number',
                  alias: '税额',
                  tag: 'taxAmount',
                  lock: 'contentLocked',
                  computedExpr: '=ROUND(totalAmount * 0.13, 2)',
                },
                value: '260',
              },
            ],
          },
          {
            segments: [
              '结算方式：',
              {
                sdt: {
                  id: 'sdt-pay-mode',
                  kind: 'dropDownList',
                  alias: '结算方式',
                  tag: 'paymentMode',
                  lock: 'sdtLocked',
                  listItems: [
                    { displayText: '分期付款', value: '分期付款' },
                    { displayText: '一次性付清', value: '一次性付清' },
                  ],
                },
                value: '分期付款',
              },
              ' ',
              {
                sdt: {
                  id: 'sdt-stage-clause',
                  kind: 'text',
                  alias: '分期细则',
                  tag: 'stageClause',
                  lock: 'sdtLocked',
                  visibleIf: "paymentMode=='分期付款'",
                },
                value: '【首付30%，终验合格付70%】',
              },
            ],
          },
          {
            segments: ['补充保函条款：采用分期付款时买方应提供银行履约保函。'],
          },
        ],
      }),
      {
        visibilityClauses: [
          {
            id: 'clause-guarantee',
            visibleIf: "paymentMode=='分期付款'",
            cachedTemplateText: '补充保函条款：采用分期付款时买方应提供银行履约保函。',
          },
        ],
      }
    );

    // 1. Update `price` to 2500 and `qty` to 4 -> cascades `totalAmount = 10000`, `taxAmount = 1300`, `totalCn = 壹万元整`!
    expect(doc.updateSdtValue('sdt-price', '2500')).toBe(true);
    expect(doc.updateSdtValue('sdt-qty', '4')).toBe(true);
    const vals1 = doc.getFormValues();
    expect(vals1.totalAmount).toBe('10000');
    expect(vals1.taxAmount).toBe('1300');
    expect(vals1.totalCn).toBe('壹万元整');

    // 2. Switch `paymentMode` from '分期付款' -> '一次性付清': both SDT clause and paragraph clause hide!
    expect(doc.updateSdtValue('sdt-pay-mode', '一次性付清')).toBe(true);
    expect(doc.getSdtControls().some((c) => c.id === 'sdt-stage-clause')).toBe(false);
    expect(doc.save().body?.dataStream).not.toContain('【首付30%，终验合格付70%】');
    expect(doc.save().body?.dataStream).not.toContain('补充保函条款：采用分期付款时买方应提供银行履约保函。');

    // 3. Switch `paymentMode` back to '分期付款': both hidden clauses are restored back into the document!
    expect(doc.updateSdtValue('sdt-pay-mode', '分期付款')).toBe(true);
    expect(doc.getSdtControls().some((c) => c.id === 'sdt-stage-clause')).toBe(true);
    expect(doc.save().body?.dataStream).toContain('【首付30%，终验合格付70%】');
    expect(doc.save().body?.dataStream).toContain('补充保函条款：采用分期付款时买方应提供银行履约保函。');

    univer.dispose();
  });

  it('3) eliminates the 3 browser .docx fidelity gaps: round-trips footnotes/endnotes, <w:cols> multi-column, and default/first/even headers & footers with 0 warnings', async () => {
    const doc = buildStructuredDocData({
      id: 'doc-full-docx',
      title: '全保真多节公文',
      paragraphs: [
        {
          segments: [
            '第一条 核心定义条款',
            { noteRef: { noteId: 'footnote_1', noteType: 'footnote', label: '[1]' } },
            '，以及保密附录说明',
            { noteRef: { noteId: 'endnote_1', noteType: 'endnote', label: '[e1]' } },
            '。',
          ],
        },
      ],
    });

    // 1. Footnote + Endnote
    doc.notes = {
      footnote_1: {
        noteId: 'footnote_1',
        type: 'footnote',
        body: buildStructuredDocData({
          title: 'fn1',
          paragraphs: [{ segments: ['脚注解释：核心定义依据《民法典》合同编。'] }],
        }).body!,
      },
      endnote_1: {
        noteId: 'endnote_1',
        type: 'endnote',
        body: buildStructuredDocData({
          title: 'en1',
          paragraphs: [{ segments: ['尾注说明：保密等级为绝密三级。'] }],
        }).body!,
      },
    };

    // 2. Multi-column section (`columnGroups`)
    doc.body!.columnGroups = [
      {
        columnGroupId: 'cg-2cols',
        startIndex: 0,
        endIndex: doc.body!.dataStream.length - 1,
        columns: [
          { columnId: 'c1', widthRatio: 0.5 },
          { columnId: 'c2', widthRatio: 0.5 },
        ],
        gap: { v: 36, u: NumberUnitType.POINT },
      },
    ];

    // 3. Default / First / Even Headers & Footers
    const mkBody = (txt: string) =>
      buildStructuredDocData({ title: txt, paragraphs: [{ segments: [txt] }] }).body!;

    doc.headers = {
      defaultHeader: { headerId: 'defaultHeader', body: mkBody('奇数页标准页眉') },
      firstPageHeader: { headerId: 'firstPageHeader', body: mkBody('首页专用页眉') },
      evenPageHeader: { headerId: 'evenPageHeader', body: mkBody('偶数页对称页眉') },
    };
    doc.footers = {
      defaultFooter: { footerId: 'defaultFooter', body: mkBody('奇数页标准页脚') },
      firstPageFooter: { footerId: 'firstPageFooter', body: mkBody('首页专用页脚') },
      evenPageFooter: { footerId: 'evenPageFooter', body: mkBody('偶数页对称页脚') },
    };
    doc.documentStyle.defaultHeaderId = 'defaultHeader';
    doc.documentStyle.firstPageHeaderId = 'firstPageHeader';
    doc.documentStyle.evenPageHeaderId = 'evenPageHeader';
    doc.documentStyle.defaultFooterId = 'defaultFooter';
    doc.documentStyle.firstPageFooterId = 'firstPageFooter';
    doc.documentStyle.evenPageFooterId = 'evenPageFooter';
    doc.documentStyle.useFirstPageHeaderFooter = BooleanNumber.TRUE;
    doc.documentStyle.evenAndOddHeaders = BooleanNumber.TRUE;

    const cap = inspectDocxExportCapabilities(doc);
    expect(cap.notesCount).toBe(2);
    expect(cap.headerCount).toBe(3);
    expect(cap.footerCount).toBe(3);
    expect(cap.warnings).toEqual([]);

    const docxBytes = exportDocxBytes(doc);
    const zipEntries = extractStoreZipEntriesForTest(docxBytes);
    expect(zipEntries.get('word/footnotes.xml')).toContain('脚注解释：核心定义依据《民法典》合同编。');
    expect(zipEntries.get('word/endnotes.xml')).toContain('尾注说明：保密等级为绝密三级。');
    expect(zipEntries.get('word/settings.xml')).toContain('<w:evenAndOddHeaders/>');
    expect(zipEntries.get('word/document.xml')).toContain('<w:cols w:num="2" w:space="720"/>');
    expect(zipEntries.get('word/document.xml')).toContain('<w:titlePg/>');
    expect(zipEntries.has('word/header1.xml')).toBe(true);
    expect(zipEntries.has('word/header2.xml')).toBe(true);
    expect(zipEntries.has('word/header3.xml')).toBe(true);
    expect(zipEntries.has('word/footer1.xml')).toBe(true);
    expect(zipEntries.has('word/footer2.xml')).toBe(true);
    expect(zipEntries.has('word/footer3.xml')).toBe(true);

    const report = await parseDocxBytesWithReport(docxBytes, 'Round-tripped Full Fidelity');
    expect(report.warnings).toEqual([]);
    const imported = report.documentData;
    expect(Object.keys(imported.notes ?? {}).length).toBe(2);
    expect(imported.notes?.footnote_1?.body.dataStream).toContain('脚注解释');
    expect(imported.notes?.endnote_1?.body.dataStream).toContain('尾注说明');
    expect(imported.body?.columnGroups?.length).toBe(1);
    expect(imported.body?.columnGroups?.[0]?.columns?.length).toBe(2);
    expect(Object.keys(imported.headers ?? {}).length).toBe(3);
    expect(Object.keys(imported.footers ?? {}).length).toBe(3);
    expect(imported.headers?.firstPageHeader?.body.dataStream).toContain('首页专用页眉');
    expect(imported.headers?.evenPageHeader?.body.dataStream).toContain('偶数页对称页眉');
    expect(imported.footers?.evenPageFooter?.body.dataStream).toContain('偶数页对称页脚');
    expect(imported.documentStyle.useFirstPageHeaderFooter).toBe(BooleanNumber.TRUE);
    expect(imported.documentStyle.evenAndOddHeaders).toBe(BooleanNumber.TRUE);
  });

  it('4) compiles pure-TS multi-page %PDF-1.4 bytes with red header & sliced [i/N, (i+1)/N] straddle seal and wires DocIoService format: "pdf"', async () => {
    const multiPageDoc = buildStructuredDocData({
      id: 'doc-pdf',
      title: '跨页骑缝章采购主合同',
      blocks: [
        {
          segments: [
            { text: '一、设备供货总则', style: { fs: 16, bl: 1 } },
          ],
        },
        {
          segments: [
            '甲方采购方：',
            {
              sdt: {
                id: 'sdt-risk',
                kind: 'text',
                alias: '责任条款',
                tag: 'riskNote',
                lock: 'sdtLocked',
                highlightRules: [{ keyword: '无限连带', level: 'danger' }],
              },
              value: '乙方承担无限连带保证',
            },
          ],
        },
        {
          kind: 'table',
          tableId: 'tbl-pdf',
          repeatHeaderRow: true,
          rows: [
            ['序号', '设备名称', '含税金额'],
            ['1', '国产信创服务器集群', '¥580,000'],
          ],
        },
        {
          segments: [{ pageBreak: true }, '第二页：双方签字盖章确认页（骑缝章右半切片）。'],
        },
      ],
    });

    const pdfBytes = exportDocToPdfBytes(multiPageDoc, {
      redHeaderText: '芋道集团红头正式文件',
      straddleSealText: '芋道科技合同章',
      watermarkText: '内部机密',
      showLineNumbers: true,
    });

    const pdfText = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfText.startsWith('%PDF-1.4\n')).toBe(true);
    expect(pdfText.trimEnd().endsWith('%%EOF')).toBe(true);
    expect(pdfText).toContain('/Type /Pages /Count 2');
    expect(pdfText).toContain('/BaseFont /Helvetica');
    expect(pdfText).toContain('/BaseFont /STSong-Light');
    expect(pdfText).toContain('/Encoding /UniGB-UTF16-H');
    expect(pdfText).toContain('<FEFF');
    expect(pdfText).toContain('% StraddleSeal slice [0/2, 1/2]');
    expect(pdfText).toContain('% StraddleSeal slice [1/2, 2/2]');
    expect(pdfText).toContain('re W n');

    // Verify DocIoService & Facade PDF export (`browser` vs `server`)
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const fDoc = univerAPI.createEnterpriseDoc(multiPageDoc);

    expect(fDoc.getIoCapabilities().browser.exportPdf).toBe(true);
    const ioService = univer.__getInjector().get(IDocIoService);
    const ioPdf = await ioService.exportDoc({
      unitId: fDoc.getId(),
      snapshot: fDoc.save(),
      format: 'pdf',
      pdfOptions: { straddleSealText: '芋道专用章' },
      target: 'browser',
    });
    expect(new TextDecoder('latin1').decode(ioPdf.subarray(0, 8))).toBe('%PDF-1.4');

    await expect(
      fDoc.exportPdf({ straddleSealText: '芋道专用章' }, { target: 'server' })
    ).rejects.toThrow(DocIoTargetError);

    const serverPdfMock = vi.fn(async () => new TextEncoder().encode('%PDF-1.4-SERVER'));
    univerAPI.setDocIoAdapter({
      name: 'server-pdf-engine',
      exportDoc: serverPdfMock,
    });
    const srvBytes = await fDoc.exportPdf({ straddleSealText: '芋道专用章' }, { target: 'server' });
    expect(serverPdfMock).toHaveBeenCalledTimes(1);
    expect(new TextDecoder().decode(srvBytes)).toBe('%PDF-1.4-SERVER');

    univer.dispose();
  });

  it('5) audits legal contract risks offline (unilateral termination, unlimited liability, missing jurisdiction, penalty > 30%, blank required SDTs) and supports IDocAiCopilotAdapter', async () => {
    const riskySnapshot = buildStructuredDocData({
      id: 'doc-ai-audit',
      title: '软件采购服务协议',
      paragraphs: [
        {
          segments: [
            '第一条 合同主体：甲方名称为 ',
            {
              sdt: {
                id: 'sdt-req-party',
                kind: 'text',
                alias: '甲方全称',
                tag: 'partyAName',
                required: true,
                lock: 'sdtLocked',
              },
              value: '',
            },
          ],
        },
        {
          segments: ['第二条 解除权：甲方有权随时单方解除本合同，且无需承担任何补偿责任。'],
        },
        {
          segments: ['第三条 赔偿与违约金：如乙方逾期交付，应支付合同总额 45% 的违约金，并承担无限连带赔偿责任。'],
        },
      ],
    });

    const offlineFindings = auditContractRisksOffline(riskySnapshot);
    const categories = offlineFindings.map((f) => f.category);
    expect(categories).toContain('unilateral_termination');
    expect(categories).toContain('unlimited_liability');
    expect(categories).toContain('excessive_penalty');
    expect(categories).toContain('missing_jurisdiction');
    expect(categories).toContain('blank_required_sdt');
    expect(offlineFindings.some((f) => f.severity === 'high')).toBe(true);

    const draftedConf = draftContractClauseByPrompt('起草保密义务条款');
    expect(draftedConf).toContain('保密义务');
    const draftedDisp = draftContractClauseByPrompt('补充争议管辖与诉讼条款');
    expect(draftedDisp).toContain('人民法院');

    // Verify Facade methods & custom IDocAiCopilotAdapter override
    const univer = new Univer({ locale: LocaleType.ZH_CN });
    univer.registerPlugin(UniverRenderEnginePlugin);
    univer.registerPlugin(UniverDocsPlugin);
    univer.registerPlugin(UniverDocsExtPlugin);
    const univerAPI = FUniver.newAPI(univer);
    const doc = univerAPI.createEnterpriseDoc(riskySnapshot);

    const facadeOffline = await doc.auditContractRisks();
    expect(facadeOffline.length).toBe(5);
    expect(await doc.draftClauseByAi('知识产权归属')).toContain('知识产权');

    const customAudit = vi.fn(async (_text, ctx) => [
      ...ctx.defaultAudit().slice(0, 1),
      {
        severity: 'low' as const,
        clauseTitle: 'AI 定制建议',
        excerpt: '付款账期审查',
        suggestion: '建议补充增值税专票开具时间节点',
      },
    ]);
    const customDraft = vi.fn(async (prompt: string) => `【企业大模型生成】关于${prompt}的专属条款`);
    univerAPI.setDocAiCopilotAdapter({
      name: 'enterprise-llm-copilot',
      auditContract: customAudit,
      draftClause: customDraft,
    });

    const hookedFindings = await univerAPI.auditContractRisks();
    expect(customAudit).toHaveBeenCalledTimes(1);
    expect(hookedFindings.some((f) => f.clauseTitle === 'AI 定制建议')).toBe(true);
    expect(await univerAPI.draftClauseByAi('数据合规')).toBe('【企业大模型生成】关于数据合规的专属条款');

    univer.dispose();
  });
});
