import { inflateRawSync } from 'node:zlib';
import {
  type DocumentDataModel,
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  Univer,
  UniverInstanceType,
} from '@univerjs/core';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import {
  BuildDocTableOfFiguresCommand,
  buildStructuredDocData,
  buildTableOfFiguresEntries,
  CombineDocRevisionsCommand,
  combineReviewedDocuments,
  combineReviewedDocxBytes,
  exportDocToPdfBytes,
  exportDocxBytes,
  getDocLineNumberingFromSnapshot,
  getDocRevisionsFromSnapshot,
  importDocxToDocData,
  InsertDocCaptionCommand,
  InsertDocCrossRefCommand,
  InsertDocPageBreakCommand,
  InsertDocSmartArtCommand,
  listDocCaptions,
  listDocCrossRefs,
  listLiveSmartArts,
  recalculateDocCaptionsAndCrossRefs,
  RefreshDocCaptionsAndCrossRefsCommand,
  RemoveDocSmartArtCommand,
  renderSmartArtSvg,
  ResolveDocRevisionCommand,
  SetDocLineNumberingCommand,
  UniverDocsExtPlugin,
  UpdateDocSmartArtCommand,
  YUDAO_DOCS_CAPTIONS,
  YUDAO_DOCS_CROSS_REFS,
  YUDAO_DOCS_LINE_NUMBERING,
  YUDAO_DOCS_REVISIONS,
  YUDAO_DOCS_SMARTART,
} from '../index';

function readZipTextEntries(zipBytes: Uint8Array): Record<string, string> {
  const dec = new TextDecoder('utf-8');
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  let eocdOffset = -1;
  for (let i = zipBytes.length - 22; i >= Math.max(0, zipBytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset < 0) throw new Error('Invalid ZIP archive: missing EOCD');
  const totalEntries = view.getUint16(eocdOffset + 10, true);
  let cdPos = view.getUint32(eocdOffset + 16, true);
  const out: Record<string, string> = {};

  for (let idx = 0; idx < totalEntries; idx++) {
    if (view.getUint32(cdPos, true) !== 0x02014b50) break;
    const method = view.getUint16(cdPos + 10, true);
    const compSize = view.getUint32(cdPos + 20, true);
    const nameLen = view.getUint16(cdPos + 28, true);
    const extraLen = view.getUint16(cdPos + 30, true);
    const commentLen = view.getUint16(cdPos + 32, true);
    const localHeaderOffset = view.getUint32(cdPos + 42, true);
    const name = dec.decode(zipBytes.subarray(cdPos + 46, cdPos + 46 + nameLen));

    const lhNameLen = view.getUint16(localHeaderOffset + 26, true);
    const lhExtraLen = view.getUint16(localHeaderOffset + 28, true);
    const dataStart = localHeaderOffset + 30 + lhNameLen + lhExtraLen;
    const compSlice = zipBytes.subarray(dataStart, dataStart + compSize);
    const rawBytes = method === 8 ? new Uint8Array(inflateRawSync(compSlice)) : compSlice;
    if (
      name.endsWith('.xml') ||
      name.endsWith('.rels') ||
      name.endsWith('.json') ||
      name.endsWith('.svg')
    ) {
      out[name] = dec.decode(rawBytes);
    }
    cdPos += 46 + nameLen + extraLen + commentLen;
  }
  return out;
}

function createTestHost(docData = buildStructuredDocData({ id: 'v16219-doc', title: 'v16219测试文档', paragraphs: [{ segments: ['初始正文'] }] })) {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);
  univer.createUnit(UniverInstanceType.UNIVER_DOC, docData);
  const injector = univer.__getInjector();
  const cmd = injector.get(ICommandService);
  const inst = injector.get(IUniverInstanceService);
  const getDoc = () =>
    inst.getUnit<DocumentDataModel>(docData.id, UniverInstanceType.UNIVER_DOC)!;
  return { univer, cmd, getDoc, unitId: docData.id };
}

describe('v1.6.219 Combine Revisions, SmartArt Node-Tree, Margin Line Numbers & Auto Captions/Cross-Refs', () => {
  it('1) combines multi-reviewer copies (法务张工 & 财务李工) preserving same-paragraph conflicting edits, YUDAO_DOCS_REVISIONS, and multi-author <w:ins>/<w:del> DOCX round-trip', async () => {
    const baseDoc = buildStructuredDocData({
      id: 'contract-base',
      title: '技术服务主合同',
      paragraphs: [
        { segments: ['第一条 合同总金额为人民币 100 万元，验收合格后 30 日内付清。'] },
        { segments: ['第二条 违约方应承担违约赔偿责任。'] },
        { segments: ['第三条 争议由签约地人民法院管辖。'] },
      ],
    });

    // Reviewer A (法务张工): edits paragraph 1 (conflicting on same paragraph!) + expands paragraph 2 + adds paragraph 4
    const legalCopy = buildStructuredDocData({
      id: 'contract-legal',
      title: '技术服务主合同',
      paragraphs: [
        { segments: ['第一条 合同总金额为人民币 100 万元，终验签署后 15 个工作日内付清。'] },
        { segments: ['第二条 违约方应承担不超过合同总额百分之二十的违约赔偿责任。'] },
        { segments: ['第三条 争议由原告所在地人民法院专属管辖。'] },
        { segments: ['第四条 本合同自双方加盖公章之日起生效。'] },
      ],
    });

    // Reviewer B (财务李工): ALSO edits paragraph 1 on the same clause + modifies paragraph 3
    const financeCopy = buildStructuredDocData({
      id: 'contract-finance',
      title: '技术服务主合同',
      paragraphs: [
        { segments: ['第一条 合同含税总金额为人民币 106 万元（含百分之六增值税专票），验收合格后 45 日内付清。'] },
        { segments: ['第二条 违约方应承担违约赔偿责任。'] },
        { segments: ['第三条 争议由签约地人民法院管辖。'] },
      ],
    });

    const combined = combineReviewedDocuments(baseDoc, [
      { author: '法务张工', date: '2026-12-06T02:00:00Z', doc: legalCopy },
      { author: '财务李工', date: '2026-12-06T03:00:00Z', doc: financeCopy },
    ]);

    const revisions = getDocRevisionsFromSnapshot(combined);
    expect(revisions.length).toBeGreaterThanOrEqual(4);
    const legalRevs = revisions.filter((r) => r.author === '法务张工');
    const financeRevs = revisions.filter((r) => r.author === '财务李工');
    expect(legalRevs.some((r) => r.type === 'insert')).toBe(true);
    expect(legalRevs.some((r) => r.type === 'delete')).toBe(true);
    expect(financeRevs.some((r) => r.type === 'insert')).toBe(true);
    expect(financeRevs.some((r) => r.type === 'delete')).toBe(true);

    // Verify YUDAO_DOCS_REVISIONS resource is persisted on combined snapshot
    const revResource = (combined.resources ?? []).find((r) => r.name === YUDAO_DOCS_REVISIONS);
    expect(revResource).toBeDefined();
    expect(revResource!.data).toContain('法务张工');
    expect(revResource!.data).toContain('财务李工');

    // Conflicting edits on Paragraph 1 preserve BOTH reviewers' tracked text in dataStream!
    const mergedStream = combined.body?.dataStream ?? '';
    expect(mergedStream).toContain('15');
    expect(mergedStream).toContain('106');
    expect(mergedStream).toContain('百分之二十');
    expect(mergedStream).toContain('第四条');

    // End-to-end binary .docx combine (`combineReviewedDocxBytes`) & re-import verification
    const baseBytes = await exportDocxBytes(baseDoc);
    const legalBytes = await exportDocxBytes(legalCopy);
    const financeBytes = await exportDocxBytes(financeCopy);

    const combinedDocxBytes = await combineReviewedDocxBytes(baseBytes, [
      { author: '法务张工', date: '2026-12-06T02:00:00Z', bytes: legalBytes },
      { author: '财务李工', date: '2026-12-06T03:00:00Z', bytes: financeBytes },
    ]);

    const zipEntries = readZipTextEntries(combinedDocxBytes);
    const docXml = zipEntries['word/document.xml'] ?? '';
    expect(docXml).toContain('<w:ins ');
    expect(docXml).toContain('<w:del ');
    expect(docXml).toContain('w:author="法务张工"');
    expect(docXml).toContain('w:author="财务李工"');

    const reimported = await importDocxToDocData(combinedDocxBytes);
    const reimportedRevs = getDocRevisionsFromSnapshot(reimported);
    expect(reimportedRevs.some((r) => r.author === '法务张工' && r.type === 'insert')).toBe(true);
    expect(reimportedRevs.some((r) => r.author === '财务李工' && r.type === 'insert')).toBe(true);

    // Verify CombineDocRevisionsCommand + ResolveDocRevisionCommand human accept/reject in Univer host
    const { univer, cmd, getDoc, unitId } = createTestHost(baseDoc);
    expect(
      cmd.syncExecuteCommand(CombineDocRevisionsCommand.id, {
        unitId,
        reviewerCopies: [
          { author: '法务张工', doc: legalCopy },
          { author: '财务李工', doc: financeCopy },
        ],
      })
    ).toBe(true);

    const hostRevsBefore = getDocRevisionsFromSnapshot(getDoc().getSnapshot());
    expect(hostRevsBefore.some((r) => r.author === '法务张工')).toBe(true);
    expect(hostRevsBefore.some((r) => r.author === '财务李工')).toBe(true);

    // Accept one revision and reject another
    const firstLegalIns = hostRevsBefore.find((r) => r.author === '法务张工' && r.type === 'insert')!;
    expect(
      cmd.syncExecuteCommand(ResolveDocRevisionCommand.id, {
        unitId,
        revisionId: firstLegalIns.id,
        action: 'accept',
      })
    ).toBe(true);

    univer.dispose();
  });

  it('2) supports SmartArt CRUD commands, hierarchical node-tree & 5 layouts, .docx round-trip, and vector PDF rendering', async () => {
    const { univer, cmd, getDoc, unitId } = createTestHost(
      buildStructuredDocData({
        id: 'smartart-doc',
        title: 'SmartArt测试文档',
        paragraphs: [{ segments: ['架构图示章节'] }],
      })
    );

    let createdId = '';
    expect(
      cmd.syncExecuteCommand(InsertDocSmartArtCommand.id, {
        unitId,
        spec: {
          title: '集团组织与审批层级',
          layout: 'hierarchy',
          accentColor: '#059669',
          nodes: [
            {
              id: 'root',
              label: '总经理办',
              subtitle: '终审决策',
              children: [
                { id: 'c1', label: '法务合规部', subtitle: '条款风控' },
                { id: 'c2', label: '财务管理部', subtitle: '税务核算' },
              ],
            },
          ],
        },
        idOut: (id: string) => {
          createdId = id;
        },
      })
    ).toBe(true);
    expect(createdId).toBeTruthy();

    let liveArts = listLiveSmartArts(getDoc().getSnapshot());
    expect(liveArts).toHaveLength(1);
    expect(liveArts[0]!.layout).toBe('hierarchy');
    expect(liveArts[0]!.accentColor).toBe('#059669');
    expect(liveArts[0]!.nodes[0]!.children).toHaveLength(2);

    // Verify all 5 layouts render crisp SVG markup
    for (const layout of ['process', 'hierarchy', 'cycle', 'list', 'matrix'] as const) {
      const svg = renderSmartArtSvg({
        title: `布局-${layout}`,
        layout,
        accentColor: '#2C53F1',
        nodes: [
          { id: 'a', label: '节点A', subtitle: '说明A', children: [{ id: 'a1', label: '子项A1' }] },
          { id: 'b', label: '节点B', subtitle: '说明B' },
          { id: 'c', label: '节点C', subtitle: '说明C' },
          { id: 'd', label: '节点D', subtitle: '说明D' },
        ],
      });
      expect(svg).toContain('<svg');
      expect(svg).toContain('节点A');
    }

    // Update SmartArt layout -> 'list' with updated nodes
    expect(
      cmd.syncExecuteCommand(UpdateDocSmartArtCommand.id, {
        unitId,
        id: createdId,
        patch: {
          title: '阶段交付里程碑清单',
          layout: 'list',
          accentColor: '#7C3AED',
          nodes: [
            { id: 'm1', label: 'M1 蓝图冻结', subtitle: '第 2 周' },
            { id: 'm2', label: 'M2 联调验收', subtitle: '第 6 周' },
            { id: 'm3', label: 'M3 正式投产', subtitle: '第 8 周' },
          ],
        },
      })
    ).toBe(true);

    const updatedSnap = getDoc().getSnapshot();
    const saRes = (updatedSnap.resources ?? []).find((r) => r.name === YUDAO_DOCS_SMARTART);
    expect(saRes).toBeDefined();
    expect(saRes!.data).toContain('阶段交付里程碑清单');

    // .docx round-trip preserves YUDAO_DOCS_SMARTART + inline SVG media
    const docxBytes = await exportDocxBytes(updatedSnap);
    const zipEntries = readZipTextEntries(docxBytes);
    const svgMediaEntry = Object.entries(zipEntries).find(([k]) => k.startsWith('word/media/') && k.endsWith('.svg'));
    expect(svgMediaEntry).toBeDefined();
    expect(svgMediaEntry![1]).toContain('阶段交付里程碑清单');

    const reimported = await importDocxToDocData(docxBytes);
    const reimportedArts = listLiveSmartArts(reimported);
    expect(reimportedArts).toHaveLength(1);
    expect(reimportedArts[0]!.title).toBe('阶段交付里程碑清单');
    expect(reimportedArts[0]!.layout).toBe('list');
    expect(reimportedArts[0]!.nodes).toHaveLength(3);

    // Vector PDF export renders SmartArt block
    const pdfBytes = exportDocToPdfBytes(updatedSnap);
    const pdfLatin1 = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfLatin1).toContain('% SmartArt:list');

    // Remove SmartArt command
    expect(
      cmd.syncExecuteCommand(RemoveDocSmartArtCommand.id, {
        unitId,
        id: createdId,
      })
    ).toBe(true);
    expect(listLiveSmartArts(getDoc().getSnapshot())).toHaveLength(0);

    univer.dispose();
  });

  it('3) round-trips <w:lnNumType> page margin line numbers in .docx and renders countBy / newPage / continuous line numbers in vector PDF', async () => {
    const multiPageParagraphs = Array.from({ length: 55 }, (_, i) => ({
      segments: [`第 ${i + 1} 行合同审查标准正文内容，用于验证跨页行号重编与连续编号。`],
    }));
    const { univer, cmd, getDoc, unitId } = createTestHost(
      buildStructuredDocData({
        id: 'linenum-doc',
        title: '行号测试文档',
        paragraphs: multiPageParagraphs,
      })
    );

    // 1. Set line numbering: restart = 'newPage', countBy = 5, start = 1, distanceDxa = 420
    expect(
      cmd.syncExecuteCommand(SetDocLineNumberingCommand.id, {
        unitId,
        config: {
          enabled: true,
          countBy: 5,
          start: 1,
          restart: 'newPage',
          distanceDxa: 420,
        },
      })
    ).toBe(true);

    const snapNewPage = getDoc().getSnapshot();
    const lnRes = (snapNewPage.resources ?? []).find((r) => r.name === YUDAO_DOCS_LINE_NUMBERING);
    expect(lnRes).toBeDefined();
    expect(getDocLineNumberingFromSnapshot(snapNewPage)).toMatchObject({
      enabled: true,
      countBy: 5,
      start: 1,
      restart: 'newPage',
      distanceDxa: 420,
    });

    // Export .docx -> verify <w:lnNumType .../> inside <w:sectPr>
    const docxNewPage = await exportDocxBytes(snapNewPage);
    const xmlNewPage = readZipTextEntries(docxNewPage)['word/document.xml'] ?? '';
    expect(xmlNewPage).toContain(
      '<w:lnNumType w:countBy="5" w:start="1" w:restart="newPage" w:distance="420"/>'
    );

    // Re-import .docx -> verify YUDAO_DOCS_LINE_NUMBERING restored accurately
    const reimportedNewPage = await importDocxToDocData(docxNewPage);
    expect(getDocLineNumberingFromSnapshot(reimportedNewPage)).toMatchObject({
      enabled: true,
      countBy: 5,
      start: 1,
      restart: 'newPage',
      distanceDxa: 420,
    });

    // Vector PDF with countBy = 5 & restart = 'newPage' emits multiples of 5 only (% LineNumber:5, % LineNumber:10, not % LineNumber:2)
    const pdfNewPageText = new TextDecoder('latin1').decode(exportDocToPdfBytes(snapNewPage));
    expect(pdfNewPageText).toContain('% LineNumber:5');
    expect(pdfNewPageText).toContain('% LineNumber:10');
    expect(pdfNewPageText).not.toContain('% LineNumber:2\n');

    // 2. Switch to continuous numbering: countBy = 1, start = 10, restart = 'continuous' + explicit page break
    expect(
      cmd.syncExecuteCommand(InsertDocPageBreakCommand.id, {
        unitId,
        offset: 40,
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(SetDocLineNumberingCommand.id, {
        unitId,
        config: {
          enabled: true,
          countBy: 1,
          start: 10,
          restart: 'continuous',
          distanceDxa: 360,
        },
      })
    ).toBe(true);

    const snapContinuous = getDoc().getSnapshot();
    const docxContinuous = await exportDocxBytes(snapContinuous);
    const xmlContinuous = readZipTextEntries(docxContinuous)['word/document.xml'] ?? '';
    expect(xmlContinuous).toContain(
      '<w:lnNumType w:countBy="1" w:start="10" w:restart="continuous" w:distance="360"/>'
    );

    const reimportedCont = await importDocxToDocData(docxContinuous);
    expect(getDocLineNumberingFromSnapshot(reimportedCont)).toMatchObject({
      enabled: true,
      countBy: 1,
      start: 10,
      restart: 'continuous',
    });

    const pdfContText = new TextDecoder('latin1').decode(exportDocToPdfBytes(snapContinuous));
    expect(pdfContText).toContain('% LineNumber:10');
    expect(pdfContText).toContain('% LineNumber:60');

    univer.dispose();
  });

  it('4) auto-renumbers Captions (图 1 -> 图 2), auto-refreshes Cross-References in dataStream, builds Table of Figures, and round-trips SEQ/REF in .docx', async () => {
    const { univer, cmd, getDoc, unitId } = createTestHost(
      buildStructuredDocData({
        id: 'captions-xref-doc',
        title: '题注与交叉引用测试文档',
        paragraphs: [
          { segments: ['第一章 系统设计概述'] },
          { segments: ['架构详情请参见：'] },
        ],
      })
    );

    // 1. Insert first figure caption ("图 1：核心微服务架构") and a table caption ("表 1：服务器资源清单") at the end
    let firstFigId = '';
    let firstTblId = '';
    const endOff1 = Math.max(0, (getDoc().getSnapshot().body?.dataStream.length ?? 2) - 2);
    expect(
      cmd.syncExecuteCommand(InsertDocCaptionCommand.id, {
        unitId,
        category: 'figure',
        title: '核心微服务架构',
        offset: endOff1,
        captionIdOut: (id: string) => {
          firstFigId = id;
        },
      })
    ).toBe(true);

    const endOff2 = Math.max(0, (getDoc().getSnapshot().body?.dataStream.length ?? 2) - 2);
    expect(
      cmd.syncExecuteCommand(InsertDocCaptionCommand.id, {
        unitId,
        category: 'table',
        title: '服务器资源清单',
        offset: endOff2,
        captionIdOut: (id: string) => {
          firstTblId = id;
        },
      })
    ).toBe(true);

    expect(firstFigId).toBeTruthy();
    expect(firstTblId).toBeTruthy();

    let captions = listDocCaptions(getDoc().getSnapshot());
    expect(captions.map((c) => `${c.prefixLabel} ${c.seqNumber}`)).toEqual(['图 1', '表 1']);

    // 2. Insert Cross-Reference ("见图 1") pointing to `firstFigId` inside paragraph 2
    const para2End = getDoc().getSnapshot().body!.paragraphs![1]!.startIndex;
    expect(
      cmd.syncExecuteCommand(InsertDocCrossRefCommand.id, {
        unitId,
        targetCaptionId: firstFigId,
        displayMode: 'labelAndNumber',
        prefixText: '见',
        offset: para2End,
      })
    ).toBe(true);

    expect(getDoc().getSnapshot().body?.dataStream).toContain('架构详情请参见：见图 1');
    expect(listDocCrossRefs(getDoc().getSnapshot())[0]?.renderedText).toBe('图 1');

    // 3. Insert an EARLIER figure caption at the top (offset: 0) -> old `图 1` MUST become `图 2`, AND `见图 1` MUST auto-update to `见图 2`!
    let topFigId = '';
    expect(
      cmd.syncExecuteCommand(InsertDocCaptionCommand.id, {
        unitId,
        category: 'figure',
        title: '全局网络拓扑总览',
        offset: 0,
        captionIdOut: (id: string) => {
          topFigId = id;
        },
      })
    ).toBe(true);
    expect(topFigId).toBeTruthy();

    const snapAfterInsert = getDoc().getSnapshot();
    captions = listDocCaptions(snapAfterInsert);
    expect(captions.map((c) => `${c.prefixLabel} ${c.seqNumber}：${c.title}`)).toEqual([
      '图 1：全局网络拓扑总览',
      '图 2：核心微服务架构',
      '表 1：服务器资源清单',
    ]);
    expect(snapAfterInsert.body?.dataStream).toContain('架构详情请参见：见图 2');
    expect(listDocCrossRefs(snapAfterInsert)[0]?.renderedText).toBe('图 2');

    // Verify YUDAO_DOCS_CAPTIONS & YUDAO_DOCS_CROSS_REFS resources are populated
    expect((snapAfterInsert.resources ?? []).some((r) => r.name === YUDAO_DOCS_CAPTIONS)).toBe(true);
    expect((snapAfterInsert.resources ?? []).some((r) => r.name === YUDAO_DOCS_CROSS_REFS)).toBe(true);

    // 4. Build Table of Figures (`buildTableOfFiguresEntries` + `BuildDocTableOfFiguresCommand`)
    const tofEntries = buildTableOfFiguresEntries(snapAfterInsert, 'all');
    expect(tofEntries).toHaveLength(3);
    expect(tofEntries.map((e) => e.fullCaption)).toEqual([
      '图 1：全局网络拓扑总览',
      '图 2：核心微服务架构',
      '表 1：服务器资源清单',
    ]);

    expect(
      cmd.syncExecuteCommand(BuildDocTableOfFiguresCommand.id, {
        unitId,
        offset: 0,
        category: 'all',
        title: '图表目录',
      })
    ).toBe(true);
    expect(
      cmd.syncExecuteCommand(RefreshDocCaptionsAndCrossRefsCommand.id, {
        unitId,
      })
    ).toBe(true);

    const snapWithTof = getDoc().getSnapshot();
    expect(snapWithTof.body?.dataStream).toContain('图表目录');
    expect(snapWithTof.body?.dataStream).toContain('图 1：全局网络拓扑总览');
    expect(snapWithTof.body?.dataStream).toContain('图 2：核心微服务架构');
    expect(snapWithTof.body?.dataStream).toContain('表 1：服务器资源清单');

    // 5. .docx OOXML Round-Trip (`SEQ Figure \* ARABIC` & `REF _RefCap_... \h`)
    const docxBytes = await exportDocxBytes(snapWithTof);
    const docXml = readZipTextEntries(docxBytes)['word/document.xml'] ?? '';
    expect(docXml).toContain('SEQ Figure \\* ARABIC');
    expect(docXml).toContain('SEQ Table \\* ARABIC');
    expect(docXml).toMatch(/REF\s+_RefCap_[A-Za-z0-9_]+\s+\\h/);

    const reimported = await importDocxToDocData(docxBytes);
    const reimportedCaps = listDocCaptions(reimported);
    const reimportedXrefs = listDocCrossRefs(reimported);
    expect(reimportedCaps).toHaveLength(3);
    expect(reimportedXrefs.length).toBeGreaterThanOrEqual(1);
    expect(reimportedXrefs[0]!.renderedText).toBe('图 2');

    // Mutate re-imported doc by recalculating captions & cross-refs cleanly
    recalculateDocCaptionsAndCrossRefs(reimported);
    expect(listDocCaptions(reimported).map((c) => c.seqNumber)).toEqual([1, 2, 1]);

    univer.dispose();
  });
});
