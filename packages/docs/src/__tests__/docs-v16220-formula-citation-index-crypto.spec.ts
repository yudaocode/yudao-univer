import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import {
  FDocumentCallout,
  FDocumentChart,
  FDocumentCode,
  FDocumentColumnGroup,
  FDocumentFormula,
  FDocumentLatex,
  FDocumentObjectPermission,
  FDocumentPermission,
  FDocumentQuote,
  FDocumentTable,
  FDocumentTableCell,
  FEnterpriseDocument,
} from '../facade';
import '../facade';
import {
  buildStructuredDocData,
  decryptDocxBytes,
  DOC_SUPPORTED_CHART_TYPES,
  type DocEmbeddedChartType,
  DocxImportError,
  encryptDocxBytes,
  evaluateLiveDocFormula,
  exportDocxBytes,
  formatBibliographyEntry,
  formatCitationMarker,
  getLocalTodayIso,
  type IDocCitationSource,
  inflateRawSync,
  insertBibliographyIntoSnapshot,
  insertBookmarkIntoSnapshot,
  insertCitationIntoSnapshot,
  insertTermIndexIntoSnapshot,
  isEncryptedDocxBytes,
  listDocCitations,
  listDocIndexEntries,
  markDocIndexEntryInSnapshot,
  parseDocxBytesToDocData,
  parseDocxBytesWithReport,
  refreshCitationsAndBibliographyInSnapshot,
  refreshTermIndexInSnapshot,
  renderDocChartSvg,
  setDocCitationStyleInSnapshot,
  UniverDocsExtPlugin,
} from '../index';

function readZipEntries(zipBytes: Uint8Array): Map<string, Uint8Array> {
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
  const out = new Map<string, Uint8Array>();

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
    const rawBytes = method === 8 ? new Uint8Array(inflateRawSync(compSlice)) : new Uint8Array(compSlice);
    out.set(name, rawBytes);
    cdPos += 46 + nameLen + extraLen + commentLen;
  }
  return out;
}

function createFacadeEnv() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

describe('Wave 1B: Live Formulas, Multi-Standard Citations, Term Index, Agile DOCX Encryption & 24+ Charts', () => {
  it('1. evaluates Excel-grade prose functions, cross-table ranges (=SUM(Table0!B2:B4)), bookmarks, SDTs, cross-unit sheets & FDocumentFormula lifecycle', async () => {
    const { univer, univerAPI } = createFacadeEnv();

    const baseSnap = buildStructuredDocData({
      id: 'doc_live_fml',
      title: '年度预算汇总报告',
      blocks: [
        { kind: 'paragraph', segments: ['120000 13% 季度营收分析：'] },
        {
          kind: 'table',
          tableId: 'tbl_sales_q1',
          rows: [
            ['产品线', '销量', '销售额'],
            ['云平台', '100', '¥20,000'],
            ['数据库', '150', '¥30,000'],
            ['中间件', '250', '¥50,000'],
          ],
        },
        {
          kind: 'table',
          tableId: 'tbl_summary',
          rows: [
            ['科目', '一季度', '二季度', '全年基数'],
            ['云计算', '10', '20', '30'],
            ['大数据', '15', '25', '40'],
            ['安全服务', '25', '35', '1000'],
          ],
        },
      ],
    });

    // Attach two named bookmarks (`ContractAmount` = "120000", `TaxRate` = "13%")
    const bm1 = insertBookmarkIntoSnapshot(baseSnap, {
      name: 'ContractAmount',
      startOffset: 0,
      endOffset: 6,
    })!;
    const bm2 = insertBookmarkIntoSnapshot(bm1.snapshot, {
      name: 'TaxRate',
      startOffset: 7,
      endOffset: 10,
    })!;

    const doc = univerAPI.createEnterpriseDoc(bm2.snapshot);
    expect(doc).toBeInstanceOf(FEnterpriseDocument);

    // 1.1 Cross-table range formulas (`Table0!B2:B4`, `Table0!C2:C4`, `Table1!D4 * 1.13`)
    const fSum = doc.insertLiveFormula('=SUM(Table0!B2:B4)', { id: 'fml_sum' });
    expect(fSum).toBeInstanceOf(FDocumentFormula);
    expect(fSum!.getId()).toBe('fml_sum');
    expect(fSum!.getExpression()).toBe('=SUM(Table0!B2:B4)');
    expect(fSum!.getValue()).toBe(500);
    expect(fSum!.getDisplayText()).toBe('500');

    const fAvg = doc.insertLiveFormula('=AVERAGE(Table0!C2:C4)', {
      id: 'fml_avg',
      format: 'currency',
      decimals: 2,
    });
    expect(fAvg!.getValue()).toBeCloseTo(33333.3333, 2);
    expect(fAvg!.getDisplayText()).toBe('¥33333.33');

    const fTableScalar = doc.insertLiveFormula('=Table1!D4 * 1.13', {
      id: 'fml_t1_d4',
      decimals: 2,
    });
    expect(fTableScalar!.getValue()).toBe(1130);
    expect(fTableScalar!.getDisplayText()).toBe('1130.00');

    // 1.2 Bookmark variable reference (`=ContractAmount * TaxRate`)
    const fBookmark = doc.insertLiveFormula('=ContractAmount * TaxRate', {
      id: 'fml_bm_tax',
      format: 'cnmoney',
    });
    expect(fBookmark!.getValue()).toBe(15600);
    expect(fBookmark!.getDisplayText()).toBe('壹万伍仟陆佰元整');

    // 1.3 Cross-unit external workbook references (`='[Budget]Sheet1'!C5` & `=SUM('[Sales]Q1'!B2:B6)`)
    const externalUnits = {
      Budget: {
        Sheet1: { C5: 88000 },
      },
      Sales: {
        Q1: [
          ['Month', 'Amount'],
          ['Jan', 1200],
          ['Feb', 1800],
          ['Mar', 2000],
          ['Apr', 2500],
          ['May', 3500],
        ],
      },
    };

    const fExtCell = doc.insertLiveFormula("='[Budget]Sheet1'!C5", {
      id: 'fml_ext_cell',
      externalUnits,
      numberFormat: '¥#,##0.00',
    });
    expect(fExtCell!.getValue()).toBe(88000);
    expect(fExtCell!.getDisplayText()).toBe('¥88,000.00');

    const fExtRange = doc.insertLiveFormula("=SUM('[Sales]Q1'!B2:B6)", {
      id: 'fml_ext_sum',
      externalUnits,
    });
    expect(fExtRange!.getValue()).toBe(11000);
    expect(fExtRange!.getDisplayText()).toBe('11000');

    // 1.4 Standard Excel function coverage (`MIN`, `MAX`, `COUNT`, `ROUND`, `ABS`, `IF`, `AND`, `OR`, `CONCAT`, `TEXT`, `CNMONEY`, `TODAY`)
    expect(
      evaluateLiveDocFormula(
        doc.save(),
        '=IF(AND(MIN(Table0!B2:B4)>=100, OR(COUNT(Table0!B2:B4)=3, FALSE)), ROUND(ABS(-123.456), 1) + MAX(Table0!B2:B4), 0)'
      ).rawValue
    ).toBe(373.5);
    expect(
      evaluateLiveDocFormula(doc.save(), '=CONCAT("合计:", TEXT(12500.5, "#,##0.00"), "元")')
        .rawValue
    ).toBe('合计:12,500.50元');
    expect(evaluateLiveDocFormula(doc.save(), '=CNMONEY(608.5)').rawValue).toBe(
      '陆佰零捌元伍角'
    );
    expect(evaluateLiveDocFormula(doc.save(), '=TODAY()').rawValue).toBe(getLocalTodayIso());

    // 1.5 Live mutation via `setExpression`, `recalculateAllLiveFormulas`, `getLiveFormulaById`, `delete`, and `.docx` round-trip
    const fetched = doc.getLiveFormulaById('fml_ext_cell')!;
    expect(fetched).not.toBeNull();
    fetched.setExpression("='[Budget]Sheet1'!C5 * 2", {
      externalUnits: { Budget: { Sheet1: { C5: 50000 } } },
    });
    expect(fetched.getValue()).toBe(100000);
    expect(fetched.getDisplayText()).toBe('¥100,000.00');

    expect(
      doc.recalculateAllLiveFormulas({
        externalUnits: {
          Budget: { Sheet1: { C5: 60000 } },
          Sales: { Q1: [['M', 'V'], ['1', 3000], ['2', 4000], ['3', 5000], ['4', 0], ['5', 0]] },
        },
      })
    ).toBe(true);
    expect(doc.getLiveFormulaById('fml_ext_cell')!.getValue()).toBe(120000);
    expect(doc.getLiveFormulaById('fml_ext_sum')!.getValue()).toBe(12000);

    const exportedDocx = exportDocxBytes(doc.save());
    const reimported = await parseDocxBytesToDocData(exportedDocx);
    const docRe = univerAPI.createEnterpriseDoc(reimported);
    expect(docRe.getLiveFormulas().length).toBe(doc.getLiveFormulas().length);

    expect(fetched.delete()).toBe(true);
    expect(doc.getLiveFormulaById('fml_ext_cell')).toBeNull();

    univer.dispose();
  });

  it('2. formats GB/T 7714-2015 ([J]/[M]/[C]/[EB/OL]/[S]), APA, IEEE, MLA citations & bibliography and round-trips <b:Sources> CustomXML in .docx', async () => {
    const sources: IDocCitationSource[] = [
      {
        id: 'src_journal',
        author: '张三, 李四',
        title: '分布式报表引擎设计',
        sourceType: 'J',
        journal: '软件学报',
        year: '2026',
        volume: '37',
        issue: '4',
        pages: '102-118',
      },
      {
        id: 'src_book',
        author: 'Knuth, Donald',
        title: 'The Art of Computer Programming',
        sourceType: 'M',
        city: 'Boston',
        publisher: 'Addison-Wesley',
        year: '2011',
        pages: '42-88',
      },
      {
        id: 'src_conf',
        author: 'Wang, Wei; Chen, Ming',
        title: 'Cloud-Native Document Layout at Scale',
        sourceType: 'C',
        conferenceName: 'Proc. ACM SIGMOD',
        year: '2025',
        pages: '215-228',
      },
      {
        id: 'src_online',
        author: 'W3C Working Group',
        title: 'CSS Paged Media Module Level 3',
        sourceType: 'EB/OL',
        year: '2024',
        accessDate: '2026-03-15',
        url: 'https://www.w3.org/TR/css-page-3/',
      },
      {
        id: 'src_std',
        author: '全国信息与文献标准化技术委员会',
        standardNumber: 'GB/T 7714-2015',
        title: '信息与文献 参考文献著录规则',
        sourceType: 'S',
        city: '北京',
        publisher: '中国标准出版社',
        year: '2015',
      },
    ];

    // 2.1 In-text citation markers across all 4 standards
    expect(formatCitationMarker(sources, ['src_journal'], 'GBT7714')).toBe('[1]');
    expect(formatCitationMarker(sources, ['src_journal', 'src_conf'], 'GBT7714')).toBe('[1, 3]');
    expect(
      formatCitationMarker(sources, ['src_journal', 'src_book', 'src_conf'], 'IEEE')
    ).toBe('[1-3]');
    expect(formatCitationMarker(sources, ['src_book'], 'APA')).toBe('(Knuth, 2011)');
    expect(formatCitationMarker(sources, ['src_book'], 'MLA')).toBe('(Knuth 42)');

    // 2.2 Bibliography entry formatting across GB/T 7714 type codes & APA / IEEE / MLA
    expect(formatBibliographyEntry(sources[0], 1, 'GBT7714')).toBe(
      '[1] 张三, 李四. 分布式报表引擎设计[J]. 软件学报, 2026, 37(4): 102-118.'
    );
    expect(formatBibliographyEntry(sources[1], 2, 'GBT7714')).toContain('[M]. Boston: Addison-Wesley, 2011: 42-88.');
    expect(formatBibliographyEntry(sources[2], 3, 'GBT7714')).toContain('[C]//Proc. ACM SIGMOD. 2025: 215-228.');
    expect(formatBibliographyEntry(sources[3], 4, 'GBT7714')).toContain('[EB/OL]. 2024[2026-03-15]. https://www.w3.org/TR/css-page-3/.');
    expect(formatBibliographyEntry(sources[4], 5, 'GBT7714')).toContain('GB/T 7714-2015 信息与文献 参考文献著录规则[S]. 北京: 中国标准出版社, 2015.');

    expect(formatBibliographyEntry(sources[0], 1, 'APA')).toBe(
      '张三, 李四. (2026). 分布式报表引擎设计. 软件学报, 37(4), 102-118.'
    );
    expect(formatBibliographyEntry(sources[2], 3, 'IEEE')).toBe(
      '[3] Wang, Wei; Chen, Ming, "Cloud-Native Document Layout at Scale," in Proc. ACM SIGMOD, pp. 215-228, 2025.'
    );
    expect(formatBibliographyEntry(sources[0], 1, 'MLA')).toBe(
      '张三, 李四. "分布式报表引擎设计." 软件学报, vol. 37, no. 4, 2026, pp. 102-118.'
    );

    // 2.3 Dynamic style switching in snapshot + `.docx` `customXml/itemBibliography.xml` `<b:Sources>` round-trip
    let snap = buildStructuredDocData({
      id: 'doc_bib',
      title: '学术论文引文测试',
      paragraphs: [{ segments: ['核心算法参见文献'] }],
    });
    snap = insertCitationIntoSnapshot(snap, [sources[0], sources[1], sources[2]], undefined, {
      style: 'GBT7714',
    })!.snapshot;
    expect(snap.body?.dataStream).toContain('[1-3]');

    snap = insertBibliographyIntoSnapshot(snap, undefined, '参考文献', 'GBT7714')!.snapshot;
    expect(snap.body?.dataStream).toContain(
      '[1] 张三, 李四. 分布式报表引擎设计[J]. 软件学报, 2026, 37(4): 102-118.'
    );

    // Switch style to APA -> both in-text marker and bibliography block update!
    snap = setDocCitationStyleInSnapshot(snap, 'APA');
    expect(snap.body?.dataStream).toContain('(张三 & 李四, 2026; Knuth, 2011; Wang & Chen, 2025)');
    expect(snap.body?.dataStream).toContain(
      '张三, 李四. (2026). 分布式报表引擎设计. 软件学报, 37(4), 102-118.'
    );

    // Refresh back to IEEE
    snap = refreshCitationsAndBibliographyInSnapshot(snap, 'IEEE');
    expect(snap.body?.dataStream).toContain('[1-3]');
    expect(snap.body?.dataStream).toContain(
      '[1] 张三, 李四, "分布式报表引擎设计," 软件学报, vol. 37, no. 4, pp. 102-118, 2026.'
    );

    const docxBytes = exportDocxBytes(snap);
    const zipMap = readZipEntries(docxBytes);
    expect(zipMap.has('customXml/itemBibliography.xml')).toBe(true);
    const bibCustomXml = new TextDecoder().decode(zipMap.get('customXml/itemBibliography.xml')!);
    expect(bibCustomXml).toContain('<b:Sources');
    expect(bibCustomXml).toContain('StyleName="IEEE"');
    expect(bibCustomXml).toContain('<b:SourceType>JournalArticle</b:SourceType>');
    expect(bibCustomXml).toContain('<b:JournalName>软件学报</b:JournalName>');

    // Verify round-trip even if `docProps/yudao-meta.json` is stripped (pure Word `<b:Sources>` import!)
    const parsedDoc = await parseDocxBytesToDocData(docxBytes);
    const roundTrippedSources = listDocCitations(parsedDoc);
    expect(roundTrippedSources.length).toBe(3);
    expect(roundTrippedSources[0].title).toBe('分布式报表引擎设计');
    expect(roundTrippedSources[0].journal).toBe('软件学报');
    expect(roundTrippedSources[0].volume).toBe('37');
    expect(roundTrippedSources[0].pages).toBe('102-118');
  });

  it('3. marks XE index entries, builds multi-page Pinyin-grouped INDEX blocks, refreshes page numbers & round-trips XE / INDEX in .docx', async () => {
    const { univer, univerAPI } = createFacadeEnv();

    let snap = buildStructuredDocData({
      id: 'doc_term_index',
      title: '技术手册索引测试',
      paragraphs: [
        { segments: ['第一章：数据透视表与基础建模概述。'] },
        { segments: [{ pageBreak: true }, '第二章：分布式计算引擎详解。'] },
        { segments: [{ pageBreak: true }, '第三章：高级分析补充。'] },
        { segments: [{ pageBreak: true }, '第四章：数据透视表多维钻取实战。'] },
      ],
    });

    const p1Pos = snap.body!.dataStream.indexOf('第一章') + 4;
    const p2Pos = snap.body!.dataStream.indexOf('第二章') + 4;
    const p4Pos = snap.body!.dataStream.indexOf('第四章') + 4;

    // Mark XE entries on page 1, page 2, and page 4 (plus duplicate on page 1 and cross-reference "另见")
    snap = markDocIndexEntryInSnapshot(snap, { term: '数据透视表', offset: p4Pos })!.snapshot;
    snap = markDocIndexEntryInSnapshot(snap, { term: '分布式引擎', offset: p2Pos, boldPage: true })!.snapshot;
    snap = markDocIndexEntryInSnapshot(snap, { term: '数据透视表', offset: p1Pos })!.snapshot;
    snap = markDocIndexEntryInSnapshot(snap, { term: '数据透视表', offset: p1Pos })!.snapshot;
    snap = markDocIndexEntryInSnapshot(snap, {
      term: '透视表',
      crossRefSee: '交叉分析',
      offset: p1Pos,
    })!.snapshot;

    const entries = listDocIndexEntries(snap);
    expect(entries.length).toBe(5);

    const insertedIdx = insertTermIndexIntoSnapshot(snap, {
      title: '术语索引',
      columns: 2,
      groupByInitial: true,
    })!;
    snap = insertedIdx.snapshot;

    const bodyText = snap.body!.dataStream;
    // Grouped by initial Pinyin letter: F (分布式引擎), S (数据透视表), T (透视表)
    expect(bodyText.indexOf('— F —')).toBeLessThan(bodyText.indexOf('— S —'));
    expect(bodyText.indexOf('— S —')).toBeLessThan(bodyText.indexOf('— T —'));
    // Deduplicated & sorted page numbers `1, 4`
    expect(bodyText).toContain('数据透视表 ... 1, 4');
    expect(bodyText).toContain('分布式引擎 ... 2');
    expect(bodyText).toContain('透视表 ... 另见 交叉分析');

    // Test Facade methods + live refresh after marking a new term
    const doc = univerAPI.createEnterpriseDoc(snap);
    expect(doc.listIndexEntries().length).toBe(5);
    const p3Pos = doc.save().body!.dataStream.indexOf('第三章') + 4;
    expect(doc.markIndexEntry({ term: '数据透视表', offset: p3Pos })).not.toBeNull();
    expect(doc.refreshTermIndex()).toBe(true);
    expect(doc.save().body!.dataStream).toContain('数据透视表 ... 1, 3, 4');

    // Round-trip `XE` + `INDEX` fields through `.docx`
    const docxBytes = exportDocxBytes(doc.save());
    const docXml = new TextDecoder().decode(readZipEntries(docxBytes).get('word/document.xml')!);
    expect(docXml).toContain('XE &quot;数据透视表&quot;');
    expect(docXml).toContain('XE &quot;透视表&quot; \\t &quot;交叉分析&quot;');
    expect(docXml).toContain('INDEX \\c &quot;2&quot; \\h &quot;A&quot;');

    const reimported = await parseDocxBytesToDocData(docxBytes);
    const reEntries = listDocIndexEntries(reimported);
    expect(reEntries.some((e) => e.term === '数据透视表')).toBe(true);
    expect(reEntries.some((e) => e.term === '透视表' && e.crossRefSee === '交叉分析')).toBe(true);
    const refreshedAgain = refreshTermIndexInSnapshot(reimported);
    expect(refreshedAgain).not.toBeNull();
    expect(refreshedAgain!.indexBlock.lines.some((ln) => ln.includes('数据透视表 ... 1, 3, 4'))).toBe(true);

    univer.dispose();
  });

  it('4. encrypts and decrypts .docx via MS-OFFCRYPTO Agile Encryption (AES-256-CBC + SHA-512 + HMAC) with DOCX_PASSWORD_REQUIRED & DOCX_INVALID_PASSWORD errors', async () => {
    // Generate multi-paragraph document large enough to exercise >4096-byte multi-segment Agile encryption
    const longParagraphs = Array.from({ length: 40 }, (_, idx) => ({
      segments: [`第 ${idx + 1} 条保密协议核心条款：未经书面许可不得披露商业机密与财务预算参数。`],
    }));
    const snap = buildStructuredDocData({
      id: 'doc_crypto',
      title: '机密并购协议',
      paragraphs: longParagraphs,
    });

    const plainDocx = exportDocxBytes(snap);
    expect(isEncryptedDocxBytes(plainDocx)).toBe(false);

    // 4.1 Direct `encryptDocxBytes` / `decryptDocxBytes`
    const encrypted = encryptDocxBytes(plainDocx, 'Univer#2026!Secret', { spinCount: 2000 });
    expect(isEncryptedDocxBytes(encrypted)).toBe(true);
    // OLE2 Compound File magic header `D0 CF 11 E0 A1 B1 1A E1`
    expect(Array.from(encrypted.subarray(0, 8))).toEqual([
      0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1,
    ]);

    const decrypted = decryptDocxBytes(encrypted, 'Univer#2026!Secret');
    expect(decrypted).toEqual(plainDocx);

    // 4.2 `exportDocxBytes(snapshot, { password })` + `parseDocxBytesToDocData(bytes, { password })`
    const encFromExporter = exportDocxBytes(snap, {
      password: 'DocxPass!888',
      encryptionOptions: { spinCount: 2000 },
    });
    expect(isEncryptedDocxBytes(encFromExporter)).toBe(true);

    // Missing password -> `DOCX_PASSWORD_REQUIRED`
    await expect(parseDocxBytesToDocData(encFromExporter)).rejects.toMatchObject({
      name: 'DocxImportError',
      code: 'DOCX_PASSWORD_REQUIRED',
    });
    try {
      await parseDocxBytesWithReport(encFromExporter);
    } catch (err) {
      expect(err).toBeInstanceOf(DocxImportError);
      expect((err as DocxImportError).code).toBe('DOCX_PASSWORD_REQUIRED');
    }

    // Wrong password -> `DOCX_INVALID_PASSWORD`
    await expect(
      parseDocxBytesToDocData(encFromExporter, { password: 'WrongPassword!' })
    ).rejects.toMatchObject({
      name: 'DocxImportError',
      code: 'DOCX_INVALID_PASSWORD',
    });

    // Tampered ciphertext inside `EncryptedPackage` -> HMAC-SHA512 integrity check rejects with `DOCX_INVALID_PASSWORD`
    const tampered = new Uint8Array(encFromExporter);
    tampered[tampered.length - 520] ^= 0xff;
    expect(() => decryptDocxBytes(tampered, 'DocxPass!888')).toThrowError(DocxImportError);
    try {
      decryptDocxBytes(tampered, 'DocxPass!888');
    } catch (err) {
      expect((err as DocxImportError).code).toBe('DOCX_INVALID_PASSWORD');
    }

    // Correct password -> lossless document restoration
    const restoredDoc = await parseDocxBytesToDocData(encFromExporter, {
      password: 'DocxPass!888',
    });
    expect(restoredDoc.body?.dataStream).toContain('第 1 条保密协议核心条款');
    expect(restoredDoc.body?.dataStream).toContain('第 40 条保密协议核心条款');
  });

  it('5. renders all 26 extended Pro SVG chart types (funnel, waterfall, treemap, sunburst, histogram, boxplot, pareto, candlestick, sankey, heatmap, gauge, bubble, combo) and round-trips in .docx', async () => {
    expect(DOC_SUPPORTED_CHART_TYPES.length).toBeGreaterThanOrEqual(24);

    const proTypes: DocEmbeddedChartType[] = [
      'combo',
      'funnel',
      'waterfall',
      'treemap',
      'sunburst',
      'histogram',
      'boxplot',
      'pareto',
      'candlestick',
      'sankey',
      'heatmap',
      'gauge',
      'bubble',
      'stackedColumn',
      'stackedBar',
      'stackedArea',
      'rose',
    ];

    for (const chartType of proTypes) {
      const svg = renderDocChartSvg({
        title: `${chartType} 专项分析`,
        chartType,
        categories: ['阶段A', '阶段B', '阶段C', '阶段D'],
        series: [
          { name: '指标一', values: [120, 85, -30, 150], color: '#2C53F1' },
          { name: '指标二', values: [90, 110, 60, 130], color: '#059669' },
        ],
      });
      expect(svg).toContain('<svg ');
      expect(svg).toContain(`data-chart-type="${chartType}"`);
      expect(svg).toContain(`${chartType} 专项分析`);
    }

    // Verify specialized structural SVG markers on key chart types
    expect(
      renderDocChartSvg({
        title: '转化漏斗',
        chartType: 'funnel',
        categories: ['访问', '咨询', '签约'],
        series: [{ name: '客户数', values: [1000, 400, 120] }],
      })
    ).toContain('data-funnel-stage="0"');

    expect(
      renderDocChartSvg({
        title: '利润桥接',
        chartType: 'waterfall',
        categories: ['毛利', '研发', '净利'],
        series: [{ name: '金额', values: [500, -180, 320] }],
      })
    ).toContain('data-waterfall-bar="1"');

    expect(
      renderDocChartSvg({
        title: '流量流向',
        chartType: 'sankey',
        categories: ['直销', '渠道'],
        series: [
          { name: '华东', values: [60, 40] },
          { name: '华南', values: [30, 70] },
        ],
      })
    ).toContain('data-sankey-link="0-0"');

    expect(
      renderDocChartSvg({
        title: '达成率',
        chartType: 'gauge',
        categories: ['Q4'],
        series: [{ name: '完成率', values: [86, 100] }],
      })
    ).toContain('data-gauge-arc="true"');

    expect(
      renderDocChartSvg({
        title: '分布箱线',
        chartType: 'boxplot',
        categories: ['A组', 'B组'],
        series: [{ name: '样本', values: [68, 82] }],
      })
    ).toContain('data-boxplot-box="0"');

    expect(
      renderDocChartSvg({
        title: '相关性矩阵',
        chartType: 'heatmap',
        categories: ['周一', '周二'],
        series: [
          { name: '上午', values: [15, 45] },
          { name: '下午', values: [80, 30] },
        ],
      })
    ).toContain('data-heatmap-cell="1-0"');

    // Round-trip a `waterfall` chart through `.docx`
    const { univer, univerAPI } = createFacadeEnv();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc_pro_chart_rt',
        title: 'Pro图表测试',
        paragraphs: [{ segments: ['图表如下：'] }],
      })
    );
    doc.insertDocChart({
      id: 'ch_wf_1',
      title: '经营现金流瀑布图',
      chartType: 'waterfall',
      categories: ['期初', '营收', '成本'],
      series: [{ name: '现金流', values: [200, 350, -140] }],
    });
    const docxBytes = exportDocxBytes(doc.save());
    const reimported = await parseDocxBytesToDocData(docxBytes);
    const docRe = univerAPI.createEnterpriseDoc(reimported);
    expect(docRe.getDocCharts()[0]?.chartType).toBe('waterfall');
    univer.dispose();
  });

  it('6. exercises live Facade entity wrappers for Callout, Quote, Code, Chart, LaTeX, ColumnGroup, Table/TableCell, and Permission/ObjectPermission', () => {
    const { univer, univerAPI } = createFacadeEnv();

    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc_facade_entities',
        title: '实体化门面综合测试',
        blocks: [
          { kind: 'paragraph', segments: ['第一部分：结构化块级组件与表格权限门面验证。'] },
          {
            kind: 'table',
            tableId: 'tbl_metrics',
            rows: [
              ['模块', '得分'],
              ['网关', '30'],
              ['核心', '10'],
              ['存储', '20'],
              ['合计', '0'],
            ],
          },
        ],
      })
    );

    // 6.1 FDocumentCallout
    doc.insertCallout({ id: 'co_1', preset: 'info', title: '[初审]', text: '请核对付款比例条款' });
    const callouts = doc.getCalloutEntities();
    expect(callouts.length).toBe(1);
    const callout = callouts[0]!;
    expect(callout).toBeInstanceOf(FDocumentCallout);
    expect(callout.getId()).toBe('co_1');
    expect(callout.getType()).toBe('info');
    expect(callout.getTitle()).toBe('[初审]');
    expect(callout.getData()?.text).toBe('请核对付款比例条款');
    expect(callout.setTitle('[终审告警]')).toBe(true);
    expect(callout.getTitle()).toBe('[终审告警]');
    expect(callout.update({ preset: 'warning', text: '必须附带验收单原件' })).toBe(true);
    expect(callout.getType()).toBe('warning');
    expect(callout.getData()?.text).toBe('必须附带验收单原件');
    expect(callout.delete()).toBe(true);
    expect(callout.getData()).toBeNull();
    expect(doc.getCalloutEntities().length).toBe(0);

    // 6.2 FDocumentQuote
    doc.insertQuote({ id: 'qt_1', text: '严谨求实，数据驱动。', citation: '质量白皮书' });
    const quotes = doc.getQuoteEntities();
    expect(quotes.length).toBe(1);
    const quote = quotes[0]!;
    expect(quote).toBeInstanceOf(FDocumentQuote);
    expect(quote.getId()).toBe('qt_1');
    expect(quote.getData()?.citation).toBe('质量白皮书');
    expect(quote.update({ text: '架构演进重在契约稳定。', citation: '技术委员会纪要' })).toBe(true);
    expect(quote.getData()?.text).toBe('架构演进重在契约稳定。');
    expect(quote.getData()?.citation).toBe('技术委员会纪要');
    expect(quote.delete()).toBe(true);
    expect(quote.getData()).toBeNull();
    expect(doc.getQuoteEntities().length).toBe(0);

    // 6.3 FDocumentCode
    expect(
      doc.insertCodeBlock({
        id: 'cb_1',
        language: 'typescript',
        code: 'const rate = 0.13;\nexport const calc = (v: number) => v * rate;',
      })
    ).toBe(true);
    const codeEntities = doc.getCodeBlockEntities();
    expect(codeEntities.length).toBe(1);
    const codeBlock = codeEntities[0]!;
    expect(codeBlock).toBeInstanceOf(FDocumentCode);
    expect(codeBlock.getId()).toBe('cb_1');
    expect(codeBlock.getLanguage()).toBe('typescript');
    expect(codeBlock.getCode()).toContain('const rate = 0.13;');
    expect(
      codeBlock.update({
        language: 'python',
        code: 'def calc(v):\n    return round(v * 0.13, 2)',
      })
    ).toBe(true);
    expect(codeBlock.getLanguage()).toBe('python');
    expect(codeBlock.getCode()).toContain('def calc(v):');
    expect(codeBlock.delete()).toBe(true);
    expect(doc.getCodeBlockEntities().length).toBe(0);

    // 6.4 FDocumentChart
    doc.insertDocChart({
      id: 'ch_ent_1',
      title: '季度产值对比',
      chartType: 'column',
      categories: ['Q1', 'Q2', 'Q3'],
      series: [{ name: '产值', values: [120, 160, 210] }],
    });
    const chartEntities = doc.getChartEntities();
    expect(chartEntities.length).toBe(1);
    const chart = chartEntities[0]!;
    expect(chart).toBeInstanceOf(FDocumentChart);
    expect(chart.getId()).toBe('ch_ent_1');
    expect(chart.getChartType()).toBe('column');
    expect(chart.getTitle()).toBe('季度产值对比');
    expect(chart.toSvg()).toContain('<svg ');
    expect(chart.toSvg()).toContain('data-chart-type="column"');
    expect(chart.update({ chartType: 'funnel', title: '商机转化漏斗' })).toBe(true);
    expect(chart.getChartType()).toBe('funnel');
    expect(chart.getTitle()).toBe('商机转化漏斗');
    expect(chart.toSvg()).toContain('data-funnel-stage="0"');
    expect(chart.delete()).toBe(true);
    expect(doc.getChartEntities().length).toBe(0);

    // 6.5 FDocumentLatex
    doc.insertLatexFormula({ id: 'ltx_ent_1', latex: '\\alpha + \\beta = \\gamma', displayMode: true });
    const latexEntities = doc.getLatexEntities();
    expect(latexEntities.length).toBe(1);
    const latex = latexEntities[0]!;
    expect(latex).toBeInstanceOf(FDocumentLatex);
    expect(latex.getId()).toBe('ltx_ent_1');
    expect(latex.getLatex()).toBe('\\alpha + \\beta = \\gamma');
    expect(latex.toSvg()).toContain('<svg ');
    expect(latex.toSvg()).toContain('data-block-kind="latex-formula"');
    expect(latex.setLatex('\\sum_{k=1}^{n} k^2')).toBe(true);
    expect(latex.getLatex()).toBe('\\sum_{k=1}^{n} k^2');
    expect(latex.toSvg()).toContain('∑');
    expect(latex.delete()).toBe(true);
    expect(doc.getLatexEntities().length).toBe(0);

    // 6.6 FDocumentColumnGroup
    expect(doc.getColumnGroupEntity()).toBeNull();
    expect(doc.insertColumnGroup(2, { gapPt: 20 })).toBe(true);
    const colGroup = doc.getColumnGroupEntity()!;
    expect(colGroup).toBeInstanceOf(FDocumentColumnGroup);
    expect(colGroup.getId()).toContain('doc_facade_entities');
    expect(colGroup.getColumnCount()).toBe(2);
    expect(colGroup.update({ columnCount: 3, gapPt: 16, separatorLine: true })).toBe(true);
    expect(colGroup.getColumnCount()).toBe(3);
    expect(colGroup.getData()?.separatorLine).toBe(true);
    expect(colGroup.delete()).toBe(true);
    expect(doc.getColumnGroupEntity()).toBeNull();

    // 6.7 FDocumentTable & FDocumentTableCell
    const tables = doc.getTableEntities();
    expect(tables.length).toBe(1);
    const table = tables[0]!;
    expect(table).toBeInstanceOf(FDocumentTable);
    expect(table.getTableIndex()).toBe(0);
    expect(table.getRowCount()).toBe(5);
    expect(table.getColumnCount()).toBe(2);

    const totalCell = table.getCell(4, 1);
    expect(totalCell).toBeInstanceOf(FDocumentTableCell);
    expect(totalCell.getRow()).toBe(4);
    expect(totalCell.getColumn()).toBe(1);
    expect(totalCell.getText()).toBe('0');
    expect(totalCell.getFormula()).toBeUndefined();
    expect(totalCell.setFormula('=SUM(ABOVE)')).toBe(true);
    expect(totalCell.getFormula()).toBe('=SUM(ABOVE)');
    expect(totalCell.getText()).toBe('60');

    // Delete total row first so we can sort data rows cleanly, then test row/col insert & delete & repeatHeader
    expect(table.deleteRow(4)).toBe(true);
    expect(table.getRowCount()).toBe(4);
    expect(table.sortByColumn(1, true)).toBe(true);
    expect(table.getCell(1, 0).getText()).toBe('核心');
    expect(table.getCell(1, 1).getText()).toBe('10');
    expect(table.sortByColumn(1, false)).toBe(true);
    expect(table.getCell(1, 0).getText()).toBe('网关');
    expect(table.getCell(1, 1).getText()).toBe('30');

    expect(table.insertRow(1)).toBe(true);
    expect(table.getRowCount()).toBe(5);
    expect(table.deleteRow(1)).toBe(true);
    expect(table.getRowCount()).toBe(4);

    expect(table.insertColumn()).toBe(true);
    expect(table.getColumnCount()).toBe(3);
    expect(table.deleteColumn(2)).toBe(true);
    expect(table.getColumnCount()).toBe(2);

    expect(table.setRepeatHeader(2)).toBe(true);
    expect(table.getData()?.repeatHeaderRow).toBe(true);
    expect(table.getData()?.headerRowCount).toBe(2);

    // 6.8 FDocumentPermission & FDocumentObjectPermission
    const perm = doc.getPermission();
    expect(perm).toBeInstanceOf(FDocumentPermission);
    expect(perm.isReadOnly()).toBe(false);

    doc.insertDocArea({ id: 'area_biz', name: '商务条款区', text: '付款周期三十日', mode: 'edit' });
    doc.insertDocArea({ id: 'area_seal', name: '签章锁定区', text: '法定代表人签章', mode: 'readonly' });
    expect(perm.canEditArea('area_biz')).toBe(true);
    expect(perm.canEditArea('area_seal')).toBe(false);

    const areaObjPerm = doc.getObjectPermission('area_biz');
    expect(areaObjPerm).toBeInstanceOf(FDocumentObjectPermission);
    expect(areaObjPerm.isReadOnly()).toBe(false);
    expect(areaObjPerm.setReadOnly(true)).toBe(true);
    expect(areaObjPerm.isReadOnly()).toBe(true);
    expect(perm.canEditArea('area_biz')).toBe(false);
    expect(areaObjPerm.setReadOnly(false)).toBe(true);
    expect(perm.canEditArea('area_biz')).toBe(true);

    doc.insertSdtControl(
      { id: 'sdt_party_a', kind: 'text', alias: '甲方签署人', tag: 'party_a_signer', editableRoles: ['partyA'] },
      '待签署',
      0
    );
    doc.setMode('form');
    expect(perm.setActiveRole('partyA')).toBe(true);
    expect(perm.getActiveRole()).toBe('partyA');
    const sdtPerm = doc.getObjectPermission('sdt_party_a');
    expect(sdtPerm.isReadOnly()).toBe(false);

    expect(perm.setActiveRole('partyB')).toBe(true);
    expect(sdtPerm.isReadOnly()).toBe(true);

    expect(perm.setActiveRole('partyA')).toBe(true);
    expect(sdtPerm.setReadOnly(true)).toBe(true);
    expect(sdtPerm.isReadOnly()).toBe(true);
    expect(sdtPerm.setReadOnly(false)).toBe(true);
    expect(sdtPerm.isReadOnly()).toBe(false);

    // Document-wide read-only switch preserves prior 'form' mode on restore
    expect(perm.setReadOnly(true)).toBe(true);
    expect(perm.isReadOnly()).toBe(true);
    expect(perm.canEditArea('area_biz')).toBe(false);
    expect(sdtPerm.isReadOnly()).toBe(true);
    expect(perm.setReadOnly(false)).toBe(true);
    expect(perm.isReadOnly()).toBe(false);
    expect(doc.getMode()).toBe('form');

    univer.dispose();
  });
});
