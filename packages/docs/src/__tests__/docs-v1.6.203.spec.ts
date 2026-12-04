import { inflateRawSync as nodeInflateRawSync } from 'node:zlib';
import { LocaleType, Tools, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  buildCode128BarcodeSvg,
  buildMedicalFormulaDataUri,
  buildMedicalFormulaSvg,
  buildQrCodeSvg,
  buildQrMatrix,
  buildStructuredDocData,
  computeSdtVisualStyle,
  diffDocSnapshots,
  exportBatchDocPdfBytes,
  exportBatchDocxFiles,
  exportDocHtmlString,
  exportDocToPdfBytes,
  exportDocxBytes,
  getDocumentStats,
  parseDocxBytesWithReport,
  readDocTemplateMetadataFromSnapshot,
  UniverDocsExtPlugin,
  validateDocForm,
} from '../index';

function extractStoreZipEntriesMap(zipBytes: Uint8Array): Map<string, Uint8Array> {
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
  const map = new Map<string, Uint8Array>();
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
    map.set(name, method === 8 ? new Uint8Array(nodeInflateRawSync(slice)) : slice);
    cd += 46 + nameLen + extraLen + commentLen;
  }
  return map;
}

function encodePdfUtf16BeHex(str: string): string {
  let hex = 'FEFF';
  for (let i = 0; i < str.length; i++) {
    hex += str.charCodeAt(i).toString(16).toUpperCase().padStart(4, '0');
  }
  return `<${hex}>`;
}

function createDocTestHost() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  return { univer, univerAPI };
}

describe('@yudaocode/univer-docs v1.6.203 deep enhancements', () => {
  it('1) builds 4 medical/scientific formula SVGs and embeds formula, syntax code block, QR/Code128 barcode & dateRange SDT with DOCX/HTML/PDF round-trip', async () => {
    // 1.1 All 4 medical & scientific formula SVG + data URI builders
    const dentalSvg = buildMedicalFormulaSvg({
      kind: 'dentalQuadrant',
      upperLeft: '87',
      upperRight: '6',
      lowerLeft: '5',
      lowerRight: '4',
    });
    expect(dentalSvg).toContain('<svg');
    expect(dentalSvg).toContain('data-formula-kind="dentalQuadrant"');
    expect(dentalSvg).toContain('>87<');
    expect(dentalSvg).toContain('>6<');
    expect(dentalSvg).toContain('>5<');
    expect(dentalSvg).toContain('>4<');
    expect(buildMedicalFormulaDataUri({ kind: 'dentalQuadrant' })).toMatch(
      /^data:image\/svg\+xml;base64,/
    );

    const menstrualSvg = buildMedicalFormulaSvg({
      kind: 'menstrualHistory',
      menarcheAge: 13,
      durationDays: '5-6',
      cycleDays: '28-30',
      lastPeriodOrMenopause: '2026-11-15',
    });
    expect(menstrualSvg).toContain('data-formula-kind="menstrualHistory"');
    expect(menstrualSvg).toContain('>13<');
    expect(menstrualSvg).toContain('>5-6<');
    expect(menstrualSvg).toContain('>28-30<');
    expect(menstrualSvg).toContain('>2026-11-15<');

    const acuitySvg = buildMedicalFormulaSvg({
      kind: 'visualAcuity',
      rightEye: '1.2',
      leftEye: '0.8',
      intraocularPressureRight: '15mmHg',
      intraocularPressureLeft: '16mmHg',
    });
    expect(acuitySvg).toContain('data-formula-kind="visualAcuity"');
    expect(acuitySvg).toContain('>OD<');
    expect(acuitySvg).toContain('>OS<');
    expect(acuitySvg).toContain('>1.2<');
    expect(acuitySvg).toContain('>16mmHg<');

    const pupilSvg = buildMedicalFormulaSvg({
      kind: 'pupilLightReflex',
      rightEye: '3.0mm',
      leftEye: '3.0mm',
      lightReflexRight: '灵敏(+)',
      lightReflexLeft: '灵敏(+)',
    });
    expect(pupilSvg).toContain('data-formula-kind="pupilLightReflex"');
    expect(pupilSvg).toContain('灵敏(+)');

    const fractionSvg = buildMedicalFormulaSvg({
      kind: 'mathFraction',
      prefix: 'BMI =',
      superscript: '2',
      subscript: 'k',
      numerator: 'Weight',
      denominator: 'Height²',
    });
    expect(fractionSvg).toContain('data-formula-kind="mathFraction"');
    expect(fractionSvg).toContain('>BMI =<');
    expect(fractionSvg).toContain('>Weight<');
    expect(fractionSvg).toContain('>Height²<');

    // 1.2 Pure-TS QR Matrix & Code128 barcode builders
    const qrMatrix = buildQrMatrix('HT-2026-8899');
    expect(qrMatrix.length).toBeGreaterThanOrEqual(21);
    expect(qrMatrix[0][0]).toBe(true); // Top-left finder corner
    expect(buildQrCodeSvg('HT-2026-8899', { label: '验真码' })).toContain('data-block-kind="qrcode"');
    expect(buildCode128BarcodeSvg('HT-2026-8899')).toContain('data-block-kind="barcode"');

    // 1.3 Live FEnterpriseDoc insertion of medical formula, code block, dataset-bound QR/barcode, and `dateRange` SDT
    const { univer, univerAPI } = createDocTestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-emr-contract',
        title: '专科病历与技术协议',
        paragraphs: [{ segments: ['口腔专科检查：'] }],
      })
    );

    expect(
      doc.insertMedicalFormula(
        {
          kind: 'dentalQuadrant',
          upperLeft: '87',
          upperRight: '6',
          lowerLeft: '5',
          lowerRight: '4',
        },
        undefined,
        'med_tooth_1'
      )
    ).toBe(true);

    // Re-edit existing medical formula block in-place
    expect(
      doc.insertMedicalFormula(
        {
          kind: 'dentalQuadrant',
          upperLeft: '8',
          upperRight: '67',
          lowerLeft: '5',
          lowerRight: '4',
        },
        undefined,
        'med_tooth_1'
      )
    ).toBe(true);
    expect(doc.getTemplateMetadata().medicalFormulas?.med_tooth_1?.spec.upperRight).toBe('67');

    // Insert syntax-highlighted code block
    expect(
      doc.insertCodeBlock("const signContract = (id: string) => id === 'HT-01'; // 验签", 'ts')
    ).toBe(true);
    expect(doc.save().body?.dataStream).toContain('// [TS]');
    expect(doc.save().body?.dataStream).toContain('signContract');
    expect(
      (doc.save().body?.textRuns ?? []).some(
        (r) => r.ts?.ff === 'Consolas' && r.ts?.bg?.rgb === '#f1f5f9'
      )
    ).toBe(true);

    // Insert dataset-bound QR block & verify live refresh on `fillDataset`
    expect(
      doc.insertBarcodeOrQrBlock(
        {
          kind: 'qrcode',
          bindingPath: 'contract.code',
          value: 'INIT-000',
          label: '合同核验码',
        },
        undefined,
        'qr_contract_1'
      )
    ).toBe(true);
    const beforeFillQrUri = (doc.save().drawings as Record<string, any>)?.qr_contract_1?.source;
    expect(doc.fillDataset({ contract: { code: 'HT-2026-9999' } })).toBe(true);
    const afterFillQrUri = (doc.save().drawings as Record<string, any>)?.qr_contract_1?.source;
    expect(afterFillQrUri).toMatch(/^data:image\/svg\+xml;base64,/);
    expect(afterFillQrUri).not.toBe(beforeFillQrUri);

    // Insert `dateRange` SDT control
    expect(
      doc.insertSdtControl(
        {
          id: 'sdt_period',
          kind: 'dateRange',
          alias: '合同有效期',
          tag: 'validPeriod',
          dateFormat: 'YYYY-MM-DD',
          required: true,
        },
        '2026-01-01~2027-01-01'
      )
    ).toBe(true);
    expect(doc.getFormValues().validPeriod).toBe('2026-01-01 至 2027-01-01');
    expect(doc.save().body?.dataStream).toContain('2026-01-01 至 2027-01-01');

    // Invalid dateRange (end < start) triggers form validation issue
    expect(doc.updateSdtValue('sdt_period', '2028-05-01 至 2027-01-01')).toBe(true);
    expect(doc.validateForm().valid).toBe(false);
    expect(doc.validateForm().issues.some((i) => i.controlId === 'sdt_period')).toBe(true);
    expect(doc.updateSdtValue('sdt_period', '2026-01-01 至 2027-01-01')).toBe(true);
    expect(doc.validateForm().valid).toBe(true);

    // Export to HTML, PDF, and DOCX (and verify DOCX round-trip preserves SVG drawings + formula metadata)
    const html = await doc.exportHtml();
    expect(html).toContain('class="yudao-doc-inline-drawing"');
    expect(html).toContain('data-block-id="med_tooth_1"');
    expect(html).toContain('class="yudao-doc-code-line"');

    const pdfBytes = await doc.exportPdf(undefined, { target: 'browser' });
    const pdfStr = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfStr.startsWith('%PDF-1.4')).toBe(true);
    expect(pdfStr).toContain('(67) Tj');

    const docxBytes = await doc.exportDocx(undefined, { target: 'browser' });
    const zipMap = extractStoreZipEntriesMap(docxBytes);
    const docXml = new TextDecoder().decode(zipMap.get('word/document.xml')!);
    expect(docXml).toContain('<w:drawing>');
    expect(docXml).toContain('name="med_tooth_1"');
    expect(docXml).toContain('<w:pBdr>');
    expect(Array.from(zipMap.keys()).some((k) => k.startsWith('word/media/') && k.endsWith('.svg'))).toBe(true);

    const reimported = await parseDocxBytesWithReport(docxBytes, 'Reimported EMR');
    expect(Object.keys(reimported.documentData.drawings ?? {})).toContain('med_tooth_1');
    const reMeta = readDocTemplateMetadataFromSnapshot(reimported.documentData);
    expect(reMeta.medicalFormulas?.med_tooth_1?.spec.kind).toBe('dentalQuadrant');

    univer.dispose();
  });

  it('2) honors SDT visualChrome (highlight | underline | brackets | clean), prefix/postfix affixes, and Chinese format validators', () => {
    const underlineStyle = computeSdtVisualStyle('text', 'sdtLocked', false, false, undefined, 'underline');
    expect(underlineStyle.bg).toBeUndefined();
    expect(underlineStyle.ul?.s).toBe(1);

    const cleanStyle = computeSdtVisualStyle('text', 'sdtLocked', false, false, undefined, 'clean');
    expect(cleanStyle.bg).toBeUndefined();
    expect(cleanStyle.ul).toBeUndefined();

    const docSnap = buildStructuredDocData({
      id: 'doc-chrome-validators',
      title: '格式校验与外观合同',
      paragraphs: [
        {
          segments: [
            '甲方名称：',
            {
              sdt: {
                id: 'c_party_a',
                kind: 'text',
                alias: '甲方名称',
                tag: 'partyAName',
                visualChrome: 'underline',
                required: true,
              },
              value: '上海智造科技有限公司',
            },
            ' 签约金额：',
            {
              sdt: {
                id: 'c_amount',
                kind: 'number',
                alias: '签约金额',
                tag: 'amount',
                visualChrome: 'brackets',
                prefix: '【¥',
                postfix: '元】',
              },
              value: '58000',
            },
            ' 证书编号：',
            {
              sdt: {
                id: 'c_clean_no',
                kind: 'text',
                alias: '证书编号',
                tag: 'certNo',
                visualChrome: 'clean',
              },
              value: 'CERT-2026-01',
            },
          ],
        },
        {
          segments: [
            '身份证：',
            {
              sdt: {
                id: 'v_idcard',
                kind: 'text',
                alias: '法人身份证',
                tag: 'idCard',
                validatorPreset: 'idCard',
              },
              value: '12345',
            },
            ' 手机：',
            {
              sdt: {
                id: 'v_mobile',
                kind: 'text',
                alias: '联系手机',
                tag: 'mobile',
                validatorPreset: 'mobile',
              },
              value: '12345678901',
            },
            ' 信用代码：',
            {
              sdt: {
                id: 'v_credit',
                kind: 'text',
                alias: '统一社会信用代码',
                tag: 'creditCode',
                validatorPreset: 'creditCode',
              },
              value: 'INVALID',
            },
            ' 邮箱：',
            {
              sdt: {
                id: 'v_email',
                kind: 'text',
                alias: '联系邮箱',
                tag: 'email',
                validatorPreset: 'email',
              },
              value: 'not-an-email',
            },
            ' 邮编：',
            {
              sdt: {
                id: 'v_zip',
                kind: 'text',
                alias: '邮政编码',
                tag: 'postalCode',
                validatorPreset: 'postalCode',
              },
              value: '2001',
            },
            ' 合同号：',
            {
              sdt: {
                id: 'v_regex',
                kind: 'text',
                alias: '标准合同号',
                tag: 'contractCode',
                validatorPreset: 'regex',
                validatorPattern: '^HT-\\d{4}-\\d{3}$',
                validatorMessage: '合同号须符合 HT-年份-三位序号',
              },
              value: 'BAD-001',
            },
          ],
        },
      ],
    });

    // Prefix/postfix renders in body stream while semantic form value stays clean
    expect(docSnap.body?.dataStream).toContain('【¥58000元】');
    const badValidation = validateDocForm(docSnap);
    expect(badValidation.values.amount).toBe('58000');
    expect(badValidation.valid).toBe(false);
    expect(badValidation.issues.length).toBe(6);
    expect(badValidation.issues.some((i) => i.message === '合同号须符合 HT-年份-三位序号')).toBe(true);

    // Export HTML, DOCX, and PDF and verify visualChrome rendering
    const html = exportDocHtmlString(docSnap);
    expect(html).toContain('data-sdt-chrome="underline"');
    expect(html).toContain('border-bottom:1px solid #0f172a');
    expect(html).toContain('data-sdt-chrome="clean"');

    const docxBytes = exportDocxBytes(docSnap);
    const docXml = new TextDecoder().decode(extractStoreZipEntriesMap(docxBytes).get('word/document.xml')!);
    expect(docXml).toContain('<w:u w:val="single"/>');

    const pdfStr = new TextDecoder('latin1').decode(exportDocToPdfBytes(docSnap));
    expect(pdfStr.startsWith('%PDF-1.4')).toBe(true);

    // Fill valid Chinese format values and verify `validateDocForm` passes 100%
    const { univer, univerAPI } = createDocTestHost();
    const liveDoc = univerAPI.createEnterpriseDoc(docSnap);
    expect(liveDoc.updateSdtValue('v_idcard', '11010119900307881X')).toBe(true);
    expect(liveDoc.updateSdtValue('v_mobile', '13812345678')).toBe(true);
    expect(liveDoc.updateSdtValue('v_credit', '91310000MA1K3B0B3A')).toBe(true);
    expect(liveDoc.updateSdtValue('v_email', 'contract@company.cn')).toBe(true);
    expect(liveDoc.updateSdtValue('v_zip', '200120')).toBe(true);
    expect(liveDoc.updateSdtValue('v_regex', 'HT-2026-009')).toBe(true);
    expect(liveDoc.validateForm().valid).toBe(true);
    expect(liveDoc.validateForm().issues).toHaveLength(0);
    univer.dispose();
  });

  it('3) enforces role-scoped multi-party co-signing (editableRoles + activeRole), getDocumentStats, and diffDocSnapshots', () => {
    const { univer, univerAPI } = createDocTestHost();
    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'doc-cosign',
        title: '甲乙双方协同签署协议',
        blocks: [
          {
            kind: 'paragraph',
            segments: [
              '甲方签章人：',
              {
                sdt: {
                  id: 'ctrl_party_a',
                  kind: 'text',
                  alias: '甲方代表',
                  tag: 'partyASigner',
                  required: true,
                  editableRoles: ['partyA'],
                },
              },
              ' 乙方签章人：',
              {
                sdt: {
                  id: 'ctrl_party_b',
                  kind: 'text',
                  alias: '乙方代表',
                  tag: 'partyBSigner',
                  required: true,
                  editableRoles: ['partyB'],
                },
              },
              ' 签署地点：',
              {
                sdt: {
                  id: 'ctrl_common_city',
                  kind: 'text',
                  alias: '签署城市',
                  tag: 'signCity',
                },
                value: '上海',
              },
            ],
          },
          {
            kind: 'table',
            rows: [
              ['款项阶段', '比例'],
              ['首付款', '50%'],
            ],
          },
        ],
      })
    );

    const baselineSnap = Tools.deepClone(doc.save());

    // Initial stats: 2 required SDTs, 0 filled -> completionRate = 0
    const initialStats = doc.getStats();
    expect(initialStats.tableCount).toBe(1);
    expect(initialStats.sdtTotalCount).toBe(3);
    expect(initialStats.sdtRequiredCount).toBe(2);
    expect(initialStats.sdtFilledRequiredCount).toBe(0);
    expect(initialStats.completionRate).toBe(0);
    expect(initialStats.cjkCharCount).toBeGreaterThan(10);
    expect(initialStats.wordCount).toBeGreaterThanOrEqual(initialStats.cjkCharCount);

    // Switch to `'form'` mode + `'partyA'` active role
    expect(doc.setMode('form')).toBe(true);
    expect(doc.setActiveRole('partyA')).toBe(true);
    expect(doc.getActiveRole()).toBe('partyA');

    // Party A CAN edit Party A field & unrestricted shared field, CANNOT edit Party B field
    expect(doc.updateSdtValue('ctrl_party_a', '张甲')).toBe(true);
    expect(doc.updateSdtValue('ctrl_party_b', '张甲越权代签')).toBe(false);
    expect(doc.updateSdtValue('ctrl_common_city', '北京')).toBe(true);
    expect(doc.getFormValues().partyBSigner).toBe('');

    const midStats = getDocumentStats(doc.save());
    expect(midStats.sdtFilledRequiredCount).toBe(1);
    expect(midStats.completionRate).toBe(0.5);

    // Switch active role to `'partyB'`: Party B CAN edit Party B field, CANNOT overwrite Party A field
    expect(doc.setActiveRole('partyB')).toBe(true);
    expect(doc.updateSdtValue('ctrl_party_a', '李乙越权篡改')).toBe(false);
    expect(doc.updateSdtValue('ctrl_party_b', '李乙')).toBe(true);
    expect(doc.getFormValues().partyASigner).toBe('张甲');
    expect(doc.getFormValues().partyBSigner).toBe('李乙');

    const doneStats = doc.getStats();
    expect(doneStats.sdtFilledRequiredCount).toBe(2);
    expect(doneStats.completionRate).toBe(1);

    // Verify `diffDocSnapshots` & `doc.diffWith`
    const diff = diffDocSnapshots(baselineSnap, doc.save());
    expect(diff.textChanged).toBe(true);
    expect(diff.fieldDiffs).toEqual([
      {
        key: 'partyASigner',
        alias: '甲方代表',
        beforeValue: '',
        afterValue: '张甲',
      },
      {
        key: 'partyBSigner',
        alias: '乙方代表',
        beforeValue: '',
        afterValue: '李乙',
      },
      {
        key: 'signCity',
        alias: '签署城市',
        beforeValue: '上海',
        afterValue: '北京',
      },
    ]);
    expect(diff.addedLength).toBeGreaterThan(0);
    expect(diff.removedLength).toBeGreaterThan(0);

    const reverseViaFacade = doc.diffWith(baselineSnap);
    expect(reverseViaFacade.fieldDiffs).toHaveLength(3);
    expect(reverseViaFacade.fieldDiffs[0]).toMatchObject({
      key: 'partyASigner',
      beforeValue: '张甲',
      afterValue: '',
    });

    univer.dispose();
  });

  it('4) supports pre-printed certificate printFieldsOnly mode and batch multi-record PDF & DOCX mail-merge export', async () => {
    const certTemplate = buildStructuredDocData({
      id: 'tpl-certificate',
      title: '荣誉证书套打模板',
      paragraphs: [
        {
          segments: [
            '兹授予 ',
            {
              sdt: {
                id: 'sdt_winner',
                kind: 'text',
                alias: '获奖人',
                tag: 'winnerName',
                bindingPath: 'winnerName',
                required: true,
              },
            },
            ' 同志荣获 ${awardYear} 年度优秀技术标兵称号。',
          ],
        },
      ],
    });

    const recordOne = { winnerName: '王晓明', awardYear: '2026' };

    // 4.1 Compare normal PDF vs `printFieldsOnly: true` PDF
    const fullPdfStr = new TextDecoder('latin1').decode(
      exportDocToPdfBytes(certTemplate, { data: recordOne })
    );
    const fieldsOnlyPdfStr = new TextDecoder('latin1').decode(
      exportDocToPdfBytes(certTemplate, { data: recordOne, printFieldsOnly: true })
    );

    const boilerplateHex = encodePdfUtf16BeHex('兹授予');
    const winnerHex = encodePdfUtf16BeHex('王晓明');
    expect(fullPdfStr).toContain(boilerplateHex);
    expect(fullPdfStr).toContain(winnerHex);
    // In `printFieldsOnly`, static boilerplate is omitted while filled SDT & `${awardYear}` remain at exact X/Y coordinates!
    expect(fieldsOnlyPdfStr).not.toContain(boilerplateHex);
    expect(fieldsOnlyPdfStr).toContain(winnerHex);
    expect(fieldsOnlyPdfStr).toContain('(2026) Tj');

    const extractWinnerTdCoord = (pdf: string) => {
      const re = new RegExp(`([\\d.]+\\s+[\\d.]+)\\s+Td\\s+${winnerHex}`);
      return pdf.match(re)?.[1] ?? null;
    };
    expect(extractWinnerTdCoord(fullPdfStr)).not.toBeNull();
    expect(extractWinnerTdCoord(fieldsOnlyPdfStr)).toBe(extractWinnerTdCoord(fullPdfStr));

    // HTML `printFieldsOnly` hides static boilerplate via `visibility:hidden` while keeping field text visible
    const fieldsOnlyHtml = exportDocHtmlString(certTemplate, recordOne, { printFieldsOnly: true });
    expect(fieldsOnlyHtml).toContain('data-print-fields-only="true"');
    expect(fieldsOnlyHtml).toContain('class="yudao-print-boilerplate"');
    expect(fieldsOnlyHtml).toContain('visibility:hidden');
    expect(fieldsOnlyHtml).toContain('王晓明');

    // 4.2 Batch mail-merge PDF & DOCX across multiple records (with table loops, visibleIf, computedExpr & table formulas)
    const { univer, univerAPI } = createDocTestHost();
    const batchTemplate = buildStructuredDocData({
      id: 'tpl-batch-merge',
      title: '批量结算通知书',
      blocks: [
        {
          kind: 'paragraph',
          segments: [
            '客户名称：',
            {
              sdt: {
                id: 'b_customer',
                kind: 'text',
                alias: '客户名称',
                tag: 'customer',
                bindingPath: 'customer',
              },
            },
            ' 结算总额大写：',
            {
              sdt: {
                id: 'b_upper_total',
                kind: 'text',
                alias: '大写金额',
                tag: 'upperTotal',
                computedExpr: '=CNMONEY(orderAmount)',
              },
            },
            ' ',
            {
              sdt: {
                id: 'b_vip_clause',
                kind: 'text',
                alias: '大客户专享条款',
                tag: 'vipNote',
                visibleIf: 'orderAmount>=10000',
              },
              value: '【尊享绿色通道】',
            },
          ],
        },
        {
          kind: 'table',
          tableId: 'tbl_items',
          repeatHeaderRow: true,
          rows: [
            ['序号', '品名', '金额'],
            ['#{items._index}', '#{items.name}', '#{items.price}'],
            ['合计', '-', '=SUM(ABOVE)'],
          ],
          rowLoop: {
            rowIndex: 1,
            listKey: 'items',
            repeatHeaderRow: true,
          },
        },
      ],
    });

    const batchDoc = univerAPI.createEnterpriseDoc(batchTemplate);
    const records = [
      {
        customer: '华东智造集团',
        orderAmount: 12000,
        items: [
          { name: '工业网关', price: 7000 },
          { name: '边缘服务器', price: 5000 },
        ],
      },
      {
        customer: '华南科创中心',
        orderAmount: 3500,
        items: [{ name: '传感器套件', price: 3500 }],
      },
      {
        customer: '西部能源公司',
        orderAmount: 20800,
        items: [{ name: '巡检终端', price: 20800 }],
      },
    ];

    const mergedPdfBytes = await batchDoc.exportBatchPdf(records, {
      straddleSealText: '结算专用章',
      redHeaderText: '年度结算通知书',
    });
    const mergedPdfText = new TextDecoder('latin1').decode(mergedPdfBytes);
    expect(mergedPdfText.startsWith('%PDF-1.4')).toBe(true);
    expect(mergedPdfText).toContain('/Type /Pages /Count 3');
    expect(mergedPdfText).toContain(encodePdfUtf16BeHex('华东智造集团'));
    expect(mergedPdfText).toContain(encodePdfUtf16BeHex('华南科创中心'));
    expect(mergedPdfText).toContain(encodePdfUtf16BeHex('西部能源公司'));
    expect(mergedPdfText).toContain(encodePdfUtf16BeHex('壹万贰仟元整'));
    expect(mergedPdfText).toContain('(12000) Tj');
    expect(mergedPdfText).toContain('% StraddleSeal slice [0/1, 1/1]');
    expect(mergedPdfText).toContain('(Page 1 / 1) Tj');

    // Also verify direct utility `exportBatchDocPdfBytes` & `exportBatchDocxFiles`
    expect(exportBatchDocPdfBytes(batchTemplate, records).byteLength).toBeGreaterThan(500);
    const docxFiles = await batchDoc.exportBatchDocx(records, '结算单_${customer}_${_index}.docx');
    expect(docxFiles).toHaveLength(3);
    expect(docxFiles[0].fileName).toBe('结算单_华东智造集团_1.docx');
    expect(docxFiles[1].fileName).toBe('结算单_华南科创中心_2.docx');
    expect(docxFiles[2].fileName).toBe('结算单_西部能源公司_3.docx');

    const parsedFirst = await parseDocxBytesWithReport(docxFiles[0].bytes);
    expect(parsedFirst.documentData.body?.dataStream).toContain('华东智造集团');
    expect(parsedFirst.documentData.body?.dataStream).toContain('壹万贰仟元整');
    expect(parsedFirst.documentData.body?.dataStream).toContain('【尊享绿色通道】');
    expect(parsedFirst.documentData.body?.dataStream).toContain('12000');

    const parsedSecond = await parseDocxBytesWithReport(docxFiles[1].bytes);
    expect(parsedSecond.documentData.body?.dataStream).toContain('华南科创中心');
    // `orderAmount: 3500 < 10000` => `visibleIf` pruned `【尊享绿色通道】`!
    expect(parsedSecond.documentData.body?.dataStream).not.toContain('【尊享绿色通道】');
    expect(exportBatchDocxFiles(batchTemplate, records)).toHaveLength(3);

    univer.dispose();
  });
});
