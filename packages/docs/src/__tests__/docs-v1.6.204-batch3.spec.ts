import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { ICommandService, LocaleType, RedoCommand, UndoCommand, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { describe, expect, it } from 'vitest';
import '../facade';
import {
  buildStructuredDocData,
  clearRegisteredDocMacros,
  type DocSeparatorDashStyle,
  exportDocToPdfBytes,
  exportDocxBytes,
  isOffsetReadonlyByArea,
  MAX_CASCADE_ITERATIONS,
  parseDocxBytesWithReport,
  renderStructuredDocHtml,
  renderStyledSeparatorSvg,
  UniverDocsExtPlugin,
} from '../index';

function createTestDocEnv() {
  const univer = new Univer({ locale: LocaleType.ZH_CN });
  univer.registerPlugin(UniverRenderEnginePlugin);
  univer.registerPlugin(UniverDocsPlugin);
  univer.registerPlugin(UniverDocsExtPlugin);
  const univerAPI = FUniver.newAPI(univer);
  const commandService = univer.__getInjector().get(ICommandService);
  return { univer, univerAPI, commandService };
}

describe('@yudaocode/univer-docs v1.6.204 Batch 3: Sub-Regions, Badges, Cascade Engine & Particles', () => {
  it('1) supports Named Document Sub-Regions (insertDocArea, getDocAreaValue, setDocAreaValue shifting downstream blocks/tables/SDTs/areas, hide/restore, deletable guard, isOffsetReadonlyByArea, and .docx/HTML/PDF export)', async () => {
    const { univer, univerAPI, commandService } = createTestDocEnv();

    const initialData = buildStructuredDocData({
      id: 'batch3-area-doc',
      title: '分区域协同签署合同',
      blocks: [
        {
          kind: 'paragraph',
          segments: [{ text: '第一章 总则说明', style: { bl: 1, fs: 15 } }],
        },
        {
          kind: 'table',
          tableId: 'tbl_downstream',
          rows: [
            ['科目', '金额'],
            ['技术服务费', '120000'],
          ],
        },
        {
          kind: 'paragraph',
          segments: [
            '尾部签署人：',
            {
              sdt: {
                id: 'sdt_tail_signer',
                kind: 'text',
                alias: '签署代表',
                tag: 'tailSigner',
                lock: 'sdtLocked',
              },
              value: '王总监',
            },
          ],
        },
      ],
    });

    const doc = univerAPI.createEnterpriseDoc(initialData);

    // Insert Area 1 BEFORE the table (right after paragraph 0)
    const p0End = doc.save().body!.paragraphs![0].startIndex;
    const area1 = doc.insertDocArea(
      {
        id: 'area_clause_a',
        name: '甲方核心条款区',
        text: '原始单行条款内容',
        mode: 'edit',
        backgroundColor: '#F3F5FF',
        borderColor: '#2C53F1',
        deletable: false,
      },
      p0End
    );
    expect(area1).not.toBeNull();
    expect(area1?.id).toBe('area_clause_a');
    expect(area1?.startParagraphIndex).toBe(1);
    expect(area1?.endParagraphIndex).toBe(1);

    // Insert Area 2 at the end of the document and place an SDT control + inline badge inside it
    const area2 = doc.insertDocArea({
      id: 'area_form_b',
      name: '乙方填表签署区',
      text: '乙方承诺函：',
      mode: 'form',
      backgroundColor: '#F9FAFB',
      borderColor: '#D2DAFA',
      deletable: true,
    });
    expect(area2).not.toBeNull();

    const area2SpanEnd = doc.getDocAreas().find((a) => a.id === 'area_form_b')!.endIndex!;
    doc.insertSdtControl(
      {
        id: 'sdt_party_b_name',
        kind: 'text',
        alias: '乙方全称',
        tag: 'partyBName',
        lock: 'sdtLocked',
      },
      '远航智能科技有限公司',
      area2SpanEnd
    );

    // Also insert a downstream customBlock (inline label badge) after Area 1 to verify customBlocks shift
    const tailSdtBefore = doc.getSdtControls().find((c) => c.id === 'sdt_tail_signer')!;
    const inlineBadge = doc.insertDocLabelBadge(
      { id: 'lbl_shift_probe', text: '待归档', tone: 'neutral' },
      tailSdtBefore.startIndex
    );
    expect(inlineBadge).not.toBeNull();

    // Verify `getDocAreaValue` extracts pure region text, paragraphs, and scoped `sdtValues`
    const val1Before = doc.getDocAreaValue('area_clause_a');
    expect(val1Before).toEqual({
      id: 'area_clause_a',
      name: '甲方核心条款区',
      text: '原始单行条款内容',
      paragraphs: ['原始单行条款内容'],
      sdtValues: {},
    });

    const val2Before = doc.getDocAreaValue('area_form_b');
    expect(val2Before?.sdtValues).toEqual({
      partyBName: '远航智能科技有限公司',
    });
    expect(val2Before?.sdtValues.tailSigner).toBeUndefined();

    // Capture downstream offsets BEFORE `setDocAreaValue` expands Area 1 from 1 paragraph to 3 paragraphs
    const snapBefore = doc.save();
    const tblBefore = snapBefore.body!.tables![0];
    const blkBefore = snapBefore.body!.customBlocks!.find((b) => b.blockId === 'lbl_shift_probe')!;
    const tailCtrlBefore = doc.getSdtControls().find((c) => c.id === 'sdt_tail_signer')!;
    const area2Before = doc.getDocAreas().find((a) => a.id === 'area_form_b')!;

    const newArea1Text = '第一款：知识产权归甲方所有\n第二款：保密期限为五年\n第三款：违约赔偿按实际损失计算';
    const oldStreamSliceLen = '原始单行条款内容\r'.length;
    const newStreamSliceLen = `${newArea1Text.replace(/\n/g, '\r')}\r`.length;
    const expectedCharDelta = newStreamSliceLen - oldStreamSliceLen;

    expect(doc.setDocAreaValue('area_clause_a', newArea1Text)).toBe(true);

    const snapAfter = doc.save();
    const tblAfter = snapAfter.body!.tables![0];
    const blkAfter = snapAfter.body!.customBlocks!.find((b) => b.blockId === 'lbl_shift_probe')!;
    const tailCtrlAfter = doc.getSdtControls().find((c) => c.id === 'sdt_tail_signer')!;
    const area2After = doc.getDocAreas().find((a) => a.id === 'area_form_b')!;

    // Downstream table, customBlock, SDT customRange, and downstream Area 2 all shifted accurately!
    expect(tblAfter.startIndex).toBe(tblBefore.startIndex + expectedCharDelta);
    expect(tblAfter.endIndex).toBe(tblBefore.endIndex + expectedCharDelta);
    expect(blkAfter.startIndex).toBe(blkBefore.startIndex + expectedCharDelta);
    expect(tailCtrlAfter.startIndex).toBe(tailCtrlBefore.startIndex + expectedCharDelta);
    expect(tailCtrlAfter.value).toBe('王总监');
    expect(area2After.startParagraphIndex).toBe(area2Before.startParagraphIndex + 2);
    expect(area2After.endParagraphIndex).toBe(area2Before.endParagraphIndex + 2);
    expect(doc.getDocAreaValue('area_clause_a')?.paragraphs).toEqual([
      '第一款：知识产权归甲方所有',
      '第二款：保密期限为五年',
      '第三款：违约赔偿按实际损失计算',
    ]);

    // Verify `isOffsetReadonlyByArea` across `'edit'`, `'form'`, and `'readonly'`
    const liveArea1 = doc.getDocAreas().find((a) => a.id === 'area_clause_a')!;
    const liveArea2 = doc.getDocAreas().find((a) => a.id === 'area_form_b')!;
    const partyBCtrl = doc.getSdtControls().find((c) => c.id === 'sdt_party_b_name')!;

    // Area 1 (`mode === 'edit'`): editable everywhere inside Area 1
    expect(isOffsetReadonlyByArea(doc.save(), liveArea1.startIndex!, 'design')).toBe(false);

    // Area 2 (`mode === 'form'`): boilerplate outside SDT is readonly (`true`), inside SDT is editable (`false`)!
    expect(isOffsetReadonlyByArea(doc.save(), liveArea2.startIndex!, 'design')).toBe(true);
    expect(isOffsetReadonlyByArea(doc.save(), partyBCtrl.startIndex, 'design')).toBe(false);
    expect(doc.updateSdtValue('sdt_party_b_name', '深蓝数智集团股份有限公司')).toBe(true);

    // Switch Area 2 to `'readonly'`: even SDT inside Area 2 becomes readonly (`true`) and blocks non-forced updates!
    expect(doc.setDocAreaProperties('area_form_b', { mode: 'readonly' })).toBe(true);
    expect(isOffsetReadonlyByArea(doc.save(), partyBCtrl.startIndex, 'design')).toBe(true);
    expect(doc.updateSdtValue('sdt_party_b_name', '非法篡改名称')).toBe(false);
    expect(doc.getDocAreaValue('area_form_b')?.sdtValues.partyBName).toBe('深蓝数智集团股份有限公司');

    // Restore Area 2 back to `'form'` and verify lossless `hide: true` -> `hide: false`
    doc.setDocAreaProperties('area_form_b', { mode: 'form' });
    expect(doc.setDocAreaProperties('area_form_b', { hide: true })).toBe(true);
    expect(doc.save().body!.dataStream).not.toContain('深蓝数智集团股份有限公司');
    // Cached value is still inspectable while hidden
    expect(doc.getDocAreaValue('area_form_b')?.sdtValues.partyBName).toBe('深蓝数智集团股份有限公司');

    expect(doc.setDocAreaProperties('area_form_b', { hide: false })).toBe(true);
    expect(doc.save().body!.dataStream).toContain('深蓝数智集团股份有限公司');
    expect(doc.getSdtControls().find((c) => c.id === 'sdt_party_b_name')?.value).toBe(
      '深蓝数智集团股份有限公司'
    );

    // `deleteDocArea` respects `deletable === false` unless `force: true`
    expect(doc.deleteDocArea('area_clause_a')).toBe(false);
    expect(doc.getDocAreas().some((a) => a.id === 'area_clause_a')).toBe(true);

    // Export HTML (`<section data-doc-area-id="...">`), PDF (`% DocArea:...`), and `.docx` round-trip
    const html = await doc.exportHtml();
    expect(html).toContain('<section class="yudao-doc-area" data-doc-area-id="area_clause_a"');
    expect(html).toContain('data-doc-area-id="area_form_b"');

    const pdfBytes = exportDocToPdfBytes(doc.save());
    const pdfText = new TextDecoder('latin1').decode(pdfBytes);
    expect(pdfText).toContain('% DocArea:area_clause_a:edit');
    expect(pdfText).toContain('% DocArea:area_form_b:form');

    const docxBytes = await doc.exportDocx();
    const reimported = await parseDocxBytesWithReport(docxBytes, 'Area Roundtrip');
    expect(reimported.documentData.body?.dataStream).toContain('第二款：保密期限为五年');
    const reimportedDoc = univerAPI.createEnterpriseDoc(reimported.documentData);
    expect(reimportedDoc.getDocAreas().map((a) => a.id)).toEqual(['area_clause_a', 'area_form_b']);

    // Forced deletion + Undo / Redo verification
    expect(doc.deleteDocArea('area_clause_a', { force: true })).toBe(true);
    expect(doc.getDocAreas().some((a) => a.id === 'area_clause_a')).toBe(false);
    commandService.syncExecuteCommand(UndoCommand.id);
    expect(doc.getDocAreas().some((a) => a.id === 'area_clause_a')).toBe(true);
    commandService.syncExecuteCommand(RedoCommand.id);
    expect(doc.getDocAreas().some((a) => a.id === 'area_clause_a')).toBe(false);

    univer.dispose();
  });

  it('2) supports Document/Area Corner Badges (setDocMainBadge, setDocAreaBadge) & Inline Pill Labels (insertDocLabelBadge) with HTML, PDF, and .docx round-trip', async () => {
    const { univer, univerAPI } = createTestDocEnv();

    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'batch3-badge-doc',
        title: '合同状态角标与标签测试',
        paragraphs: [{ segments: ['合同审批状态：'] }],
      })
    );

    const area = doc.insertDocArea({
      id: 'area_audit',
      name: '合规审查区',
      text: '已完成主体资信与履约能力核查。',
      mode: 'readonly',
    });
    expect(area).not.toBeNull();

    expect(
      doc.setDocMainBadge({
        text: '绝密 · 核心采购',
        color: '#2C53F1',
        backgroundColor: '#F3F5FF',
        topPt: 16,
      })
    ).toBe(true);
    expect(doc.getDocMainBadge()?.text).toBe('绝密 · 核心采购');

    expect(
      doc.setDocAreaBadge('area_audit', {
        text: '法务已审',
        color: '#31363F',
        backgroundColor: '#EEEFF1',
      })
    ).toBe(true);
    expect(doc.getDocAreaBadge('area_audit')?.text).toBe('法务已审');

    const b1 = doc.insertDocLabelBadge({
      id: 'lbl_approved',
      text: '风控通过',
      tone: 'primary',
    });
    const b2 = doc.insertDocLabelBadge({
      id: 'lbl_archived',
      text: '待双章归档',
      tone: 'neutral',
    });
    expect(b1?.id).toBe('lbl_approved');
    expect(b2?.id).toBe('lbl_archived');
    expect(doc.getDocLabelBadges().map((b) => b.text)).toEqual(['风控通过', '待双章归档']);

    // HTML verification
    const html = renderStructuredDocHtml(doc.save());
    expect(html).toContain('data-doc-main-badge="true"');
    expect(html).toContain('绝密 · 核心采购');
    expect(html).toContain('data-doc-area-badge="area_audit"');
    expect(html).toContain('data-label-badge-id="lbl_approved"');
    expect(html).toContain('风控通过');

    // Vector PDF verification
    const pdfStr = new TextDecoder('latin1').decode(exportDocToPdfBytes(doc.save()));
    expect(pdfStr).toContain('% DocMainBadge');
    expect(pdfStr).toContain('% DocAreaBadge:area_audit');
    expect(pdfStr).toContain('% LabelBadge:lbl_approved:primary');

    // `.docx` round-trip verification
    const docxBytes = exportDocxBytes(doc.save());
    const parsed = await parseDocxBytesWithReport(docxBytes, 'Badges Roundtrip');
    const restoredDoc = univerAPI.createEnterpriseDoc(parsed.documentData);
    expect(restoredDoc.getDocMainBadge()?.text).toBe('绝密 · 核心采购');
    expect(restoredDoc.getDocAreaBadge('area_audit')?.text).toBe('法务已审');
    expect(restoredDoc.getDocLabelBadges().map((b) => b.id)).toEqual([
      'lbl_approved',
      'lbl_archived',
    ]);

    // Remove inline pill badge & clear main badge
    expect(doc.removeDocLabelBadge('lbl_approved')).toBe(true);
    expect(doc.getDocLabelBadges().map((b) => b.id)).toEqual(['lbl_archived']);
    expect(doc.setDocMainBadge(null)).toBe(true);
    expect(doc.getDocMainBadge()).toBeNull();

    univer.dispose();
  });

  it('3) supports Declarative Control Cascade Engine (conceptId multi-target effects, baseline restoration, MAX_CASCADE_ITERATIONS guard) + multi-level cascader SDT', async () => {
    const { univer, univerAPI } = createTestDocEnv();

    const cascaderTree = [
      {
        label: '一级采购类',
        value: 'cat_purchase',
        children: [
          {
            label: '跨境供应链',
            value: 'sub_cross_border',
            children: [
              { label: '精密光学设备', value: 'item_optics' },
              { label: '工业控制器', value: 'item_plc' },
            ],
          },
        ],
      },
      {
        label: '一级服务类',
        value: 'cat_service',
        children: [
          {
            label: '国内驻场研发',
            value: 'sub_onsite',
            children: [{ label: '架构咨询', value: 'item_arch' }],
          },
        ],
      },
    ];

    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'batch3-cascade-doc',
        title: '跨境采购联动校验合同',
        paragraphs: [
          {
            segments: [
              '采购类型：',
              {
                sdt: {
                  id: 'sdt_contract_type',
                  kind: 'dropDownList',
                  alias: '合同类型',
                  tag: 'contractType',
                  lock: 'sdtLocked',
                  listItems: [
                    { displayText: '国内采购', value: '国内采购' },
                    { displayText: '跨境采购', value: '跨境采购' },
                  ],
                },
                value: '国内采购',
              },
              '  合同金额：',
              {
                sdt: {
                  id: 'sdt_amount',
                  kind: 'number',
                  alias: '合同金额',
                  tag: 'amount',
                  lock: 'sdtLocked',
                },
                value: '200000',
              },
            ],
          },
          {
            segments: [
              '海关报关单号：',
              {
                sdt: {
                  id: 'sdt_tax_customs',
                  kind: 'text',
                  alias: '报关单号',
                  tag: 'customsNo',
                  conceptId: 'taxClause',
                  required: false,
                  lock: 'unlocked',
                  deletable: true,
                },
              },
              '  跨境完税凭证：',
              {
                sdt: {
                  id: 'sdt_tax_cert',
                  kind: 'text',
                  alias: '完税凭证号',
                  tag: 'taxCertNo',
                  conceptId: 'taxClause',
                  required: false,
                  lock: 'unlocked',
                  deletable: true,
                },
              },
              '  国内简易备注：',
              {
                sdt: {
                  id: 'sdt_domestic_note',
                  kind: 'text',
                  alias: '国内备注',
                  tag: 'domesticNote',
                  required: false,
                  lock: 'unlocked',
                },
                value: '普通增值税专票结算',
              },
            ],
          },
          {
            segments: [
              '三级科目选择：',
              {
                sdt: {
                  id: 'sdt_subject_cascader',
                  kind: 'cascader',
                  alias: '采购科目',
                  tag: 'subjectCategory',
                  lock: 'sdtLocked',
                  cascaderOptions: cascaderTree,
                },
                value: 'cat_purchase / sub_cross_border / item_optics',
              },
            ],
          },
          {
            segments: [{ text: '第一条 跨境合规特别约定', style: { bl: 1, fs: 14 } }],
          },
          {
            segments: ['本条仅在非豁免情形下展开显示。'],
          },
        ],
      })
    );

    // Verify `'cascader'` multi-level SDT display formatting & `.docx` round-trip
    const cascaderCtrl = doc.getSdtControls().find((c) => c.id === 'sdt_subject_cascader')!;
    expect(cascaderCtrl.kind).toBe('cascader');
    expect(cascaderCtrl.displayText).toBe('一级采购类 / 跨境供应链 / 精密光学设备');
    expect(cascaderCtrl.value).toBe('cat_purchase / sub_cross_border / item_optics');

    const cascaderDocx = await doc.exportDocx();
    const cascaderImported = await parseDocxBytesWithReport(cascaderDocx, 'Cascader Roundtrip');
    const cascaderReDoc = univerAPI.createEnterpriseDoc(cascaderImported.documentData);
    const restoredCascader = cascaderReDoc
      .getSdtControls()
      .find((c) => c.tag === 'subjectCategory')!;
    expect(restoredCascader.kind).toBe('cascader');
    expect(restoredCascader.displayText).toBe('一级采购类 / 跨境供应链 / 精密光学设备');
    expect(restoredCascader.cascaderOptions?.length).toBe(2);

    // Register cascade rule targeting `conceptId: 'taxClause'`, `controlId: 'sdt_domestic_note'`, and `headingTitle`
    expect(
      doc.setDocCascadeRules([
        {
          id: 'rule_cross_border_high_value',
          conditionExpr: 'contractType == "跨境采购" && amount > 500000',
          targets: [
            {
              conceptId: 'taxClause',
              effects: { required: true, disabled: true, deletable: false },
            },
            {
              controlId: 'sdt_domestic_note',
              effects: { hide: true },
            },
            {
              headingTitle: '第一条 跨境合规特别约定',
              effects: { hide: true },
            },
          ],
        },
      ])
    ).toBe(true);

    // Initially `contractType == "国内采购"` & `amount == 200000` -> condition is false -> baseline untouched
    expect(doc.validateForm().valid).toBe(true);
    expect(doc.getSdtControls().some((c) => c.id === 'sdt_domestic_note')).toBe(true);

    // Trigger cascade via live SDT updates (`contractType = "跨境采购"`, `amount = "800000"`)
    expect(doc.updateSdtValue('sdt_contract_type', '跨境采购')).toBe(true);
    expect(doc.updateSdtValue('sdt_amount', '800000')).toBe(true);

    // Both `conceptId: 'taxClause'` controls are now required, disabled (`sdtContentLocked`), and non-deletable!
    const taxControlsActive = doc
      .getSdtControls()
      .filter((c) => c.conceptId === 'taxClause');
    expect(taxControlsActive).toHaveLength(2);
    for (const tc of taxControlsActive) {
      expect(tc.required).toBe(true);
      expect(tc.lock).toBe('sdtContentLocked');
      expect(tc.deletable).toBe(false);
      expect(doc.deleteSdtControl(tc.id)).toBe(false);
    }
    // `sdt_domestic_note` was hidden & heading was collapsed
    expect(doc.getSdtControls().some((c) => c.id === 'sdt_domestic_note')).toBe(false);
    expect(doc.getCollapsedHeadings().length).toBe(1);

    // Form validation automatically enforces the cascaded `required: true` on both `taxClause` controls!
    const validationWhenTrue = doc.validateForm();
    expect(validationWhenTrue.valid).toBe(false);
    expect(validationWhenTrue.issues.map((i) => i.controlId).sort()).toEqual([
      'sdt_tax_cert',
      'sdt_tax_customs',
    ]);

    // Flip condition back to `false` (`amount = "300000"`) -> lossless baseline restoration!
    expect(doc.updateSdtValue('sdt_amount', '300000')).toBe(true);
    const taxControlsRestored = doc
      .getSdtControls()
      .filter((c) => c.conceptId === 'taxClause');
    expect(taxControlsRestored).toHaveLength(2);
    for (const tc of taxControlsRestored) {
      expect(tc.required).toBe(false);
      expect(tc.lock).toBe('unlocked');
      expect(tc.deletable).toBe(true);
    }
    const restoredDomestic = doc.getSdtControls().find((c) => c.id === 'sdt_domestic_note');
    expect(restoredDomestic?.value).toBe('普通增值税专票结算');
    expect(doc.getCollapsedHeadings().length).toBe(0);
    expect(doc.validateForm().valid).toBe(true);

    // Verify `fillDataset` also automatically evaluates cascade rules!
    expect(doc.fillDataset({ contractType: '跨境采购', amount: 950000 })).toBe(true);
    expect(
      doc.getSdtControls().every((c) => (c.conceptId === 'taxClause' ? c.required === true : true))
    ).toBe(true);

    // Verify `MAX_CASCADE_ITERATIONS = 10` cycle guard terminates self-contradictory / cyclic rules safely!
    doc.setDocCascadeRules([
      {
        id: 'rule_cycle_self_toggle',
        conditionExpr: 'domesticNote == "普通增值税专票结算"',
        targets: [
          {
            controlId: 'sdt_domestic_note',
            effects: { hide: true },
          },
        ],
      },
    ]);
    doc.fillDataset({ contractType: '国内采购', amount: 100000 });
    const cycleEval = doc.evaluateDocCascadeRules();
    expect(MAX_CASCADE_ITERATIONS).toBe(10);
    expect(cycleEval.iterations).toBe(MAX_CASCADE_ITERATIONS);
    expect(cycleEval.hitMaxIterations).toBe(true);

    univer.dispose();
  });

  it('4) supports all 8 insertStyledSeparator dash styles, insertDocEmbedBlock (iframe/video), applyDocMacros with Undo/Redo, and addDocGraffitiStroke vector PDF output', async () => {
    clearRegisteredDocMacros();
    const { univer, univerAPI, commandService } = createTestDocEnv();

    const doc = univerAPI.createEnterpriseDoc(
      buildStructuredDocData({
        id: 'batch3-particles-doc',
        title: '粒子构件与手写批注合同',
        paragraphs: [
          {
            segments: [
              '签署主体：{{COMPANY_NAME}}，合同流水号：{{SERIAL_NO}}',
            ],
          },
        ],
      })
    );

    // (a) All 8 `insertStyledSeparator` dash styles
    const allDashStyles: DocSeparatorDashStyle[] = [
      'single',
      'double',
      'dot',
      'dashSmallGap',
      'dashLargeGap',
      'dashDot',
      'dashDotDot',
      'wavy',
    ];

    for (const style of allDashStyles) {
      const renderedSvg = renderStyledSeparatorSvg(style, '#2C53F1', 1.4);
      expect(renderedSvg.svg).toContain(`data-separator-style="${style}"`);
      const sep = doc.insertStyledSeparator(style, '#2C53F1', 1.4);
      expect(sep?.dashStyle).toBe(style);
    }
    expect(doc.getStyledSeparators().map((s) => s.dashStyle)).toEqual(allDashStyles);

    // (b) `insertDocEmbedBlock` (`iframe` + `video` + unsafe scheme sanitization)
    const iframeBlk = doc.insertDocEmbedBlock({
      id: 'emb_iframe_1',
      kind: 'iframe',
      url: 'https://compliance.example.com/widget/contract-verify',
      title: '在线资信核验面板',
      widthPt: 400,
      heightPt: 180,
    });
    const videoBlk = doc.insertDocEmbedBlock({
      id: 'emb_video_1',
      kind: 'video',
      url: 'https://cdn.example.com/media/signing-witness.mp4',
      title: '双录见证视频回放',
      widthPt: 400,
      heightPt: 200,
    });
    const unsafeBlk = doc.insertDocEmbedBlock({
      id: 'emb_unsafe_1',
      kind: 'iframe',
      url: 'javascript:alert(1)',
      title: '拦截脚本协议测试',
    });
    expect(iframeBlk?.kind).toBe('iframe');
    expect(videoBlk?.kind).toBe('video');
    expect(unsafeBlk?.url).toBe('about:blank');
    expect(doc.getDocEmbedBlocks()).toHaveLength(3);

    // (c) Document Macro Variables (`registerDocMacro` + `applyDocMacros` + Undo/Redo)
    doc.registerDocMacro('COMPANY_NAME', '星瀚云计算股份有限公司');
    doc.registerDocMacro('SERIAL_NO', ({ snapshot }) => `SN-${snapshot.id.toUpperCase()}-001`);

    const replacedCount = doc.applyDocMacros();
    expect(replacedCount).toBe(2);
    expect(doc.save().body!.dataStream).toContain(
      '签署主体：星瀚云计算股份有限公司，合同流水号：SN-BATCH3-PARTICLES-DOC-001'
    );

    // Undo restores `{{COMPANY_NAME}}` & `{{SERIAL_NO}}`, Redo re-applies resolved values!
    commandService.syncExecuteCommand(UndoCommand.id);
    expect(doc.save().body!.dataStream).toContain('{{COMPANY_NAME}}');
    expect(doc.save().body!.dataStream).toContain('{{SERIAL_NO}}');
    commandService.syncExecuteCommand(RedoCommand.id);
    expect(doc.save().body!.dataStream).toContain('星瀚云计算股份有限公司');

    // (d) Freehand Graffiti Annotation Layer (`addDocGraffitiStroke` -> vector PDF `m ... l S`)
    const stroke = doc.addDocGraffitiStroke({
      id: 'grf_sign_underline',
      pageIndex: 0,
      color: '#2C53F1',
      widthPt: 2.2,
      points: [
        { xPt: 80, yPt: 120 },
        { xPt: 145, yPt: 126 },
        { xPt: 210, yPt: 118 },
      ],
    });
    expect(stroke?.id).toBe('grf_sign_underline');
    expect(doc.getDocGraffitiStrokes()).toHaveLength(1);
    expect(doc.getDocGraffitiStrokes(0)).toHaveLength(1);

    // Verify HTML export (`<iframe sandbox...>`, `<video controls...>`, all 8 separator styles, graffiti polyline)
    const html = renderStructuredDocHtml(doc.save());
    for (const style of allDashStyles) {
      expect(html).toContain(`data-separator-style="${style}"`);
    }
    expect(html).toContain('<iframe sandbox="allow-scripts allow-same-origin" src="https://compliance.example.com/widget/contract-verify"');
    expect(html).toContain('<video controls src="https://cdn.example.com/media/signing-witness.mp4"');
    expect(html).toContain('src="about:blank"');
    expect(html).toContain('class="yudao-doc-graffiti-layer"');

    // Verify Vector PDF export (all 8 `% StyledSeparator:...` + `% EmbedBlock:...` + `% GraffitiStroke:...` `m ... l S`)
    const pdfBytes = exportDocToPdfBytes(doc.save());
    const pdfStr = new TextDecoder('latin1').decode(pdfBytes);
    for (const style of allDashStyles) {
      expect(pdfStr).toContain(`% StyledSeparator:${style}`);
    }
    expect(pdfStr).toContain('% EmbedBlock:iframe:emb_iframe_1');
    expect(pdfStr).toContain('% EmbedBlock:video:emb_video_1');
    expect(pdfStr).toContain('% GraffitiStroke:grf_sign_underline:page=0');
    expect(/80\s+\d+(?:\.\d+)?\s+m\s+145\s+\d+(?:\.\d+)?\s+l\s+210\s+\d+(?:\.\d+)?\s+l\s+S/.test(pdfStr)).toBe(
      true
    );

    // Verify `.docx` round-trip of styledSeparators, embedBlocks & graffitiStrokes
    const docxBytes = exportDocxBytes(doc.save());
    const reimported = await parseDocxBytesWithReport(docxBytes, 'Particles Roundtrip');
    const restoredDoc = univerAPI.createEnterpriseDoc(reimported.documentData);
    expect(restoredDoc.getStyledSeparators()).toHaveLength(8);
    expect(restoredDoc.getDocEmbedBlocks()).toHaveLength(3);
    expect(restoredDoc.getDocGraffitiStrokes()).toHaveLength(1);

    expect(doc.clearDocGraffitiStrokes()).toBe(true);
    expect(doc.getDocGraffitiStrokes()).toHaveLength(0);

    univer.dispose();
  });

  it('5) keeps all Batch 3 source & UI modules clean of decorative emojis, Node-only runtime imports, and forbidden wording', () => {
    const filesToCheck = [
      resolve(__dirname, '../utils/doc-areas-and-badges.ts'),
      resolve(__dirname, '../utils/doc-cascade-and-particles.ts'),
      resolve(__dirname, '../commands/doc-batch3.command.ts'),
      resolve(__dirname, '../exporter/docx-exporter.ts'),
      resolve(__dirname, '../exporter/doc-pdf-exporter.ts'),
      resolve(__dirname, '../facade/f-doc-ext.ts'),
      resolve(__dirname, '../../../docs-ui/src/views/left-sidebar/DocLeftSidebar.tsx'),
      resolve(__dirname, '../../../docs-ui/src/views/inspector/DocInspectorPanel.tsx'),
      resolve(__dirname, '../../../docs-ui/src/views/popup/DocSdtCanvasPopupHost.tsx'),
    ];

    const decodeHex = (hex: string) =>
      hex.replace(/../g, (pair) => String.fromCharCode(parseInt(pair, 16)));
    const forbiddenRe = new RegExp(
      [
        decodeHex('6a696d75'),
        '\\u79ef\\u6728',
        decodeHex('6a6d7265706f7274'),
        decodeHex('6a6d7368656574'),
        decodeHex('63616e7661732d656469746f72'),
        decodeHex('63616e76617320656469746f72'),
        decodeHex('40756e697665726a732d70726f'),
        decodeHex('556e697665722050726f'),
        '\\u5546\\u4e1a\\u95ed\\u6e90',
        '\\u5e73\\u66ff',
      ].join('|'),
      'i'
    );

    for (const filePath of filesToCheck) {
      const src = readFileSync(filePath, 'utf8').replace(/\u2611/g, '');
      expect(/\p{Extended_Pictographic}/u.test(src)).toBe(false);
      expect(src).not.toContain("from 'node:");
      expect(forbiddenRe.test(src)).toBe(false);
    }
  });
});
