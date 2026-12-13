import {
  type DocumentDataModel,
  ICommandService,
  IUniverInstanceService,
  LocaleService,
  Quantity,
  UniverInstanceType,
} from '@univerjs/core';
import { DocSelectionManagerService, RichTextEditingMutation } from '@univerjs/docs';
import { ISidebarService, useDependency, useObservable } from '@univerjs/ui';
import {
  type DocSdtKind,
  extractDocCatalog,
  extractDocCatalogTree,
  getCollapsedHeadingsFromSnapshot,
  getDocumentStats,
  type IDocCatalogItem,
  type IDocDatasetField,
  type IDocResolvedSdtControl,
  IDocSdtService,
  InsertDocAreaCommand,
  InsertDocBuildingBlockCommand,
  InsertDocCalloutCommand,
  InsertDocCaptionCommand,
  InsertDocChartCommand,
  InsertDocCodeBlockCommand,
  InsertDocColumnGroupCommand,
  InsertDocEndnoteCommand,
  InsertDocFieldCommand,
  InsertDocFootnoteCommand,
  InsertDocLabelBadgeCommand,
  InsertDocLatexFormulaCommand,
  InsertDocListCommand,
  InsertDocMedicalFormulaCommand,
  InsertDocPageBreakCommand,
  InsertDocQrOrBarcodeBlockCommand,
  InsertDocQuoteCommand,
  InsertDocRepeatingSectionCommand,
  InsertDocSdtCommand,
  InsertDocShapeCommand,
  InsertDocSmartArtCommand,
  InsertDocTableOfAuthoritiesCommand,
  InsertDocTableOfContentsCommand,
  InsertStyledSeparatorCommand,
  listDocSdtControls,
  RefreshDocTableOfContentsCommand,
  RemoveDocTableOfContentsCommand,
  ToggleHeadingCollapseCommand,
} from '@yudaocode/univer-docs';
import React, { useEffect, useState } from 'react';
import {
  DOC_INSPECTOR_SIDEBAR_ID,
  FillDocSampleDatasetOperation,
  openDocInspectorSidebar,
  QuickInsertDocSdtOperation,
} from '../../operations/docs-ui.operation';
import {
  IDocsUIFeatureService,
  isDocSdtKindAllowed,
} from '../../services/docs-ui-feature.service';

export const YUDAO_DOC_FIELD_DND_MIME = 'application/x-yudao-doc-field';

const KIND_BADGE: Record<string, string> = {
  text: '文本',
  richText: '富文本',
  date: '日期',
  dateRange: '日期区间',
  dropDownList: '下拉',
  comboBox: '组合',
  checkbox: '复选框',
  radio: '单选组',
  multiSelect: '多选',
  cascader: '级联选择',
  number: '数值',
  picture: '图片',
  signature: '签名',
  group: '组合锁定',
  repeatingSection: '明细列表',
};

export const DocLeftSidebar: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionManagerService = useDependency(DocSelectionManagerService);
  const sidebarService = useDependency(ISidebarService);
  const sdtService = useDependency(IDocSdtService);
  const featureService = useDependency(IDocsUIFeatureService);
  const localeService = useDependency(LocaleService, Quantity.OPTIONAL);
  const t = (key: string, fallback: string): string => {
    if (!localeService) return fallback;
    const translated = localeService.t(key);
    return translated && translated !== key ? translated : fallback;
  };

  const features = useObservable(featureService.features$, featureService.getFeatures());
  const activeControlId = useObservable(sdtService.activeControlId$, sdtService.getActiveControlId());
  const metaVersion = useObservable(sdtService.metadataChange$, '');

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    false,
    [instanceService]
  );

  const [tab, setTab] = useState<'controls' | 'datasets' | 'toc'>('controls');
  const [rev, setRev] = useState(0);

  // Re-read SDT controls whenever RichTextEditingMutation mutates document content
  useEffect(() => {
    const disp = commandService.onCommandExecuted((info) => {
      if (info.id === RichTextEditingMutation.id || info.id.startsWith('yudao-docs')) {
        setRev((v) => v + 1);
      }
    });
    return () => disp.dispose();
  }, [commandService]);

  useEffect(() => {
    if (!features.sdtControls && features.datasetBinding) {
      setTab('datasets');
    } else if (features.sdtControls && !features.datasetBinding) {
      setTab('controls');
    } else if (!features.sdtControls && !features.datasetBinding && features.outlineSidebar) {
      setTab('toc');
    }
  }, [features.sdtControls, features.datasetBinding, features.outlineSidebar]);

  if (!unit || (!features.sdtControls && !features.datasetBinding && !features.outlineSidebar)) {
    return null;
  }

  void rev;
  void metaVersion;

  const liveSnapshot = unit.getSnapshot();
  const controls: IDocResolvedSdtControl[] = listDocSdtControls(liveSnapshot, {
    includeSegments: true,
  });
  const catalogItems: IDocCatalogItem[] = extractDocCatalog(liveSnapshot);
  const catalogTree: IDocCatalogItem[] = extractDocCatalogTree(liveSnapshot);
  const collapsedHeadings = getCollapsedHeadingsFromSnapshot(liveSnapshot);
  const collapsedParaSet = new Set(collapsedHeadings.map((h) => h.paragraphIndex));
  const docStats = getDocumentStats(liveSnapshot);
  const completionPct = Math.round(docStats.completionRate * 100);
  const metadata = sdtService.getTemplateMetadata(unit.getUnitId());
  const datasets = metadata.datasets ?? [];
  const canUseKind = (kind: DocSdtKind) => isDocSdtKindAllowed(features, kind);

  const handleJumpCatalog = (item: IDocCatalogItem) => {
    try {
      selectionManagerService.replaceDocRanges(
        [
          {
            startOffset: item.startIndex,
            endOffset: item.startIndex,
            collapsed: true,
          },
        ],
        {
          unitId: unit.getUnitId(),
          subUnitId: unit.getUnitId(),
        }
      );
    } catch {
      // Ignore selection sync errors if canvas not focused yet
    }
  };

  const handleFocusControl = (ctrl: IDocResolvedSdtControl) => {
    if (!ctrl.segmentId) {
      try {
        selectionManagerService.replaceDocRanges(
          [
            {
              startOffset: ctrl.startIndex,
              endOffset: ctrl.endIndex + 1,
            },
          ],
          {
            unitId: unit.getUnitId(),
            subUnitId: unit.getUnitId(),
          }
        );
      } catch {
        // Ignore selection sync errors if canvas not focused yet
      }
    }
    sdtService.setActiveControlId(ctrl.id);
    if (!sidebarService.visible || sidebarService.options?.id !== DOC_INSPECTOR_SIDEBAR_ID) {
      openDocInspectorSidebar(sidebarService);
    }
  };

  const handleInsertBoundField = (field: IDocDatasetField) => {
    const resolvedKind = field.kind ?? 'text';
    if (!canUseKind(resolvedKind)) return;
    commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
      unitId: unit.getUnitId(),
      spec: {
        kind: resolvedKind,
        alias: field.label,
        tag: field.key.replace(/\./g, '_'),
        bindingPath: field.key,
        lock: 'sdtLocked',
        required: true,
        listItems: field.options,
      },
    });
  };

  return (
    <div className="yudao-doc-left-panel">
      <div className="yudao-doc-left-tabs">
        {features.sdtControls && (
          <button
            type="button"
            className={`yudao-doc-left-tab ${tab === 'controls' ? 'is-active' : ''}`}
            onClick={() => setTab('controls')}
          >
            {t('yudaoDocs.sidebar.tabControls', '结构化控件')} ({controls.length})
          </button>
        )}
        {features.datasetBinding && (
          <button
            type="button"
            className={`yudao-doc-left-tab ${tab === 'datasets' ? 'is-active' : ''}`}
            onClick={() => setTab('datasets')}
          >
            {t('yudaoDocs.sidebar.tabDatasets', '数据集')}
          </button>
        )}
        <button
          type="button"
          className={`yudao-doc-left-tab ${tab === 'toc' ? 'is-active' : ''}`}
          onClick={() => setTab('toc')}
        >
          {t('yudaoDocs.sidebar.tabOutline', '大纲')} ({catalogItems.length})
        </button>
      </div>

      <div
        style={{
          padding: '6px 10px',
          background: '#f9fafb',
          borderBottom: '1px solid #e3e5ea',
          display: 'flex',
          flexDirection: 'column',
          gap: 5,
          fontSize: 11,
        }}
      >
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', color: '#4e5565' }}>
          <span style={{ fontWeight: 500 }}>
            {t('yudaoDocs.sidebar.wordCountLabel', '字数')}：{docStats.wordCount} ({docStats.charCount}{' '}
            {t('yudaoDocs.sidebar.charUnit', '字符')})
          </span>
          {features.sdtControls && (
            <span
              style={{
                fontWeight: 600,
                color: '#2c53f1',
                background: '#f3f5ff',
                padding: '1px 6px',
                borderRadius: 999,
                fontSize: 10,
              }}
            >
              {t('yudaoDocs.sidebar.requiredLabel', '必填')} {docStats.sdtFilledRequiredCount}/
              {docStats.sdtRequiredCount} ({completionPct}%)
            </span>
          )}
        </div>
        {features.sdtControls && (
          <div style={{ height: 3, borderRadius: 999, background: '#eeeff1', overflow: 'hidden' }}>
            <div
              style={{
                width: `${completionPct}%`,
                height: '100%',
                background: '#2c53f1',
                transition: 'width 0.2s ease',
              }}
            />
          </div>
        )}
      </div>

      {tab === 'toc' ? (
        <div className="yudao-doc-left-body">
          {features.tocInsert && (
            <div style={{ display: 'flex', gap: 6 }}>
              <button
                type="button"
                className="yudao-doc-mini-btn is-soft-primary"
                style={{ flex: 1 }}
                onClick={() =>
                  commandService.syncExecuteCommand(InsertDocTableOfContentsCommand.id, {
                    unitId: unit.getUnitId(),
                    spec: { title: '目录', maxLevel: 3 },
                  })
                }
              >
                {t('yudaoDocs.sidebar.insertAutoToc', '+ 插入自动目录')}
              </button>
              <button
                type="button"
                className="yudao-doc-mini-btn"
                onClick={() =>
                  commandService.syncExecuteCommand(RefreshDocTableOfContentsCommand.id, {
                    unitId: unit.getUnitId(),
                  })
                }
              >
                {t('yudaoDocs.sidebar.refreshToc', '刷新目录')}
              </button>
              {metadata.tocConfig && (
                <button
                  type="button"
                  className="yudao-doc-mini-btn is-danger"
                  onClick={() =>
                    commandService.syncExecuteCommand(RemoveDocTableOfContentsCommand.id, {
                      unitId: unit.getUnitId(),
                    })
                  }
                >
                  {t('yudaoDocs.sidebar.removeToc', '移除目录')}
                </button>
              )}
            </div>
          )}
          <div style={{ fontSize: 11, color: '#4e5565', fontWeight: 600 }}>
            {t('yudaoDocs.sidebar.outlineGuide', '文档章节大纲（点击定位章节，支持折叠与展开）：')}
          </div>
          {catalogTree.length === 0 ? (
            <div style={{ fontSize: 12, color: '#7d8698', textAlign: 'center', padding: '24px 8px' }}>
              {t('yudaoDocs.sidebar.outlineEmpty', '未检测到标题或章节结构。')}
            </div>
          ) : (
            (() => {
              const sortedParas = [...(liveSnapshot.body?.paragraphs ?? [])].sort(
                (a, b) => a.startIndex - b.startIndex
              );
              const renderCatalogNodes = (nodes: IDocCatalogItem[], depth: number): React.ReactNode =>
                nodes.map((item, idx) => {
                  const paraIdx = sortedParas.findIndex((p) => p.startIndex >= item.startIndex);
                  const isCollapsed = paraIdx >= 0 && collapsedParaSet.has(paraIdx);
                  const pageBadgeText = `${t('yudaoDocs.sidebar.pagePrefix', '第')}${item.pageNo ?? 1}${t('yudaoDocs.sidebar.pageSuffix', '页')}`;
                  return (
                    <React.Fragment key={`${item.id || item.startIndex}_${depth}_${idx}`}>
                      <div
                        className="yudao-doc-ctrl-card"
                        style={{
                          paddingLeft: 8 + depth * 12,
                          cursor: 'pointer',
                        }}
                        onClick={() => handleJumpCatalog(item)}
                      >
                        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 6 }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: 6, minWidth: 0 }}>
                            <span
                              style={{
                                fontSize: 9.5,
                                padding: '1px 4px',
                                borderRadius: 3,
                                background: item.level === 1 ? '#f3f5ff' : '#eeeff1',
                                color: item.level === 1 ? '#2c53f1' : '#4e5565',
                                fontWeight: 600,
                              }}
                            >
                              H{item.level}
                            </span>
                            <span
                              style={{
                                fontSize: item.level === 1 ? 12 : 11.5,
                                fontWeight: item.level === 1 ? 600 : 500,
                                color: item.level === 1 ? '#1b1c1f' : '#31363f',
                                overflow: 'hidden',
                                textOverflow: 'ellipsis',
                                whiteSpace: 'nowrap',
                              }}
                            >
                              {item.title}
                            </span>
                          </div>
                          <div style={{ display: 'flex', alignItems: 'center', gap: 4, flexShrink: 0 }}>
                            <span
                              style={{
                                fontSize: 9.5,
                                color: '#7d8698',
                                background: '#f9fafb',
                                border: '1px solid #e3e5ea',
                                borderRadius: 3,
                                padding: '0 4px',
                              }}
                            >
                              {pageBadgeText}
                            </span>
                            {features.headingCollapse && paraIdx >= 0 && (
                              <button
                                type="button"
                                className="yudao-doc-mini-btn"
                                style={{ padding: '1px 5px', fontSize: 10, flexShrink: 0 }}
                                onClick={(e) => {
                                  e.stopPropagation();
                                  commandService.syncExecuteCommand(ToggleHeadingCollapseCommand.id, {
                                    unitId: unit.getUnitId(),
                                    headingParagraphIndex: paraIdx,
                                  });
                                }}
                              >
                                {isCollapsed
                                  ? t('yudaoDocs.sidebar.expand', '展开')
                                  : t('yudaoDocs.sidebar.collapse', '折叠')}
                              </button>
                            )}
                          </div>
                        </div>
                      </div>
                      {item.subCatalog && item.subCatalog.length > 0
                        ? renderCatalogNodes(item.subCatalog, depth + 1)
                        : null}
                    </React.Fragment>
                  );
                });
              return renderCatalogNodes(catalogTree, 0);
            })()
          )}
        </div>
      ) : tab === 'controls' && features.sdtControls ? (
        <div className="yudao-doc-left-body">
          <div style={{ fontSize: 11, color: '#4e5565', fontWeight: 600 }}>光标处快速插入控件：</div>
          <div className="yudao-doc-quick-grid">
            {(
              [
                { kind: 'text' as const, label: '+ 文本填写项' },
                { kind: 'richText' as const, label: '+ 富文本域' },
                { kind: 'date' as const, label: '+ 日期控件' },
                { kind: 'dateRange' as const, label: '+ 起止日期区间' },
                { kind: 'dropDownList' as const, label: '+ 下拉单选' },
                { kind: 'checkbox' as const, label: '+ 复选框' },
                { kind: 'radio' as const, label: '+ 单选组' },
                { kind: 'multiSelect' as const, label: '+ 多选下拉' },
                { kind: 'cascader' as const, label: '+ 级联选择控件' },
                { kind: 'number' as const, label: '+ 数值域' },
                { kind: 'picture' as const, label: '+ 图片占位域' },
                { kind: 'signature' as const, label: '+ 手写签名域' },
                { kind: 'group' as const, label: '+ 组合锁定组' },
              ] as const
            )
              .filter((item) => canUseKind(item.kind))
              .map((item) => (
                <button
                  key={item.kind}
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(QuickInsertDocSdtOperation.id, {
                      kind: item.kind,
                    })
                  }
                >
                  {item.label}
                </button>
              ))}
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(InsertDocAreaCommand.id, {
                  unitId: unit.getUnitId(),
                  spec: {
                    name: '专项条款子区域',
                    text: '本区域可配置为自由编辑、仅填表或严格只读保护模式。',
                    mode: 'edit',
                    backgroundColor: '#F9FAFB',
                    borderColor: '#D2DAFA',
                  },
                })
              }
            >
              + 命名子区域
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(InsertDocLabelBadgeCommand.id, {
                  unitId: unit.getUnitId(),
                  spec: {
                    text: '已核验',
                    tone: 'primary',
                  },
                })
              }
            >
              + 状态徽章标签
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(InsertStyledSeparatorCommand.id, {
                  unitId: unit.getUnitId(),
                  dashStyle: 'dashDot',
                  color: '#7D8698',
                  widthPt: 1.2,
                })
              }
            >
              + 线型分隔线
            </button>
          </div>

          {features.specialBlocks && (
            <>
              <div style={{ fontSize: 11, color: '#4e5565', fontWeight: 600, marginTop: 4 }}>
                专科公式 / 代码块 / 条码插入：
              </div>
              <div className="yudao-doc-quick-grid">
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocMedicalFormulaCommand.id, {
                      unitId: unit.getUnitId(),
                      spec: {
                        kind: 'dentalQuadrant',
                        upperLeft: '87',
                        upperRight: '6',
                        lowerLeft: '5',
                        lowerRight: '4',
                      },
                    })
                  }
                >
                  + 牙位十字图
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocMedicalFormulaCommand.id, {
                      unitId: unit.getUnitId(),
                      spec: {
                        kind: 'menstrualHistory',
                        menarcheAge: 14,
                        durationDays: '5-6',
                        cycleDays: '28-30',
                        lastPeriodOrMenopause: '2026-11-15',
                      },
                    })
                  }
                >
                  + 月经史公式
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocMedicalFormulaCommand.id, {
                      unitId: unit.getUnitId(),
                      spec: {
                        kind: 'mathFraction',
                        prefix: 'BMI =',
                        numerator: 'W',
                        denominator: 'H²',
                      },
                    })
                  }
                >
                  + 医学/数学分式
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocCodeBlockCommand.id, {
                      unitId: unit.getUnitId(),
                      language: 'ts',
                      code: "const verifySeal = (id: string) => id.startsWith('HT-');",
                    })
                  }
                >
                  + 语法代码块
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocQrOrBarcodeBlockCommand.id, {
                      unitId: unit.getUnitId(),
                      spec: {
                        kind: 'qrcode',
                        bindingPath: 'contractNo',
                        value: 'HT-2026-0001',
                        label: '扫码核验',
                      },
                    })
                  }
                >
                  + 防伪二维码
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocQrOrBarcodeBlockCommand.id, {
                      unitId: unit.getUnitId(),
                      spec: {
                        kind: 'barcode',
                        bindingPath: 'contractNo',
                        value: 'HT-2026-0001',
                      },
                    })
                  }
                >
                  + Code128 条码
                </button>
              </div>
            </>
          )}

          {features.v204Blocks && (
            <>
              <div style={{ fontSize: 11, color: '#4e5565', fontWeight: 600, marginTop: 4 }}>
                排版增强块 / 脚注尾注 / 列表 / 图表：
              </div>
              <div className="yudao-doc-quick-grid">
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocFootnoteCommand.id, {
                      unitId: unit.getUnitId(),
                      text: '参见附件一《技术规范与验收标准》。',
                    })
                  }
                >
                  + 页底脚注
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocEndnoteCommand.id, {
                      unitId: unit.getUnitId(),
                      text: '本条款释义以最新修订法律法规为准。',
                    })
                  }
                >
                  + 文末尾注
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocListCommand.id, {
                      unitId: unit.getUnitId(),
                      glyphType: 'decimal',
                      items: [
                        { text: '第一阶段：需求确认与技术交底', level: 0 },
                        { text: '第二阶段：联调测试与安全验收', level: 0 },
                      ],
                    })
                  }
                >
                  + 多级编号列表
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocListCommand.id, {
                      unitId: unit.getUnitId(),
                      glyphType: 'checkbox',
                      items: [
                        { text: '营业执照副本核验', checked: true },
                        { text: '法人授权委托书归档', checked: false },
                      ],
                    })
                  }
                >
                  + 任务复选清单
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocLatexFormulaCommand.id, {
                      unitId: unit.getUnitId(),
                      spec: {
                        latex: '\\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}',
                        displayMode: true,
                      },
                    })
                  }
                >
                  + LaTeX 公式
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocCalloutCommand.id, {
                      unitId: unit.getUnitId(),
                      spec: {
                        preset: 'info',
                        title: '[提示]',
                        text: '请在正式签署前核对合同主体资格及收款账户信息。',
                      },
                    })
                  }
                >
                  + 标注块
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocQuoteCommand.id, {
                      unitId: unit.getUnitId(),
                      spec: {
                        text: '当事人采用合同书形式订立合同的，自双方当事人签字或者盖章时合同成立。',
                        citation: '《中华人民共和国民法典》第四百九十条',
                      },
                    })
                  }
                >
                  + 引用块
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocChartCommand.id, {
                      unitId: unit.getUnitId(),
                      spec: {
                        title: '季度履约金额统计',
                        chartType: 'bar',
                        categories: ['Q1', 'Q2', 'Q3', 'Q4'],
                        series: [{ name: '履约额(万元)', values: [120, 185, 240, 310] }],
                      },
                    })
                  }
                >
                  + 内嵌图表
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocShapeCommand.id, {
                      unitId: unit.getUnitId(),
                      spec: {
                        shapeType: 'roundRect',
                        text: '法务合规已审',
                      },
                    })
                  }
                >
                  + 矢量形状
                </button>
                {canUseKind('repeatingSection') && (
                  <button
                    type="button"
                    className="yudao-doc-mini-btn"
                    onClick={() =>
                      commandService.syncExecuteCommand(InsertDocRepeatingSectionCommand.id, {
                        unitId: unit.getUnitId(),
                        spec: {
                          alias: '连带担保人明细',
                          bindingPath: 'guarantors',
                          templateText: '担保人：${name}（联系电话：${phone}）',
                        },
                      })
                    }
                  >
                    + 重复节控件
                  </button>
                )}
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocTableOfContentsCommand.id, {
                      unitId: unit.getUnitId(),
                      spec: { title: '目录', maxLevel: 3 },
                    })
                  }
                >
                  + 自动目录
                </button>
                <button
                  type="button"
                  data-testid="yudao-sidebar-insert-toa-btn"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocTableOfAuthoritiesCommand.id, {
                      unitId: unit.getUnitId(),
                      options: { category: 'all', includePassim: true, leader: 'dot' },
                    })
                  }
                >
                  + 法规引证表
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocSmartArtCommand.id, {
                      unitId: unit.getUnitId(),
                      spec: {
                        title: '合同审批流转图',
                        layout: 'process',
                        nodes: [
                          { id: 'n1', label: '合同起草', subLabel: '业务经办' },
                          { id: 'n2', label: '法务风控', subLabel: '合规审查' },
                          { id: 'n3', label: '用印签署', subLabel: '归档生效' },
                        ],
                      },
                    })
                  }
                >
                  + SmartArt 图示
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocColumnGroupCommand.id, {
                      unitId: unit.getUnitId(),
                      columnCount: 2,
                      options: { gapPt: 24, widthRatios: [0.38, 0.62], equalWidth: false, separatorLine: true },
                    })
                  }
                >
                  + 分栏组
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(InsertDocPageBreakCommand.id, {
                      unitId: unit.getUnitId(),
                    })
                  }
                >
                  + 分页符
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => {
                    commandService.syncExecuteCommand(InsertDocFieldCommand.id, {
                      unitId: unit.getUnitId(),
                      fieldType: 'DATE',
                    });
                    commandService.syncExecuteCommand(InsertDocCaptionCommand.id, {
                      unitId: unit.getUnitId(),
                      category: '表',
                      title: '合同结算明细表',
                    });
                  }}
                >
                  + 动态域/题注
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => {
                    const existing = sdtService.getBuildingBlocks(unit.getUnitId());
                    const targetId =
                      existing[0]?.id ??
                      sdtService.saveBuildingBlock(unit.getUnitId(), {
                        name: '标准争议解决条款',
                        category: '法务条款',
                        content:
                          '凡因本合同引起的或与本合同有关的任何争议，双方应友好协商解决；协商不成的，依法向甲方所在地有管辖权的人民法院提起诉讼。',
                      }).id;
                    commandService.syncExecuteCommand(InsertDocBuildingBlockCommand.id, {
                      unitId: unit.getUnitId(),
                      blockId: targetId,
                    });
                  }}
                >
                  + 构建块复用
                </button>
              </div>
            </>
          )}

          <div style={{ fontSize: 11, color: '#4e5565', fontWeight: 600, marginTop: 4 }}>
            文档内控件大纲（点击定位）：
          </div>

          {controls.length === 0 ? (
            <div style={{ fontSize: 12, color: '#7d8698', textAlign: 'center', padding: '24px 8px' }}>
              暂无结构化控件，点击上方按钮或切换至「数据集」插入。
            </div>
          ) : (
            controls.map((ctrl) => (
              <div
                key={ctrl.id}
                className={`yudao-doc-ctrl-card ${activeControlId === ctrl.id ? 'is-active' : ''}`}
                onClick={() => handleFocusControl(ctrl)}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 4 }}>
                  <span style={{ fontWeight: 600, fontSize: 12, color: '#1b1c1f' }}>
                    {ctrl.alias}
                    {ctrl.required && <span style={{ color: '#d93025', marginLeft: 2 }}>*</span>}
                  </span>
                  <span
                    style={{
                      fontSize: 10,
                      padding: '1px 5px',
                      borderRadius: 4,
                      background: '#eeeff1',
                      color: '#4e5565',
                      fontWeight: 500,
                    }}
                  >
                    {KIND_BADGE[ctrl.kind] || ctrl.kind}
                  </span>
                </div>
                <div
                  style={{
                    fontSize: 11,
                    color: ctrl.showingPlaceholder ? '#7d8698' : '#31363f',
                    marginTop: 4,
                    whiteSpace: 'nowrap',
                    overflow: 'hidden',
                    textOverflow: 'ellipsis',
                  }}
                >
                  {ctrl.displayText}
                </div>
                <div style={{ display: 'flex', gap: 6, marginTop: 4, fontSize: 10, color: '#7d8698', flexWrap: 'wrap' }}>
                  <span>#{ctrl.tag}</span>
                  {ctrl.segmentId && (
                    <span style={{ color: '#2c53f1', fontWeight: 500 }}>
                      [{liveSnapshot.headers?.[ctrl.segmentId] ? '页眉' : '页脚'}]
                    </span>
                  )}
                  {ctrl.lock !== 'unlocked' && <span>锁定: {ctrl.lock}</span>}
                  {ctrl.bindingPath && (
                    <span
                      style={{
                        color: '#4e5565',
                        fontFamily: 'ui-monospace, SFMono-Regular, Menlo, monospace',
                      }}
                    >
                      绑定: {ctrl.bindingPath}
                    </span>
                  )}
                  {ctrl.computedExpr && (
                    <span
                      style={{
                        color: '#2c53f1',
                        fontFamily: 'ui-monospace, SFMono-Regular, Menlo, monospace',
                      }}
                    >
                      公式: {ctrl.computedExpr}
                    </span>
                  )}
                  {ctrl.editableRoles?.length ? (
                    <span style={{ color: '#4e5565' }}>角色: {ctrl.editableRoles.join('/')}</span>
                  ) : null}
                </div>
              </div>
            ))
          )}
        </div>
      ) : (
        <div className="yudao-doc-left-body">
          {features.sampleFill && (
            <button
              type="button"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => commandService.syncExecuteCommand(FillDocSampleDatasetOperation.id)}
            >
              一键填充示例业务数据
            </button>
          )}

          <div style={{ fontSize: 11, color: '#4e5565', lineHeight: 1.5 }}>
            {features.fieldDrag
              ? '点击或拖拽下方字段至正文画布，即可插入已绑定数据路径的结构化控件：'
              : '点击下方字段，即可在当前 Word 光标位置插入已绑定数据路径的结构化控件：'}
          </div>

          {datasets.map((group) => (
            <div key={group.id} className="yudao-doc-section" style={{ padding: '8px 10px' }}>
              <div className="yudao-doc-section-title">{group.name}</div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                {group.fields.map((field) => (
                  <button
                    key={field.key}
                    type="button"
                    draggable={features.fieldDrag}
                    onDragStart={(e) => {
                      if (!features.fieldDrag) return;
                      const payload = JSON.stringify({
                        key: field.key,
                        label: field.label,
                        kind: field.kind ?? 'text',
                        options: field.options,
                        groupId: group.id,
                      });
                      e.dataTransfer.setData(YUDAO_DOC_FIELD_DND_MIME, payload);
                      e.dataTransfer.setData('text/plain', payload);
                      e.dataTransfer.effectAllowed = 'copy';
                    }}
                    className="yudao-doc-mini-btn"
                    style={{
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center',
                      textAlign: 'left',
                      cursor: features.fieldDrag ? 'grab' : 'pointer',
                    }}
                    onClick={() => handleInsertBoundField(field)}
                  >
                    <span>{field.label}</span>
                    <code
                      style={{
                        fontSize: 10,
                        color: '#4e5565',
                        fontFamily: 'ui-monospace, SFMono-Regular, Menlo, monospace',
                      }}
                    >
                      {field.key}
                    </code>
                  </button>
                ))}
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};
