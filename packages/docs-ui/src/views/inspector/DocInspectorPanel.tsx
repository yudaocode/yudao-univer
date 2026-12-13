import {
  DataStreamTreeTokenType,
  type DocumentDataModel,
  ICommandService,
  IUniverInstanceService,
  LocaleService,
  Quantity,
  UniverInstanceType,
} from '@univerjs/core';
import {
  CreateHeaderFooterCommand,
  DocSelectionManagerService,
  HeaderFooterType,
  RichTextEditingMutation,
} from '@univerjs/docs';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  AddDocCascadeRuleCommand,
  ApplyDocMacrosCommand,
  AutoFitDocTableCommand,
  BuildDocTableOfFiguresCommand,
  type CitationStyle,
  checkDocumentSpellingAndTerms,
  CleanUpDocFormattingCommand,
  ClearDocSignatureCommand,
  CombineDocRevisionsCommand,
  ConvertTableToTextCommand,
  ConvertTextToTableCommand,
  DeleteDocAreaCommand,
  DeleteDocColumnGroupCommand,
  DeleteDocNoteCommand,
  DeleteDocSdtCommand,
  DeleteDocTableColumnCommand,
  DeleteDocTableRowCommand,
  DOC_CITATION_STYLES,
  type DocAreaMode,
  type DocCaptionCategory,
  type DocCrossRefDisplayMode,
  type DocEmptyRowStrategy,
  type DocInlineFormulaFormat,
  type DocLineNumberRestart,
  type DocNoteNumberFormat,
  type DocPageBorderScope,
  type DocPageBorderStyle,
  type DocSdtControlKind,
  type DocSdtLockPolicy,
  type DocSdtValidatorPreset,
  type DocSdtVisualChrome,
  type DocTabStopAlignment,
  type DocTabStopLeader,
  EvaluateDocTableFormulasCommand,
  exportDocxBytes,
  FindAndReplaceDocTextCommand,
  getColumnGroupConfigFromSnapshot,
  getDocAreasFromSnapshot,
  getDocCascadeRulesFromSnapshot,
  getDocCitationStyleFromSnapshot,
  getDocLineNumberingFromSnapshot,
  getDocNoteSettingsFromSnapshot,
  getDocPageBorderAndGutterFromSnapshot,
  getDocumentStatistics,
  getParagraphPagination,
  getParagraphTabStops,
  HighlightInvalidDocSdtCommand,
  type IDocAiRiskFinding,
  IDocAiCopilotService,
  type IDocAuthorityCitation,
  type IDocCitationSource,
  type IDocDatasetGroup,
  IDocIoService,
  type IDocReviewerCopyInput,
  type IDocSdtControlSpec,
  IDocSdtService,
  InsertDocAreaCommand,
  InsertDocBibliographyCommand,
  InsertDocBookmarkCommand,
  InsertDocCaptionCommand,
  InsertDocCitationCommand,
  InsertDocColumnGroupCommand,
  InsertDocCrossRefCommand,
  InsertDocEndnoteCommand,
  InsertDocFootnoteCommand,
  InsertDocInlineFormulaCommand,
  InsertDocLiveFormulaCommand,
  InsertDocSdtCommand,
  InsertDocTableColumnCommand,
  InsertDocTableOfAuthoritiesCommand,
  InsertDocTableRowCommand,
  InsertDocTermIndexCommand,
  InsertHorizontalDividerCommand,
  listDocAuthorityCitations,
  listDocBookmarks,
  listDocCaptions,
  listDocCitations,
  listDocCrossRefs,
  listDocIndexEntries,
  listDocInlineFormulas,
  listDocMiniSheets,
  listDocNotesFromSnapshot,
  listDocSdtControls,
  listDocTables,
  listLiveDocCharts,
  listLiveSmartArts,
  MarkDocAuthorityCitationCommand,
  MarkDocIndexEntryCommand,
  MergeDocTableCellsCommand,
  parseDateRangePair,
  parseDocxBytesToDocData,
  RecalculateAllDocLiveFormulasCommand,
  RecalculateDocInlineFormulasCommand,
  RecalculateDocTableFormulasCommand,
  RecordDocRevisionCommand,
  RefreshDocCaptionsAndCrossRefsCommand,
  RefreshDocCitationsAndBibliographyCommand,
  RefreshDocTermIndexCommand,
  RemoveDocAuthorityCitationCommand,
  RemoveDocBookmarkCommand,
  RemoveDocCascadeRuleCommand,
  RemoveDocLiveFormulaCommand,
  ReplaceDocUnitSnapshotCommand,
  ResolveDocRevisionCommand,
  RestoreDocVersionCommand,
  runMailMergeBatchOnSnapshot,
  SaveDocVersionCommand,
  SetDocActiveRoleCommand,
  SetDocAreaPropertiesCommand,
  SetDocCitationStyleCommand,
  SetDocColumnsCommand,
  SetDocLineNumberingCommand,
  SetDocModeCommand,
  SetDocNoteSettingsCommand,
  SetDocPageBorderAndGutterCommand,
  SetDocTableBorderPresetCommand,
  SetDocTableCellFormulaCommand,
  SetDocTableCellPropertiesCommand,
  SetDocTableRepeatHeaderCommand,
  SetDocTableRowLoopCommand,
  SetDocTextDirectionCommand,
  SetDocTrackChangesCommand,
  SetParagraphBorderAndShadingCommand,
  SetParagraphPaginationCommand,
  SetParagraphTabStopsCommand,
  SignDocSnapshotCommand,
  SortDocTableCommand,
  SplitDocTableCellCommand,
  UpdateAllDocFieldsCommand,
  UpdateDocColumnGroupCommand,
  UpdateDocNoteCommand,
  UpdateDocSdtPropertiesCommand,
  UpdateDocSdtValueCommand,
  UpdateDocTableOfAuthoritiesCommand,
  validateDocForm,
  verifyDocSnapshotSignature,
} from '@yudaocode/univer-docs';
import React, { useEffect, useState } from 'react';
import { OpenDocModalOperation } from '../../operations/docs-ui.operation';
import {
  IDocsUIFeatureService,
  isDocSdtKindAllowed,
} from '../../services/docs-ui-feature.service';

export function resolveEffectiveSdtDatasetBinding(
  ctrl: Pick<IDocSdtControlSpec, 'bindingPath' | 'tag'>,
  datasets?: IDocDatasetGroup[]
): {
  effectiveBindingPath: string;
  matchedByTagFallback: boolean;
  options: Array<{ value: string; label: string }>;
} {
  const options: Array<{ value: string; label: string }> = [];
  const seenValues = new Set<string>();
  const lookupMap = new Map<string, string>();

  for (const group of datasets ?? []) {
    for (const field of group.fields ?? []) {
      const canonical = field.key;
      const qualified =
        group.id && !field.key.includes('.') ? `${group.id}.${field.key}` : field.key;
      if (!seenValues.has(canonical)) {
        seenValues.add(canonical);
        options.push({
          value: canonical,
          label: `${field.label} (${qualified})`,
        });
      }
      lookupMap.set(canonical, canonical);
      lookupMap.set(qualified, canonical);
      lookupMap.set(canonical.replace(/\./g, '_'), canonical);
      lookupMap.set(qualified.replace(/\./g, '_'), canonical);
    }
  }

  const explicitPath = ctrl.bindingPath?.trim() || '';
  if (explicitPath) {
    const mapped = lookupMap.get(explicitPath) || explicitPath;
    if (!seenValues.has(mapped)) {
      options.unshift({ value: mapped, label: `${mapped} (自定义路径)` });
    }
    return {
      effectiveBindingPath: mapped,
      matchedByTagFallback: false,
      options,
    };
  }

  const rawTag = ctrl.tag?.trim() || '';
  if (rawTag && lookupMap.has(rawTag)) {
    return {
      effectiveBindingPath: lookupMap.get(rawTag)!,
      matchedByTagFallback: true,
      options,
    };
  }

  return {
    effectiveBindingPath: '',
    matchedByTagFallback: false,
    options,
  };
}

export const DocInspectorPanel: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionManagerService = useDependency(DocSelectionManagerService);
  const sdtService = useDependency(IDocSdtService);
  const ioService = useDependency(IDocIoService);
  const aiService = useDependency(IDocAiCopilotService);
  const featureService = useDependency(IDocsUIFeatureService);
  const localeService = useDependency(LocaleService, Quantity.OPTIONAL);
  const t = (key: string, fallback: string): string => {
    if (!localeService) return fallback;
    try {
      const translated = localeService.t(key);
      return translated && translated !== key ? translated : fallback;
    } catch {
      return fallback;
    }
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

  const [rev, setRev] = useState(0);
  const [newItemLabel, setNewItemLabel] = useState('');
  const [newItemValue, setNewItemValue] = useState('');
  const [newRiskKw, setNewRiskKw] = useState('');
  const [versionLabelInput, setVersionLabelInput] = useState('');
  const [trackInsertInput, setTrackInsertInput] = useState('');
  const [aiFindings, setAiFindings] = useState<IDocAiRiskFinding[] | null>(null);
  const [aiAuditing, setAiAuditing] = useState(false);
  const [aiDraftPrompt, setAiDraftPrompt] = useState('');
  const [aiDraftedClause, setAiDraftedClause] = useState('');
  const [sortTableIdx, setSortTableIdx] = useState(0);
  const [sortColIdx, setSortColIdx] = useState(0);
  const [inlineFormulaInput, setInlineFormulaInput] = useState('=price * qty * 1.13');
  const [inlineFormulaFormat, setInlineFormulaFormat] = useState<DocInlineFormulaFormat>('currency');
  const [bookmarkNameInput, setBookmarkNameInput] = useState('');
  const [findQuery, setFindQuery] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  const [replaceTip, setReplaceTip] = useState('');
  const [targetParaIdx, setTargetParaIdx] = useState(0);
  const [wave2IoTip, setWave2IoTip] = useState('');
  const [newAreaName, setNewAreaName] = useState('补充协议区域');
  const [newCascadeCond, setNewCascadeCond] = useState('contractType == "跨境采购" && amount > 500000');
  const [newCascadeConcept, setNewCascadeConcept] = useState('taxClause');
  const [newNoteText, setNewNoteText] = useState('');
  const [loopTableId, setLoopTableId] = useState('');
  const [loopRowIndex, setLoopRowIndex] = useState(1);
  const [loopListKey, setLoopListKey] = useState('');
  const [loopRepeatHeader, setLoopRepeatHeader] = useState(true);
  const [loopEmptyStrategy, setLoopEmptyStrategy] = useState<DocEmptyRowStrategy>('keep-blank');
  const [loopEmptyPlaceholder, setLoopEmptyPlaceholder] = useState('暂无明细数据');
  const [delimChoice, setDelimChoice] = useState<'tab' | ',' | ';' | '|' | 'custom'>('tab');
  const [customDelim, setCustomDelim] = useState(',');
  const [delimTextInput, setDelimTextInput] = useState('');
  const [tableCellFormulaInput, setTableCellFormulaInput] = useState('=SUM(ABOVE)');
  const [captionCategoryInput, setCaptionCategoryInput] = useState<DocCaptionCategory>('figure');
  const [captionTitleInput, setCaptionTitleInput] = useState('');
  const [selectedCrossRefCapId, setSelectedCrossRefCapId] = useState('');
  const [crossRefDisplayMode, setCrossRefDisplayMode] =
    useState<DocCrossRefDisplayMode>('labelAndNumber');
  const [combineAuthorsInput, setCombineAuthorsInput] = useState('法务张工,财务李工');
  const [combineStatusTip, setCombineStatusTip] = useState('');
  const [citAuthorInput, setCitAuthorInput] = useState('张三, 李四');
  const [citTitleInput, setCitTitleInput] = useState('分布式报表引擎设计');
  const [citVenueInput, setCitVenueInput] = useState('软件学报');
  const [citYearInput, setCitYearInput] = useState('2026');
  const [citSourceType, setCitSourceType] = useState<'J' | 'M' | 'C' | 'EB/OL' | 'S'>('J');
  const [toaShortInput, setToaShortInput] = useState('民法典第509条');
  const [toaLongInput, setToaLongInput] = useState('《中华人民共和国民法典》第五百零九条');
  const [toaCategoryInput, setToaCategoryInput] =
    useState<IDocAuthorityCitation['category']>('statutes');
  const [toaPassimInput, setToaPassimInput] = useState(false);
  const [colGapUnit, setColGapUnit] = useState<'pt' | 'mm'>('pt');
  const [indexTermInput, setIndexTermInput] = useState('数据透视表');
  const [indexCrossRefInput, setIndexCrossRefInput] = useState('');
  const [docxPasswordInput, setDocxPasswordInput] = useState('');
  const [docxCryptoTip, setDocxCryptoTip] = useState('');
  const [tabStopPosInput, setTabStopPosInput] = useState('240');
  const [tabStopAlignInput, setTabStopAlignInput] = useState<DocTabStopAlignment>('decimal');
  const [tabStopLeaderInput, setTabStopLeaderInput] = useState<DocTabStopLeader>('dot');
  const [signerNameInput, setSignerNameInput] = useState('法务总监');
  const [signReasonInput, setSignReasonInput] = useState('合同定稿签章');
  const [signLocationInput, setSignLocationInput] = useState('上海');
  const versionsTick = useObservable(sdtService.versionsChange$, '');

  useEffect(() => {
    const disp = commandService.onCommandExecuted((info) => {
      if (info.id === RichTextEditingMutation.id || info.id.startsWith('yudao-docs')) {
        setRev((v) => v + 1);
      }
    });
    return () => disp.dispose();
  }, [commandService]);

  useEffect(() => {
    if (!unit) return;
    const tbls = listDocTables(unit.getSnapshot());
    if (tbls.length === 0) return;
    const selTbl = tbls.find((t) => t.tableId === loopTableId) ?? tbls[0]!;
    const defaultRow = selTbl.rowCount > 1 ? 1 : 0;
    const clampedRow = Math.min(Math.max(0, loopRowIndex), Math.max(0, selTbl.rowCount - 1));
    const targetRow = loopTableId === selTbl.tableId ? clampedRow : defaultRow;
    if (loopTableId !== selTbl.tableId) {
      setLoopTableId(selTbl.tableId);
      setLoopRowIndex(targetRow);
    } else if (loopRowIndex !== targetRow) {
      setLoopRowIndex(targetRow);
    }
    const meta = sdtService.getTemplateMetadata(unit.getUnitId());
    const cfg = meta.tableRowLoops?.[`${selTbl.tableId}:${targetRow}`];
    if (cfg) {
      setLoopListKey(cfg.listKey || '');
      setLoopRepeatHeader(cfg.repeatHeaderRow ?? true);
      setLoopEmptyStrategy(cfg.emptyStrategy ?? 'keep-blank');
      setLoopEmptyPlaceholder(cfg.emptyPlaceholderText ?? '暂无明细数据');
    } else {
      setLoopListKey('');
      setLoopRepeatHeader(true);
      setLoopEmptyStrategy('keep-blank');
      setLoopEmptyPlaceholder('暂无明细数据');
    }
  }, [unit, loopTableId, loopRowIndex, metaVersion, rev, sdtService]);

  if (!unit) return null;
  void rev;
  void metaVersion;
  void versionsTick;

  const snapshot = unit.getSnapshot();
  const controls = listDocSdtControls(snapshot, { includeSegments: true });
  const tables = listDocTables(snapshot);
  const liveCharts = listLiveDocCharts(snapshot);
  const liveSmartArts = listLiveSmartArts(snapshot);
  const miniSheets = listDocMiniSheets(snapshot);
  const inlineFormulas = listDocInlineFormulas(snapshot);
  const bookmarks = listDocBookmarks(snapshot);
  const captions = listDocCaptions(snapshot);
  const crossRefs = listDocCrossRefs(snapshot);
  const citations = listDocCitations(snapshot);
  const citationStyle = getDocCitationStyleFromSnapshot(snapshot);
  const authorityCitations = listDocAuthorityCitations(snapshot);
  const columnGroupConfig = getColumnGroupConfigFromSnapshot(snapshot);
  const indexEntries = listDocIndexEntries(snapshot);
  const lineNumbering = getDocLineNumberingFromSnapshot(snapshot);
  const docNotes = listDocNotesFromSnapshot(snapshot);
  const fnSettings = getDocNoteSettingsFromSnapshot(snapshot, 'footnote');
  const docAreas = getDocAreasFromSnapshot(snapshot);
  const cascadeRules = getDocCascadeRulesFromSnapshot(snapshot);
  const activeCtrl = controls.find((c) => c.id === activeControlId) ?? null;
  const metadata = sdtService.getTemplateMetadata(unit.getUnitId());
  const activeRole = sdtService.getActiveRole(unit.getUnitId()) || '';
  const currentMode = sdtService.getDocMode(unit.getUnitId());
  const versions = sdtService.listVersionSnapshots(unit.getUnitId());
  const headerFooterSegments = [
    ...Object.keys(snapshot.headers ?? {}).map((id) => ({ id, label: `页眉 (${id})` })),
    ...Object.keys(snapshot.footers ?? {}).map((id) => ({ id, label: `页脚 (${id})` })),
  ];

  const renderRoleSwitcherCard = () => (
    <div className="yudao-doc-section">
      <div className="yudao-doc-section-title">
        <span>多方协同签署角色 (activeRole)</span>
        <span
          style={{
            fontSize: 10.5,
            padding: '1px 6px',
            borderRadius: 999,
            background: activeRole ? '#f3f5ff' : '#eeeff1',
            color: activeRole ? '#2c53f1' : '#7d8698',
            fontWeight: 500,
          }}
        >
          {activeRole ? `当前: ${activeRole}` : '不限角色'}
        </span>
      </div>
      <label className="yudao-doc-field-row">
        <span>切换当前签署角色（在表单填写模式下生效）</span>
        <select
          value={['', 'partyA', 'partyB', 'lawyer'].includes(activeRole) ? activeRole : '__custom__'}
          onChange={(e) => {
            const val = e.target.value;
            if (val === '__custom__') return;
            commandService.syncExecuteCommand(SetDocActiveRoleCommand.id, {
              unitId: unit.getUnitId(),
              role: val || undefined,
            });
            if (val && currentMode === 'design') {
              commandService.syncExecuteCommand(SetDocModeCommand.id, {
                unitId: unit.getUnitId(),
                mode: 'form',
              });
            }
          }}
        >
          <option value="">不限角色（管理员/全量可填）</option>
          <option value="partyA">甲方签署代表 (partyA)</option>
          <option value="partyB">乙方签署代表 (partyB)</option>
          <option value="lawyer">法务合规审阅 (lawyer)</option>
        </select>
      </label>
      <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
        <input
          type="text"
          placeholder="自定义角色标识（如 guarantor）"
          value={activeRole}
          onChange={(e) =>
            commandService.syncExecuteCommand(SetDocActiveRoleCommand.id, {
              unitId: unit.getUnitId(),
              role: e.target.value || undefined,
            })
          }
          style={{
            flex: 1,
            fontSize: 11.5,
            padding: '4px 6px',
            border: '1px solid #e3e5ea',
            borderRadius: 6,
            color: '#1b1c1f',
            background: '#ffffff',
          }}
        />
        <button
          type="button"
          className={`yudao-doc-mini-btn ${currentMode === 'form' ? 'is-soft-primary' : ''}`}
          onClick={() =>
            commandService.syncExecuteCommand(SetDocModeCommand.id, {
              unitId: unit.getUnitId(),
              mode: currentMode === 'form' ? 'design' : 'form',
            })
          }
        >
          {currentMode === 'form' ? '表单模式中' : '切至表单模式'}
        </button>
      </div>
    </div>
  );

  if (!activeCtrl) {
    const validation = validateDocForm(snapshot);
    const readStats = getDocumentStatistics(snapshot);
    const termDiags = checkDocumentSpellingAndTerms(snapshot);
    const paraCount = Math.max(1, snapshot.body?.paragraphs?.length ?? 1);
    const safeParaIdx = Math.min(targetParaIdx, paraCount - 1);
    const activeParaPagination = getParagraphPagination(snapshot, safeParaIdx);
    const activeParaTabStops = getParagraphTabStops(snapshot, safeParaIdx);
    const pageBorderGutter = getDocPageBorderAndGutterFromSnapshot(snapshot);
    const sealVerification = verifyDocSnapshotSignature(snapshot);

    const triggerLegacyDownload = async (fmt: 'rtf' | 'odt' | 'md') => {
      try {
        const bytes = await ioService.exportDoc({
          unitId: unit.getUnitId(),
          snapshot: unit.getSnapshot(),
          format: fmt,
          data: metadata.sampleData,
          target: 'browser',
        });
        const mime =
          fmt === 'rtf'
            ? 'application/rtf'
            : fmt === 'odt'
              ? 'application/vnd.oasis.opendocument.text'
              : 'text/markdown;charset=utf-8';
        const blob = new Blob([bytes.buffer as ArrayBuffer], { type: mime });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `${snapshot.title || 'document'}.${fmt}`;
        a.click();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
        setWave2IoTip(`已导出 .${fmt} 文件`);
      } catch (err: any) {
        setWave2IoTip(`导出失败: ${err?.message || String(err)}`);
      }
    };

    const triggerLegacyImport = () => {
      const input = document.createElement('input');
      input.type = 'file';
      input.accept = '.docx,.doc,.rtf,.odt,.xml,.md,.html,.txt,.json';
      input.onchange = async () => {
        const file = input.files?.[0];
        if (!file) return;
        try {
          const outcome = await ioService.importDocWithReport(file, {
            unitId: unit.getUnitId(),
            target: 'browser',
          });
          if (outcome.documentData.body) {
            commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
              unitId: unit.getUnitId(),
              snapshot: outcome.documentData,
            });
          }
          setWave2IoTip(`已导入「${file.name}」`);
        } catch (err: any) {
          setWave2IoTip(`导入失败: ${err?.message || String(err)}`);
        }
      };
      input.click();
    };

    const triggerMailMergeBatch = async () => {
      try {
        const sampleRecord = metadata.sampleData ?? {};
        const batch = await runMailMergeBatchOnSnapshot(
          unit.getSnapshot(),
          [sampleRecord],
          'html'
        );
        setWave2IoTip(`邮件合并已完成 (${batch.length} 份记录)`);
      } catch (err: any) {
        setWave2IoTip(`邮件合并失败: ${err?.message || String(err)}`);
      }
    };

    return (
      <div className="yudao-doc-inspector">
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">
            <span>文档与结构化概览</span>
            <span
              style={{
                fontSize: 10.5,
                padding: '1px 6px',
                borderRadius: 999,
                background: '#f3f5ff',
                color: '#2c53f1',
                fontWeight: 600,
              }}
            >
              {readStats.wordCount} 词 · 约 {readStats.estimatedReadingMinutes} 分钟
            </span>
          </div>
          <div style={{ fontSize: 12, color: '#4e5565', lineHeight: 1.6 }}>
            <div>
              文档标题：<strong style={{ color: '#1b1c1f', fontWeight: 600 }}>{snapshot.title || '未命名文档'}</strong>
            </div>
            <div>
              结构化控件总数：<strong style={{ color: '#1b1c1f', fontWeight: 600 }}>{controls.length} 个</strong>
            </div>
            <div style={{ fontSize: 11, color: '#7d8698' }}>
              字符 {readStats.charCountNoSpaces}（中文 {readStats.cjkCharCount}）· 段落 {readStats.paragraphCount} · 表格 {readStats.tableCount}
              {termDiags.length > 0 ? ` · 术语/拼写建议 ${termDiags.length} 项` : ''}
            </div>
          </div>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginTop: 4 }}>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(CreateHeaderFooterCommand.id, {
                  unitId: unit.getUnitId(),
                  type: HeaderFooterType.DEFAULT_HEADER,
                })
              }
            >
              + 编辑页眉
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(CreateHeaderFooterCommand.id, {
                  unitId: unit.getUnitId(),
                  type: HeaderFooterType.DEFAULT_FOOTER,
                })
              }
            >
              + 编辑页脚
            </button>
            {headerFooterSegments.length > 0 && features.sdtControls && features.headerFooterSdt && (
              <button
                type="button"
                className="yudao-doc-mini-btn"
                onClick={() =>
                  commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
                    unitId: unit.getUnitId(),
                    segmentId: headerFooterSegments[0].id,
                    spec: {
                      kind: 'text',
                      alias: '页眉编号',
                      tag: 'header_doc_no',
                      lock: 'sdtLocked',
                    },
                  })
                }
              >
                + 页眉/页脚控件
              </button>
            )}
            {features.tableFormulas && (
              <button
                type="button"
                className="yudao-doc-mini-btn"
                onClick={() =>
                  commandService.syncExecuteCommand(EvaluateDocTableFormulasCommand.id, {
                    unitId: unit.getUnitId(),
                  })
                }
              >
                计算表内公式 (SUM/CNMONEY)
              </button>
            )}
            {features.dynamicFields && (
              <button
                type="button"
                className="yudao-doc-mini-btn"
                onClick={() =>
                  commandService.syncExecuteCommand(UpdateAllDocFieldsCommand.id, {
                    unitId: unit.getUnitId(),
                  })
                }
              >
                刷新全部动态域
              </button>
            )}
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(CleanUpDocFormattingCommand.id, {
                  unitId: unit.getUnitId(),
                  options: {
                    removeConsecutiveBlankParagraphs: true,
                    trimLeadingWhitespace: true,
                  },
                })
              }
            >
              一键排版清理
            </button>
            {features.textDirection && (
              <>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(SetDocTextDirectionCommand.id, {
                      unitId: unit.getUnitId(),
                      direction: 'ltr',
                    })
                  }
                >
                  LTR
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(SetDocTextDirectionCommand.id, {
                      unitId: unit.getUnitId(),
                      direction: 'rtl',
                    })
                  }
                >
                  RTL
                </button>
              </>
            )}
          </div>
        </div>

        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">
            <span>查找与替换 (Find & Replace)</span>
            {replaceTip && (
              <span style={{ fontSize: 10.5, color: '#2c53f1', fontWeight: 500 }}>{replaceTip}</span>
            )}
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              placeholder="查找内容"
              value={findQuery}
              onChange={(e) => setFindQuery(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
            <input
              type="text"
              placeholder="替换为"
              value={replaceText}
              onChange={(e) => setReplaceText(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
          </div>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11, color: '#4e5565' }}>
              <input
                type="checkbox"
                checked={matchCase}
                onChange={(e) => setMatchCase(e.target.checked)}
              />
              区分大小写
            </label>
            <button
              type="button"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => {
                if (!findQuery) return;
                commandService.syncExecuteCommand(FindAndReplaceDocTextCommand.id, {
                  unitId: unit.getUnitId(),
                  query: findQuery,
                  replacement: replaceText,
                  options: { matchCase },
                  onResult: (cnt: number) => setReplaceTip(`已替换 ${cnt} 处`),
                });
              }}
            >
              全部替换
            </button>
          </div>
        </div>

        {features.coSigningRoles && renderRoleSwitcherCard()}

        {features.footnotes && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">
            <span>脚注与尾注管理 ({docNotes.length})</span>
            <select
              value={fnSettings.numberFormat}
              onChange={(e) =>
                commandService.syncExecuteCommand(SetDocNoteSettingsCommand.id, {
                  unitId: unit.getUnitId(),
                  noteType: 'footnote',
                  settings: { numberFormat: e.target.value as DocNoteNumberFormat },
                })
              }
              style={{
                width: 88,
                fontSize: 10.5,
                padding: '2px 4px',
                border: '1px solid #e3e5ea',
                borderRadius: 4,
                color: '#31363f',
                background: '#ffffff',
              }}
            >
              <option value="decimal">1, 2, 3</option>
              <option value="lowerRoman">i, ii, iii</option>
              <option value="circled">圆圈序号</option>
            </select>
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              placeholder="输入脚注或尾注注释正文"
              value={newNoteText}
              onChange={(e) => setNewNoteText(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
            <button
              type="button"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => {
                const txt = newNoteText.trim() || '参见附件说明。';
                commandService.syncExecuteCommand(InsertDocFootnoteCommand.id, {
                  unitId: unit.getUnitId(),
                  text: txt,
                });
                setNewNoteText('');
              }}
            >
              + 脚注
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => {
                const txt = newNoteText.trim() || '参见参考文献汇编。';
                commandService.syncExecuteCommand(InsertDocEndnoteCommand.id, {
                  unitId: unit.getUnitId(),
                  text: txt,
                });
                setNewNoteText('');
              }}
            >
              + 尾注
            </button>
          </div>
          {docNotes.map((nt) => (
            <div
              key={nt.id}
              style={{
                display: 'flex',
                alignItems: 'center',
                gap: 5,
                padding: '4px 6px',
                borderRadius: 6,
                border: '1px solid #e3e5ea',
                background: '#ffffff',
                fontSize: 11,
              }}
            >
              <span style={{ fontWeight: 600, color: '#2c53f1', flexShrink: 0 }}>
                [{nt.noteType === 'endnote' ? '尾' : '脚'}{nt.formattedMark || nt.number}]
              </span>
              <input
                type="text"
                value={nt.text}
                onChange={(e) =>
                  commandService.syncExecuteCommand(UpdateDocNoteCommand.id, {
                    unitId: unit.getUnitId(),
                    noteId: nt.id,
                    text: e.target.value,
                  })
                }
                style={{
                  flex: 1,
                  fontSize: 11,
                  padding: '2px 5px',
                  border: '1px solid #eeeff1',
                  borderRadius: 4,
                  color: '#1b1c1f',
                  background: '#f9fafb',
                }}
              />
              <button
                type="button"
                className="yudao-doc-mini-btn is-danger"
                style={{ padding: '1px 5px', fontSize: 10, flexShrink: 0 }}
                onClick={() =>
                  commandService.syncExecuteCommand(DeleteDocNoteCommand.id, {
                    unitId: unit.getUnitId(),
                    noteId: nt.id,
                  })
                }
              >
                删除
              </button>
            </div>
          ))}
        </div>
        )}

        {features.docAreas && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">
            <span>命名子区域 (Area / Zone) ({docAreas.length})</span>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(ApplyDocMacrosCommand.id, {
                  unitId: unit.getUnitId(),
                })
              }
            >
              解析宏变量
            </button>
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              placeholder="新建子区域名称"
              value={newAreaName}
              onChange={(e) => setNewAreaName(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #E3E5EA',
                borderRadius: 6,
                color: '#1B1C1F',
                background: '#FFFFFF',
              }}
            />
            <button
              type="button"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => {
                if (!newAreaName.trim()) return;
                commandService.syncExecuteCommand(InsertDocAreaCommand.id, {
                  unitId: unit.getUnitId(),
                  spec: {
                    name: newAreaName.trim(),
                    mode: 'edit',
                    backgroundColor: '#F9FAFB',
                    borderColor: '#D2DAFA',
                  },
                });
              }}
            >
              + 插入区域
            </button>
          </div>
          {docAreas.length === 0 ? (
            <div style={{ fontSize: 11, color: '#7D8698' }}>
              暂无命名子区域；插入后可按区域独立配置编辑、仅填表或只读锁定模式。
            </div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
              {docAreas.map((area) => (
                <div
                  key={area.id}
                  style={{
                    padding: '6px 8px',
                    borderRadius: 6,
                    border: '1px solid #E3E5EA',
                    background: '#FFFFFF',
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 4,
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
                    <span style={{ fontSize: 11.5, fontWeight: 600, color: '#1B1C1F' }}>
                      {area.name}
                      {area.hide ? ' (已隐藏)' : ` (P${area.startParagraphIndex + 1}-P${area.endParagraphIndex + 1})`}
                    </span>
                    <div style={{ display: 'flex', gap: 4 }}>
                      <button
                        type="button"
                        className="yudao-doc-mini-btn"
                        style={{ padding: '1px 6px', fontSize: 10.5 }}
                        onClick={() =>
                          commandService.syncExecuteCommand(SetDocAreaPropertiesCommand.id, {
                            unitId: unit.getUnitId(),
                            areaId: area.id,
                            patch: { hide: !area.hide },
                          })
                        }
                      >
                        {area.hide ? '恢复显示' : '隐藏'}
                      </button>
                      {area.deletable !== false && (
                        <button
                          type="button"
                          className="yudao-doc-mini-btn is-danger"
                          style={{ padding: '1px 6px', fontSize: 10.5 }}
                          onClick={() =>
                            commandService.syncExecuteCommand(DeleteDocAreaCommand.id, {
                              unitId: unit.getUnitId(),
                              areaId: area.id,
                            })
                          }
                        >
                          删除
                        </button>
                      )}
                    </div>
                  </div>
                  <select
                    value={area.mode}
                    onChange={(e) =>
                      commandService.syncExecuteCommand(SetDocAreaPropertiesCommand.id, {
                        unitId: unit.getUnitId(),
                        areaId: area.id,
                        patch: { mode: e.target.value as DocAreaMode },
                      })
                    }
                    style={{
                      fontSize: 11,
                      padding: '3px 6px',
                      border: '1px solid #E3E5EA',
                      borderRadius: 4,
                      background: '#F9FAFB',
                      color: '#31363F',
                    }}
                  >
                    <option value="edit">自由编辑模式 (edit)</option>
                    <option value="form">仅允许填写内部控件 (form)</option>
                    <option value="readonly">严格只读保护模式 (readonly)</option>
                  </select>
                </div>
              ))}
            </div>
          )}
        </div>
        )}

        {features.cascadeRules && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">
            <span>控件级联规则引擎 (Cascade) ({cascadeRules.length})</span>
          </div>
          <input
            type="text"
            placeholder="触发条件表达式，如 contractType == &quot;跨境采购&quot; && amount > 500000"
            value={newCascadeCond}
            onChange={(e) => setNewCascadeCond(e.target.value)}
            style={{
              fontSize: 11,
              padding: '4px 6px',
              border: '1px solid #E3E5EA',
              borderRadius: 6,
              color: '#1B1C1F',
              background: '#FFFFFF',
            }}
          />
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              placeholder="目标 conceptId (如 taxClause)"
              value={newCascadeConcept}
              onChange={(e) => setNewCascadeConcept(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11,
                padding: '4px 6px',
                border: '1px solid #E3E5EA',
                borderRadius: 6,
                color: '#1B1C1F',
                background: '#FFFFFF',
              }}
            />
            <button
              type="button"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => {
                if (!newCascadeCond.trim() || !newCascadeConcept.trim()) return;
                commandService.syncExecuteCommand(AddDocCascadeRuleCommand.id, {
                  unitId: unit.getUnitId(),
                  rule: {
                    id: `rule_${Date.now().toString(36)}`,
                    conditionExpr: newCascadeCond.trim(),
                    targets: [
                      {
                        conceptId: newCascadeConcept.trim(),
                        effects: { required: true, deletable: false },
                      },
                    ],
                  },
                });
              }}
            >
              + 添加必填规则
            </button>
          </div>
          {cascadeRules.map((rule) => (
            <div
              key={rule.id}
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                gap: 6,
                padding: '4px 6px',
                borderRadius: 6,
                border: '1px solid #E3E5EA',
                background: '#FFFFFF',
                fontSize: 10.5,
                color: '#31363F',
              }}
            >
              <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                {rule.conditionExpr}
              </span>
              <button
                type="button"
                className="yudao-doc-mini-btn is-danger"
                style={{ padding: '1px 5px', fontSize: 10, flexShrink: 0 }}
                onClick={() =>
                  commandService.syncExecuteCommand(RemoveDocCascadeRuleCommand.id, {
                    unitId: unit.getUnitId(),
                    ruleId: rule.id,
                  })
                }
              >
                移除
              </button>
            </div>
          ))}
        </div>
        )}

        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">
            <span>表格操作、排序与跨页表头 ({tables.length})</span>
          </div>
          {tables.length === 0 ? (
            <div style={{ fontSize: 11, color: '#7d8698' }}>
              当前文档无表格；插入表格后可执行行列增删、合并拆分、列排序及跨页重复表头设置。
            </div>
          ) : (
            <>
              <div style={{ display: 'flex', gap: 6 }}>
                <select
                  value={Math.min(sortTableIdx, tables.length - 1)}
                  onChange={(e) => setSortTableIdx(Number(e.target.value))}
                  style={{
                    flex: 1,
                    fontSize: 11.5,
                    padding: '4px 6px',
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    color: '#1b1c1f',
                    background: '#ffffff',
                  }}
                >
                  {tables.map((t, idx) => (
                    <option key={t.tableId} value={idx}>
                      表格 #{idx + 1} ({t.rowCount}行 x {t.colCount}列)
                    </option>
                  ))}
                </select>
                <select
                  value={sortColIdx}
                  onChange={(e) => setSortColIdx(Number(e.target.value))}
                  style={{
                    width: 88,
                    fontSize: 11.5,
                    padding: '4px 6px',
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    color: '#1b1c1f',
                    background: '#ffffff',
                  }}
                >
                  {Array.from(
                    { length: Math.max(1, tables[Math.min(sortTableIdx, tables.length - 1)]?.colCount ?? 1) },
                    (_, cIdx) => (
                      <option key={cIdx} value={cIdx}>
                        第 {cIdx + 1} 列
                      </option>
                    )
                  )}
                </select>
              </div>
              <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => {
                    const idx = Math.min(sortTableIdx, tables.length - 1);
                    const lastRow = Math.max(0, (tables[idx]?.rowCount ?? 1) - 1);
                    commandService.syncExecuteCommand(InsertDocTableRowCommand.id, {
                      unitId: unit.getUnitId(),
                      tableIndex: idx,
                      rowIndex: lastRow,
                      position: 'below',
                    });
                  }}
                >
                  + 下方加行
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => {
                    const idx = Math.min(sortTableIdx, tables.length - 1);
                    const lastRow = Math.max(0, (tables[idx]?.rowCount ?? 1) - 1);
                    commandService.syncExecuteCommand(DeleteDocTableRowCommand.id, {
                      unitId: unit.getUnitId(),
                      tableIndex: idx,
                      rowIndex: lastRow,
                    });
                  }}
                >
                  - 删末行
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => {
                    const idx = Math.min(sortTableIdx, tables.length - 1);
                    commandService.syncExecuteCommand(InsertDocTableColumnCommand.id, {
                      unitId: unit.getUnitId(),
                      tableIndex: idx,
                      colIndex: sortColIdx,
                      position: 'right',
                    });
                  }}
                >
                  + 右侧加列
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => {
                    const idx = Math.min(sortTableIdx, tables.length - 1);
                    commandService.syncExecuteCommand(DeleteDocTableColumnCommand.id, {
                      unitId: unit.getUnitId(),
                      tableIndex: idx,
                      colIndex: sortColIdx,
                    });
                  }}
                >
                  - 删当前列
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => {
                    const idx = Math.min(sortTableIdx, tables.length - 1);
                    commandService.syncExecuteCommand(MergeDocTableCellsCommand.id, {
                      unitId: unit.getUnitId(),
                      tableIndex: idx,
                      startRow: 0,
                      startCol: 0,
                      endRow: 0,
                      endCol: Math.min(1, Math.max(0, (tables[idx]?.colCount ?? 2) - 1)),
                    });
                  }}
                >
                  合并首两格
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => {
                    const idx = Math.min(sortTableIdx, tables.length - 1);
                    commandService.syncExecuteCommand(SplitDocTableCellCommand.id, {
                      unitId: unit.getUnitId(),
                      tableIndex: idx,
                      row: 0,
                      col: 0,
                    });
                  }}
                >
                  拆分首格
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(SortDocTableCommand.id, {
                      unitId: unit.getUnitId(),
                      tableIndex: Math.min(sortTableIdx, tables.length - 1),
                      columnIndex: sortColIdx,
                      direction: 'asc',
                      headerRowCount:
                        tables[Math.min(sortTableIdx, tables.length - 1)]?.headerRowCount ?? 1,
                    })
                  }
                >
                  升序排序
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(SortDocTableCommand.id, {
                      unitId: unit.getUnitId(),
                      tableIndex: Math.min(sortTableIdx, tables.length - 1),
                      columnIndex: sortColIdx,
                      direction: 'desc',
                      headerRowCount:
                        tables[Math.min(sortTableIdx, tables.length - 1)]?.headerRowCount ?? 1,
                    })
                  }
                >
                  降序排序
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn is-soft-primary"
                  onClick={() => {
                    const idx = Math.min(sortTableIdx, tables.length - 1);
                    const curHdr = tables[idx]?.headerRowCount ?? (tables[idx]?.repeatHeaderRow ? 1 : 0);
                    const nextHdr = curHdr > 0 ? 0 : 1;
                    commandService.syncExecuteCommand(SetDocTableRepeatHeaderCommand.id, {
                      unitId: unit.getUnitId(),
                      tableIndex: idx,
                      headerRowCount: nextHdr,
                    });
                  }}
                >
                  {(tables[Math.min(sortTableIdx, tables.length - 1)]?.headerRowCount ?? 0) > 0
                    ? '已开启跨页表头'
                    : '设为跨页重复表头'}
                </button>
                {features.extendedTableBorders && (
                  <>
                    <button
                      type="button"
                      className="yudao-doc-mini-btn"
                      onClick={() =>
                        commandService.syncExecuteCommand(SetDocTableBorderPresetCommand.id, {
                          unitId: unit.getUnitId(),
                          tableIndexOrId: Math.min(sortTableIdx, tables.length - 1),
                          preset: 'all',
                        })
                      }
                    >
                      全框线
                    </button>
                    <button
                      type="button"
                      className="yudao-doc-mini-btn"
                      onClick={() =>
                        commandService.syncExecuteCommand(SetDocTableBorderPresetCommand.id, {
                          unitId: unit.getUnitId(),
                          tableIndexOrId: Math.min(sortTableIdx, tables.length - 1),
                          preset: 'external',
                        })
                      }
                    >
                      外框线
                    </button>
                    <button
                      type="button"
                      className="yudao-doc-mini-btn"
                      onClick={() =>
                        commandService.syncExecuteCommand(SetDocTableBorderPresetCommand.id, {
                          unitId: unit.getUnitId(),
                          tableIndexOrId: Math.min(sortTableIdx, tables.length - 1),
                          preset: 'empty',
                        })
                      }
                    >
                      无框线
                    </button>
                    <button
                      type="button"
                      className="yudao-doc-mini-btn"
                      onClick={() =>
                        commandService.syncExecuteCommand(SetDocTableCellPropertiesCommand.id, {
                          unitId: unit.getUnitId(),
                          tableIndexOrId: Math.min(sortTableIdx, tables.length - 1),
                          rowIndex: 0,
                          colIndex: 0,
                          properties: { slashType: 'forward' },
                        })
                      }
                    >
                      首格斜线
                    </button>
                    <button
                      type="button"
                      data-testid="yudao-table-diag-tl2br"
                      className="yudao-doc-mini-btn"
                      onClick={() =>
                        commandService.syncExecuteCommand(SetDocTableCellPropertiesCommand.id, {
                          unitId: unit.getUnitId(),
                          tableIndexOrId: Math.min(sortTableIdx, tables.length - 1),
                          rowIndex: 0,
                          colIndex: 0,
                          properties: {
                            diagonalDown: { style: 'single', color: '#1B1C1F', sizePt: 0.75 },
                          },
                        })
                      }
                    >
                      左上-右下斜线 (tl2br)
                    </button>
                    <button
                      type="button"
                      data-testid="yudao-table-diag-tr2bl"
                      className="yudao-doc-mini-btn"
                      onClick={() =>
                        commandService.syncExecuteCommand(SetDocTableCellPropertiesCommand.id, {
                          unitId: unit.getUnitId(),
                          tableIndexOrId: Math.min(sortTableIdx, tables.length - 1),
                          rowIndex: 0,
                          colIndex: 0,
                          properties: {
                            diagonalUp: { style: 'single', color: '#1B1C1F', sizePt: 0.75 },
                          },
                        })
                      }
                    >
                      右上-左下斜线 (tr2bl)
                    </button>
                    <button
                      type="button"
                      className="yudao-doc-mini-btn"
                      onClick={() =>
                        commandService.syncExecuteCommand(AutoFitDocTableCommand.id, {
                          unitId: unit.getUnitId(),
                          tableIndexOrId: Math.min(sortTableIdx, tables.length - 1),
                          mode: 'window',
                        })
                      }
                    >
                      自适应页宽
                    </button>
                  </>
                )}
              </div>

              {/* Word Positional Table Formulas (`=SUM(ABOVE)` / `=SUM(LEFT)` / `=AVERAGE(ABOVE)`) */}
              <div
                data-testid="yudao-table-positional-formula-bar"
                style={{
                  borderTop: '1px dashed #e3e5ea',
                  paddingTop: 8,
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 6,
                }}
              >
                <span style={{ fontSize: 11, color: '#4e5565', fontWeight: 500 }}>
                  Word 方位单元格公式 (=SUM(ABOVE) / =SUM(LEFT))
                </span>
                <div style={{ display: 'flex', gap: 6 }}>
                  <input
                    type="text"
                    data-testid="yudao-table-cell-formula-input"
                    value={tableCellFormulaInput}
                    onChange={(e) => setTableCellFormulaInput(e.target.value)}
                    placeholder="=SUM(ABOVE)"
                    style={{
                      flex: 1,
                      fontSize: 11.5,
                      padding: '4px 6px',
                      border: '1px solid #e3e5ea',
                      borderRadius: 6,
                      fontFamily: 'ui-monospace, SFMono-Regular, Menlo, monospace',
                    }}
                  />
                  <button
                    type="button"
                    data-testid="yudao-apply-table-cell-formula"
                    className="yudao-doc-mini-btn is-soft-primary"
                    onClick={() => {
                      const idx = Math.min(sortTableIdx, tables.length - 1);
                      const lastRow = Math.max(0, (tables[idx]?.rowCount ?? 1) - 1);
                      const targetCol = Math.min(
                        sortColIdx,
                        Math.max(0, (tables[idx]?.colCount ?? 1) - 1)
                      );
                      commandService.syncExecuteCommand(SetDocTableCellFormulaCommand.id, {
                        unitId: unit.getUnitId(),
                        tableIndexOrId: idx,
                        rowIndex: lastRow,
                        colIndex: targetCol,
                        formula: tableCellFormulaInput,
                      });
                    }}
                  >
                    末行设公式
                  </button>
                  <button
                    type="button"
                    className="yudao-doc-mini-btn"
                    onClick={() =>
                      commandService.syncExecuteCommand(RecalculateDocTableFormulasCommand.id, {
                        unitId: unit.getUnitId(),
                      })
                    }
                  >
                    重算
                  </button>
                </div>
              </div>
            </>
          )}

          {/* Text <-> Table Delimiter Conversion */}
          <div
            data-testid="yudao-text-table-convert-bar"
            style={{
              borderTop: '1px dashed #e3e5ea',
              paddingTop: 8,
              display: 'flex',
              flexDirection: 'column',
              gap: 6,
            }}
          >
            <span style={{ fontSize: 11, color: '#4e5565', fontWeight: 500 }}>
              文本与表格互转 (Tab / 逗号 / 分号 / 竖线)
            </span>
            <div style={{ display: 'flex', gap: 6, alignItems: 'center', flexWrap: 'wrap' }}>
              <select
                data-testid="yudao-delim-select"
                value={delimChoice}
                onChange={(e) =>
                  setDelimChoice(e.target.value as 'tab' | ',' | ';' | '|' | 'custom')
                }
                style={{
                  fontSize: 11.5,
                  padding: '4px 6px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 6,
                  background: '#ffffff',
                }}
              >
                <option value="tab">制表符 (Tab)</option>
                <option value=",">逗号 (,)</option>
                <option value=";">分号 (;)</option>
                <option value="|">竖线 (|)</option>
                <option value="custom">自定义分隔符</option>
              </select>
              {delimChoice === 'custom' && (
                <input
                  type="text"
                  value={customDelim}
                  onChange={(e) => setCustomDelim(e.target.value)}
                  placeholder="分隔符"
                  style={{
                    width: 60,
                    fontSize: 11.5,
                    padding: '4px 6px',
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                  }}
                />
              )}
              <button
                type="button"
                data-testid="yudao-convert-text-to-table-btn"
                className="yudao-doc-mini-btn is-soft-primary"
                onClick={() => {
                  const delim =
                    delimChoice === 'tab'
                      ? DataStreamTreeTokenType.TAB
                      : delimChoice === 'custom'
                        ? customDelim || ','
                        : delimChoice;
                  commandService.syncExecuteCommand(ConvertTextToTableCommand.id, {
                    unitId: unit.getUnitId(),
                    text: delimTextInput.trim() || undefined,
                    delimiter: delim,
                  });
                }}
              >
                文本转表格
              </button>
              {tables.length > 0 && (
                <button
                  type="button"
                  data-testid="yudao-convert-table-to-text-btn"
                  className="yudao-doc-mini-btn"
                  onClick={() => {
                    const delim =
                      delimChoice === 'tab'
                        ? DataStreamTreeTokenType.TAB
                        : delimChoice === 'custom'
                          ? customDelim || ','
                          : delimChoice;
                    commandService.syncExecuteCommand(ConvertTableToTextCommand.id, {
                      unitId: unit.getUnitId(),
                      tableIndexOrId: Math.min(sortTableIdx, tables.length - 1),
                      delimiter: delim,
                    });
                  }}
                >
                  表格转文本
                </button>
              )}
            </div>
            <textarea
              rows={2}
              value={delimTextInput}
              onChange={(e) => setDelimTextInput(e.target.value)}
              placeholder="可选：直接粘贴分隔文本（留空则转换当前选区或光标段落）"
              style={{
                fontSize: 11,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                background: '#ffffff',
                resize: 'vertical',
              }}
            />
          </div>
        </div>

        {/* Embedded Native OOXML Charts, SmartArt & Live Calculable Mini-Sheets Card */}
        <div className="yudao-doc-section" data-testid="yudao-charts-minisheets-card">
          <div className="yudao-doc-section-title">
            <span>
              内嵌图表、智能图示与计算表 ({liveCharts.length + liveSmartArts.length + miniSheets.length})
            </span>
            <div style={{ display: 'flex', gap: 4 }}>
              <button
                type="button"
                data-testid="yudao-inspector-new-chart"
                className="yudao-doc-mini-btn is-soft-primary"
                style={{ padding: '2px 6px', fontSize: 10.5 }}
                onClick={() => featureService.openChartEditor('__new__')}
              >
                + 图表
              </button>
              <button
                type="button"
                data-testid="yudao-inspector-new-smartart"
                className="yudao-doc-mini-btn is-soft-primary"
                style={{ padding: '2px 6px', fontSize: 10.5 }}
                onClick={() => featureService.openSmartArtEditor('__new__')}
              >
                + 智能图示
              </button>
              <button
                type="button"
                data-testid="yudao-inspector-new-minisheet"
                className="yudao-doc-mini-btn is-soft-primary"
                style={{ padding: '2px 6px', fontSize: 10.5 }}
                onClick={() => featureService.openMiniSheetEditor('__new__')}
              >
                + 计算表
              </button>
            </div>
          </div>
          {liveCharts.length === 0 && liveSmartArts.length === 0 && miniSheets.length === 0 ? (
            <div style={{ fontSize: 11, color: '#7d8698' }}>
              支持原生 Word OOXML 图表、SmartArt 层级结构图示及实时公式计算表。
            </div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
              {liveCharts.map((ch) => (
                <div
                  key={ch.id}
                  style={{
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'center',
                    padding: '4px 8px',
                    borderRadius: 6,
                    background: '#ffffff',
                    border: '1px solid #e3e5ea',
                  }}
                >
                  <span style={{ fontSize: 11.5, color: '#1b1c1f', fontWeight: 500 }}>
                    {ch.title || '数据图表'} ({ch.chartType})
                  </span>
                  <button
                    type="button"
                    data-testid={`yudao-inspector-edit-chart-${ch.id}`}
                    className="yudao-doc-mini-btn is-soft-primary"
                    style={{ padding: '2px 7px', fontSize: 10.5 }}
                    onClick={() => featureService.openChartEditor(ch.id)}
                  >
                    编辑图表数据
                  </button>
                </div>
              ))}
              {liveSmartArts.map((sa) => (
                <div
                  key={sa.id}
                  style={{
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'center',
                    padding: '4px 8px',
                    borderRadius: 6,
                    background: '#ffffff',
                    border: '1px solid #e3e5ea',
                  }}
                >
                  <span style={{ fontSize: 11.5, color: '#1b1c1f', fontWeight: 500 }}>
                    {sa.title || '智能结构图示'} ({sa.layout})
                  </span>
                  <button
                    type="button"
                    data-testid={`yudao-inspector-edit-smartart-${sa.id}`}
                    className="yudao-doc-mini-btn is-soft-primary"
                    style={{ padding: '2px 7px', fontSize: 10.5 }}
                    onClick={() => featureService.openSmartArtEditor(sa.id)}
                  >
                    编辑图示节点
                  </button>
                </div>
              ))}
              {miniSheets.map((ms) => (
                <div
                  key={ms.id}
                  style={{
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'center',
                    padding: '4px 8px',
                    borderRadius: 6,
                    background: '#ffffff',
                    border: '1px solid #e3e5ea',
                  }}
                >
                  <span style={{ fontSize: 11.5, color: '#1b1c1f', fontWeight: 500 }}>
                    {ms.title || '内嵌计算表'} ({ms.rows}x{ms.cols})
                  </span>
                  <button
                    type="button"
                    data-testid={`yudao-inspector-edit-minisheet-${ms.id}`}
                    className="yudao-doc-mini-btn is-soft-primary"
                    style={{ padding: '2px 7px', fontSize: 10.5 }}
                    onClick={() => featureService.openMiniSheetEditor(ms.id)}
                  >
                    编辑计算表
                  </button>
                </div>
              ))}
            </div>
          )}
        </div>

        {tables.length > 0 && (() => {
          const activeLoopTable = tables.find((t) => t.tableId === loopTableId) ?? tables[0]!;
          const activeLoopRowIdx = Math.min(
            Math.max(0, loopRowIndex),
            Math.max(0, activeLoopTable.rowCount - 1)
          );
          const existingLoop = metadata.tableRowLoops?.[`${activeLoopTable.tableId}:${activeLoopRowIdx}`];
          const suggestedListKeys = Array.from(
            new Set([
              ...(metadata.datasets ?? []).map((ds) => ds.id).filter(Boolean),
              ...Object.entries(metadata.sampleData ?? {})
                .filter(([, val]) => Array.isArray(val))
                .map(([key]) => key),
            ])
          );
          const allBoundLoops = Object.values(metadata.tableRowLoops ?? {});

          return (
            <div className="yudao-doc-section" data-testid="yudao-table-row-loops-card">
              <div className="yudao-doc-section-title">
                <span>表格明细行循环 (tableRowLoops)</span>
                {allBoundLoops.length > 0 && (
                  <span
                    style={{
                      fontSize: 10.5,
                      padding: '1px 6px',
                      borderRadius: 999,
                      background: '#f3f5ff',
                      color: '#2c53f1',
                      fontWeight: 500,
                    }}
                  >
                    已绑 {allBoundLoops.length} 行
                  </span>
                )}
              </div>

              <div style={{ display: 'flex', gap: 6 }}>
                <select
                  data-testid="yudao-loop-table-select"
                  value={activeLoopTable.tableId}
                  onChange={(e) => {
                    const nextTbl = tables.find((t) => t.tableId === e.target.value) ?? tables[0]!;
                    setLoopTableId(nextTbl.tableId);
                    setLoopRowIndex(nextTbl.rowCount > 1 ? 1 : 0);
                  }}
                  style={{
                    flex: 1,
                    fontSize: 11.5,
                    padding: '4px 6px',
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    color: '#1b1c1f',
                    background: '#ffffff',
                  }}
                >
                  {tables.map((t, idx) => (
                    <option key={t.tableId} value={t.tableId}>
                      表格 #{idx + 1} ({t.tableId}, {t.rowCount}行)
                    </option>
                  ))}
                </select>
                <select
                  data-testid="yudao-loop-row-select"
                  value={activeLoopRowIdx}
                  onChange={(e) => setLoopRowIndex(Number(e.target.value))}
                  style={{
                    width: 120,
                    fontSize: 11.5,
                    padding: '4px 6px',
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    color: '#1b1c1f',
                    background: '#ffffff',
                  }}
                >
                  {activeLoopTable.rows.map((r) => (
                    <option key={r.rowIndex} value={r.rowIndex}>
                      第 {r.rowIndex + 1} 行 (row {r.rowIndex}){r.loopConfig ? ` [${r.loopConfig.listKey}]` : ''}
                    </option>
                  ))}
                </select>
              </div>

              <label className="yudao-doc-field-row">
                <span>绑定列表数据集键 (listKey)</span>
                <input
                  type="text"
                  data-testid="yudao-loop-listkey-input"
                  placeholder="如 items 或 order.items"
                  value={loopListKey}
                  onChange={(e) => setLoopListKey(e.target.value)}
                />
              </label>

              {suggestedListKeys.length > 0 && (
                <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap', alignItems: 'center' }}>
                  <span style={{ fontSize: 10.5, color: '#7d8698' }}>快捷推荐：</span>
                  {suggestedListKeys.map((candKey) => (
                    <button
                      key={candKey}
                      type="button"
                      className={`yudao-doc-mini-btn ${loopListKey === candKey ? 'is-soft-primary' : ''}`}
                      style={{ padding: '1px 6px', fontSize: 10.5 }}
                      onClick={() => setLoopListKey(candKey)}
                    >
                      {candKey}
                    </button>
                  ))}
                </div>
              )}

              <label
                style={{
                  display: 'flex',
                  alignItems: 'center',
                  gap: 6,
                  fontSize: 11.5,
                  color: '#31363f',
                  cursor: 'pointer',
                }}
              >
                <input
                  type="checkbox"
                  data-testid="yudao-loop-repeat-header"
                  checked={loopRepeatHeader}
                  onChange={(e) => setLoopRepeatHeader(e.target.checked)}
                />
                <span>重复表头 (repeatHeaderRow)</span>
              </label>

              <label className="yudao-doc-field-row">
                <span>空数据策略 (emptyStrategy)</span>
                <select
                  data-testid="yudao-loop-empty-strategy"
                  value={loopEmptyStrategy}
                  onChange={(e) => setLoopEmptyStrategy(e.target.value as DocEmptyRowStrategy)}
                >
                  <option value="keep-blank">保留空行 (keep-blank)</option>
                  <option value="placeholder">空数据占位文本 (placeholder)</option>
                  <option value="remove">移除明细行 (remove)</option>
                </select>
              </label>

              {loopEmptyStrategy === 'placeholder' && (
                <label className="yudao-doc-field-row">
                  <span>空数据占位文本 (emptyPlaceholderText)</span>
                  <input
                    type="text"
                    data-testid="yudao-loop-empty-placeholder"
                    placeholder="如 暂无明细数据"
                    value={loopEmptyPlaceholder}
                    onChange={(e) => setLoopEmptyPlaceholder(e.target.value)}
                  />
                </label>
              )}

              <div style={{ display: 'flex', gap: 6 }}>
                <button
                  type="button"
                  data-testid="yudao-loop-save-btn"
                  className="yudao-doc-mini-btn is-primary"
                  style={{ flex: 1 }}
                  disabled={!loopListKey.trim()}
                  onClick={() =>
                    commandService.syncExecuteCommand(SetDocTableRowLoopCommand.id, {
                      unitId: unit.getUnitId(),
                      tableId: activeLoopTable.tableId,
                      rowIndex: activeLoopRowIdx,
                      config: {
                        listKey: loopListKey.trim(),
                        repeatHeaderRow: loopRepeatHeader,
                        emptyStrategy: loopEmptyStrategy,
                        ...(loopEmptyStrategy === 'placeholder'
                          ? { emptyPlaceholderText: loopEmptyPlaceholder || '暂无明细数据' }
                          : {}),
                      },
                    })
                  }
                >
                  {existingLoop ? '更新明细循环绑定' : '保存明细循环绑定'}
                </button>
                <button
                  type="button"
                  data-testid="yudao-loop-clear-btn"
                  className="yudao-doc-mini-btn"
                  disabled={!existingLoop}
                  onClick={() =>
                    commandService.syncExecuteCommand(SetDocTableRowLoopCommand.id, {
                      unitId: unit.getUnitId(),
                      tableId: activeLoopTable.tableId,
                      rowIndex: activeLoopRowIdx,
                      config: null,
                    })
                  }
                >
                  清除绑定
                </button>
              </div>

              {allBoundLoops.length > 0 && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                  {allBoundLoops.map((item) => (
                    <div
                      key={`${item.tableId}:${item.rowIndex}`}
                      style={{
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        fontSize: 10.5,
                        padding: '3px 6px',
                        borderRadius: 5,
                        background: '#f9fafb',
                        border: '1px solid #e3e5ea',
                        color: '#4e5565',
                      }}
                    >
                      <span>
                        <code>{item.tableId}</code> 第 {item.rowIndex + 1} 行 -&gt;{' '}
                        <code>{item.listKey}</code> ({item.emptyStrategy || 'keep-blank'})
                      </span>
                      <button
                        type="button"
                        className="yudao-doc-mini-btn is-danger"
                        style={{ padding: '1px 5px', fontSize: 10 }}
                        onClick={() =>
                          commandService.syncExecuteCommand(SetDocTableRowLoopCommand.id, {
                            unitId: unit.getUnitId(),
                            tableId: item.tableId,
                            rowIndex: item.rowIndex,
                            config: null,
                          })
                        }
                      >
                        移除
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          );
        })()}

        {features.paragraphAdvancedLayout && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">
            <span>段落分页控制与制表位前导符</span>
          </div>
          <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
            <span style={{ fontSize: 11, color: '#4e5565' }}>目标段落：</span>
            <select
              value={safeParaIdx}
              onChange={(e) => setTargetParaIdx(Number(e.target.value))}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '3px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            >
              {Array.from({ length: Math.min(30, paraCount) }, (_, idx) => (
                <option key={idx} value={idx}>
                  第 {idx + 1} 段
                </option>
              ))}
            </select>
          </div>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
            <button
              type="button"
              className={`yudao-doc-mini-btn ${activeParaPagination.keepNext ? 'is-soft-primary' : ''}`}
              onClick={() =>
                commandService.syncExecuteCommand(SetParagraphPaginationCommand.id, {
                  unitId: unit.getUnitId(),
                  paragraphIndex: safeParaIdx,
                  spec: { keepNext: !activeParaPagination.keepNext },
                })
              }
            >
              与下段同页 (keepNext)
            </button>
            <button
              type="button"
              className={`yudao-doc-mini-btn ${activeParaPagination.keepLines ? 'is-soft-primary' : ''}`}
              onClick={() =>
                commandService.syncExecuteCommand(SetParagraphPaginationCommand.id, {
                  unitId: unit.getUnitId(),
                  paragraphIndex: safeParaIdx,
                  spec: { keepLines: !activeParaPagination.keepLines },
                })
              }
            >
              段中不分页 (keepLines)
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(SetParagraphTabStopsCommand.id, {
                  unitId: unit.getUnitId(),
                  paragraphIndex: safeParaIdx,
                  tabStops: [{ positionPt: 440, alignment: 'right', leader: 'dot' }],
                })
              }
            >
              点状制表位前导符
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(SetParagraphBorderAndShadingCommand.id, {
                  unitId: unit.getUnitId(),
                  paragraphIndex: safeParaIdx,
                  spec: {
                    leftBorder: '2pt single #2C53F1',
                    shadingFill: '#F9FAFB',
                    paddingPt: 6,
                  },
                })
              }
            >
              段落边框底纹
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(InsertHorizontalDividerCommand.id, {
                  unitId: unit.getUnitId(),
                  style: 'single',
                })
              }
            >
              + 水平分隔线
            </button>
          </div>
          <div
            data-testid="yudao-tab-stops-controls"
            style={{
              display: 'flex',
              flexDirection: 'column',
              gap: 5,
              marginTop: 6,
              paddingTop: 6,
              borderTop: '1px dashed #e3e5ea',
            }}
          >
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', fontSize: 11, color: '#4e5565' }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4, fontWeight: 500 }}>
                <svg width="12" height="12" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                  <path d="M2 3.5H14M6 7.5H14M10 11.5H14M3.5 6V9M7.5 10V13" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
                </svg>
                {t('yudaoDocs.proPanel.tabStopTitle', '自定义制表位管理')} ({activeParaTabStops.length})
              </span>
              {activeParaTabStops.length > 0 && (
                <button
                  type="button"
                  data-testid="yudao-clear-tab-stops-btn"
                  className="yudao-doc-mini-btn"
                  style={{ padding: '1px 5px', fontSize: 10 }}
                  onClick={() =>
                    commandService.syncExecuteCommand(SetParagraphTabStopsCommand.id, {
                      unitId: unit.getUnitId(),
                      paragraphIndex: safeParaIdx,
                      tabStops: [],
                    })
                  }
                >
                  {t('yudaoDocs.proPanel.clearTabStopsBtn', '清空制表位')}
                </button>
              )}
            </div>
            <div style={{ display: 'flex', gap: 4, alignItems: 'center', flexWrap: 'wrap' }}>
              <input
                type="number"
                min={0}
                max={720}
                step={10}
                data-testid="yudao-tab-stop-pos-input"
                title={t('yudaoDocs.proPanel.tabPositionLabel', '位置(pt)')}
                value={tabStopPosInput}
                onChange={(e) => setTabStopPosInput(e.target.value)}
                style={{
                  width: 56,
                  fontSize: 11,
                  padding: '3px 5px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 5,
                  background: '#ffffff',
                }}
              />
              <select
                data-testid="yudao-tab-stop-align-select"
                value={tabStopAlignInput}
                onChange={(e) => setTabStopAlignInput(e.target.value as DocTabStopAlignment)}
                style={{
                  flex: 1,
                  minWidth: 92,
                  fontSize: 10.5,
                  padding: '3px 4px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 5,
                  background: '#ffffff',
                }}
              >
                <option value="left">{t('yudaoDocs.proPanel.tabAlignLeft', '左对齐 (left)')}</option>
                <option value="center">{t('yudaoDocs.proPanel.tabAlignCenter', '居中 (center)')}</option>
                <option value="right">{t('yudaoDocs.proPanel.tabAlignRight', '右对齐 (right)')}</option>
                <option value="decimal">{t('yudaoDocs.proPanel.tabAlignDecimal', '小数点对齐 (decimal)')}</option>
                <option value="bar">{t('yudaoDocs.proPanel.tabAlignBar', '竖线制表位 (bar)')}</option>
              </select>
              <select
                data-testid="yudao-tab-stop-leader-select"
                value={tabStopLeaderInput}
                onChange={(e) => setTabStopLeaderInput(e.target.value as DocTabStopLeader)}
                style={{
                  width: 84,
                  fontSize: 10.5,
                  padding: '3px 4px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 5,
                  background: '#ffffff',
                }}
              >
                <option value="none">{t('yudaoDocs.proPanel.tabLeaderNone', '无 (none)')}</option>
                <option value="dot">{t('yudaoDocs.proPanel.tabLeaderDot', '点状 (dot)')}</option>
                <option value="hyphen">{t('yudaoDocs.proPanel.tabLeaderHyphen', '短横线 (hyphen)')}</option>
                <option value="underscore">{t('yudaoDocs.proPanel.tabLeaderUnderscore', '下划线 (underscore)')}</option>
              </select>
              <button
                type="button"
                data-testid="yudao-add-tab-stop-btn"
                className="yudao-doc-mini-btn is-soft-primary"
                onClick={() => {
                  const posPt = Math.max(0, Number(tabStopPosInput) || 0);
                  const filtered = activeParaTabStops.filter((ts) => Math.abs(ts.positionPt - posPt) > 0.5);
                  commandService.syncExecuteCommand(SetParagraphTabStopsCommand.id, {
                    unitId: unit.getUnitId(),
                    paragraphIndex: safeParaIdx,
                    tabStops: [
                      ...filtered,
                      {
                        positionPt: posPt,
                        alignment: tabStopAlignInput,
                        leader: tabStopLeaderInput,
                      },
                    ],
                  });
                }}
              >
                + {t('yudaoDocs.proPanel.addTabStopBtn', '添加制表位')}
              </button>
            </div>
            {activeParaTabStops.length > 0 && (
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}>
                {activeParaTabStops.map((ts, tIdx) => (
                  <span
                    key={`${ts.positionPt}_${ts.alignment}_${tIdx}`}
                    data-testid="yudao-tab-stop-chip"
                    style={{
                      display: 'inline-flex',
                      alignItems: 'center',
                      gap: 4,
                      fontSize: 10.5,
                      padding: '2px 6px',
                      borderRadius: 4,
                      background: '#f3f5ff',
                      color: '#2c53f1',
                      border: '1px solid #dbe2ff',
                    }}
                  >
                    <span>
                      {ts.positionPt}pt · {ts.alignment}
                      {ts.leader && ts.leader !== 'none' ? ` · ${ts.leader}` : ''}
                    </span>
                    <button
                      type="button"
                      aria-label="Remove tab stop"
                      onClick={() =>
                        commandService.syncExecuteCommand(SetParagraphTabStopsCommand.id, {
                          unitId: unit.getUnitId(),
                          paragraphIndex: safeParaIdx,
                          tabStops: activeParaTabStops.filter((_, idx) => idx !== tIdx),
                        })
                      }
                      style={{
                        border: 'none',
                        background: 'transparent',
                        color: '#4e5565',
                        cursor: 'pointer',
                        padding: 0,
                        display: 'inline-flex',
                      }}
                    >
                      <svg width="10" height="10" viewBox="0 0 12 12" fill="none" aria-hidden="true">
                        <path d="M3 3L9 9M9 3L3 9" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
                      </svg>
                    </button>
                  </span>
                ))}
              </div>
            )}
          </div>
        </div>
        )}

        {/* Multi-Column (`多栏分栏`) Layout Configuration Card */}
        {(() => {
          const activeColCount = columnGroupConfig?.columnCount ?? 1;
          const activeGapPt = columnGroupConfig?.gapPt ?? 24;
          const activeSepLine = Boolean(columnGroupConfig?.separatorLine);
          const activeRatios = columnGroupConfig?.widthRatios ?? [];
          const isLeftNarrow =
            activeColCount === 2 &&
            !columnGroupConfig?.equalWidth &&
            activeRatios.length === 2 &&
            activeRatios[0]! < activeRatios[1]!;
          const isRightNarrow =
            activeColCount === 2 &&
            !columnGroupConfig?.equalWidth &&
            activeRatios.length === 2 &&
            activeRatios[0]! > activeRatios[1]!;
          const displayedGap =
            colGapUnit === 'mm'
              ? Number((activeGapPt / 2.83465).toFixed(1))
              : Number(activeGapPt.toFixed(1));

          const applyColumnPreset = (
            count: 1 | 2 | 3 | 4,
            ratios?: number[],
            equalWidth = true
          ) => {
            if (count === 1) {
              commandService.syncExecuteCommand(SetDocColumnsCommand.id, {
                unitId: unit.getUnitId(),
                columnCount: 1,
              });
              return;
            }
            const opts = {
              gapPt: activeGapPt,
              widthRatios:
                ratios ?? Array.from({ length: count }, () => Number((1 / count).toFixed(4))),
              equalWidth,
              separatorLine: activeSepLine,
            };
            commandService.syncExecuteCommand(InsertDocColumnGroupCommand.id, {
              unitId: unit.getUnitId(),
              columnCount: count,
              options: opts,
            });
          };

          return (
            <div className="yudao-doc-section" data-testid="yudao-multi-column-card">
              <div className="yudao-doc-section-title">
                <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                  <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                    <rect x="2" y="2.5" width="5" height="11" rx="1" stroke="#2c53f1" strokeWidth="1.3" />
                    <rect x="9" y="2.5" width="5" height="11" rx="1" stroke="#2c53f1" strokeWidth="1.3" />
                  </svg>
                  {t('yudaoDocs.proPanel.multiColumnTitle', '多栏分栏版式配置')}
                </span>
                <span
                  data-testid="yudao-multi-column-status"
                  style={{
                    fontSize: 10.5,
                    padding: '1px 6px',
                    borderRadius: 999,
                    background: activeColCount > 1 ? '#f3f5ff' : '#eeeff1',
                    color: activeColCount > 1 ? '#2c53f1' : '#7d8698',
                    fontWeight: 500,
                  }}
                >
                  {activeColCount > 1 ? `${activeColCount} 栏` : '单栏'}
                </span>
              </div>
              <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap' }}>
                <button
                  type="button"
                  data-testid="yudao-column-preset-1"
                  className={`yudao-doc-mini-btn ${activeColCount === 1 ? 'is-soft-primary' : ''}`}
                  onClick={() => applyColumnPreset(1)}
                >
                  {t('yudaoDocs.proPanel.colSingle', '单栏 (1)')}
                </button>
                <button
                  type="button"
                  data-testid="yudao-column-preset-2"
                  className={`yudao-doc-mini-btn ${activeColCount === 2 && !isLeftNarrow && !isRightNarrow ? 'is-soft-primary' : ''}`}
                  onClick={() => applyColumnPreset(2)}
                >
                  {t('yudaoDocs.proPanel.colDouble', '双栏 (2)')}
                </button>
                <button
                  type="button"
                  data-testid="yudao-column-preset-3"
                  className={`yudao-doc-mini-btn ${activeColCount === 3 ? 'is-soft-primary' : ''}`}
                  onClick={() => applyColumnPreset(3)}
                >
                  {t('yudaoDocs.proPanel.colTriple', '三栏 (3)')}
                </button>
                <button
                  type="button"
                  data-testid="yudao-column-preset-4"
                  className={`yudao-doc-mini-btn ${activeColCount === 4 ? 'is-soft-primary' : ''}`}
                  onClick={() => applyColumnPreset(4)}
                >
                  {t('yudaoDocs.proPanel.colQuad', '四栏 (4)')}
                </button>
                <button
                  type="button"
                  data-testid="yudao-column-preset-left-narrow"
                  className={`yudao-doc-mini-btn ${isLeftNarrow ? 'is-soft-primary' : ''}`}
                  onClick={() => applyColumnPreset(2, [0.35, 0.65], false)}
                >
                  {t('yudaoDocs.proPanel.colLeftNarrow', '偏左双栏')}
                </button>
                <button
                  type="button"
                  data-testid="yudao-column-preset-right-narrow"
                  className={`yudao-doc-mini-btn ${isRightNarrow ? 'is-soft-primary' : ''}`}
                  onClick={() => applyColumnPreset(2, [0.65, 0.35], false)}
                >
                  {t('yudaoDocs.proPanel.colRightNarrow', '偏右双栏')}
                </button>
              </div>
              <div style={{ display: 'flex', gap: 6, alignItems: 'center', flexWrap: 'wrap' }}>
                <label style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11 }}>
                  <span style={{ color: '#4e5565', whiteSpace: 'nowrap' }}>
                    {t('yudaoDocs.proPanel.colGapLabel', '栏间距')}
                  </span>
                  <input
                    type="number"
                    min={0}
                    max={144}
                    step={colGapUnit === 'mm' ? 0.5 : 2}
                    data-testid="yudao-column-gap-input"
                    value={displayedGap}
                    onChange={(e) => {
                      const raw = Math.max(0, Number(e.target.value) || 0);
                      const nextGapPt =
                        colGapUnit === 'mm' ? Number((raw * 2.83465).toFixed(2)) : raw;
                      if (columnGroupConfig) {
                        commandService.syncExecuteCommand(UpdateDocColumnGroupCommand.id, {
                          unitId: unit.getUnitId(),
                          patch: { gapPt: nextGapPt },
                        });
                      } else {
                        commandService.syncExecuteCommand(InsertDocColumnGroupCommand.id, {
                          unitId: unit.getUnitId(),
                          columnCount: 2,
                          options: { gapPt: nextGapPt, separatorLine: activeSepLine },
                        });
                      }
                    }}
                    style={{
                      width: 54,
                      fontSize: 11,
                      padding: '2px 4px',
                      border: '1px solid #e3e5ea',
                      borderRadius: 4,
                      background: '#ffffff',
                    }}
                  />
                  <select
                    data-testid="yudao-column-gap-unit-select"
                    value={colGapUnit}
                    onChange={(e) => setColGapUnit(e.target.value as 'pt' | 'mm')}
                    style={{
                      fontSize: 10.5,
                      padding: '2px 4px',
                      border: '1px solid #e3e5ea',
                      borderRadius: 4,
                      background: '#ffffff',
                    }}
                  >
                    <option value="pt">pt</option>
                    <option value="mm">mm</option>
                  </select>
                </label>
                <label
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: 4,
                    fontSize: 11,
                    color: '#31363f',
                    cursor: 'pointer',
                  }}
                >
                  <input
                    type="checkbox"
                    data-testid="yudao-column-separator-checkbox"
                    checked={activeSepLine}
                    onChange={(e) => {
                      const nextSep = e.target.checked;
                      if (columnGroupConfig) {
                        commandService.syncExecuteCommand(UpdateDocColumnGroupCommand.id, {
                          unitId: unit.getUnitId(),
                          patch: { separatorLine: nextSep },
                        });
                      } else {
                        commandService.syncExecuteCommand(InsertDocColumnGroupCommand.id, {
                          unitId: unit.getUnitId(),
                          columnCount: 2,
                          options: { gapPt: activeGapPt, separatorLine: nextSep },
                        });
                      }
                    }}
                  />
                  <span>{t('yudaoDocs.proPanel.colSeparatorLine', '栏间分隔线')}</span>
                </label>
                {columnGroupConfig && (
                  <button
                    type="button"
                    data-testid="yudao-remove-column-group-btn"
                    className="yudao-doc-mini-btn"
                    style={{ marginLeft: 'auto', fontSize: 10.5, padding: '2px 6px' }}
                    onClick={() =>
                      commandService.syncExecuteCommand(DeleteDocColumnGroupCommand.id, {
                        unitId: unit.getUnitId(),
                      })
                    }
                  >
                    {t('yudaoDocs.proPanel.removeColumnsBtn', '取消分栏')}
                  </button>
                )}
              </div>
            </div>
          );
        })()}

        {/* Page Borders & Binding Gutter (`<w:pgBorders>` & `<w:pgMar w:gutter>`) */}
        <div className="yudao-doc-section" data-testid="yudao-page-border-gutter-card">
          <div className="yudao-doc-section-title">
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
              <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                <rect x="2.5" y="2" width="11" height="12" rx="1.5" stroke="#2c53f1" strokeWidth="1.4" />
                <path d="M5 2V14" stroke="#7d8698" strokeWidth="1.1" strokeDasharray="1.5 1.5" />
              </svg>
              {t('yudaoDocs.proPanel.pageBorderTitle', '页面边框与装订线')}
            </span>
            <span
              style={{
                fontSize: 10.5,
                padding: '1px 6px',
                borderRadius: 999,
                background:
                  pageBorderGutter.borderStyle !== 'none' || pageBorderGutter.gutterPt > 0
                    ? '#f3f5ff'
                    : '#eeeff1',
                color:
                  pageBorderGutter.borderStyle !== 'none' || pageBorderGutter.gutterPt > 0
                    ? '#2c53f1'
                    : '#7d8698',
                fontWeight: 500,
              }}
            >
              {pageBorderGutter.borderStyle !== 'none'
                ? `${pageBorderGutter.borderStyle} · ${pageBorderGutter.borderWidthPt}pt`
                : 'none'}
              {pageBorderGutter.gutterPt > 0 ? ` · gutter ${pageBorderGutter.gutterPt}pt` : ''}
            </span>
          </div>
          <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11, flex: 1 }}>
              <span style={{ color: '#4e5565', whiteSpace: 'nowrap' }}>
                {t('yudaoDocs.proPanel.borderStyleLabel', '边框样式')}
              </span>
              <select
                data-testid="yudao-page-border-style-select"
                value={pageBorderGutter.borderStyle}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetDocPageBorderAndGutterCommand.id, {
                    unitId: unit.getUnitId(),
                    config: {
                      ...pageBorderGutter,
                      borderStyle: e.target.value as DocPageBorderStyle,
                    },
                  })
                }
                style={{
                  flex: 1,
                  fontSize: 11,
                  padding: '2px 4px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 4,
                  background: '#ffffff',
                }}
              >
                <option value="none">{t('yudaoDocs.proPanel.borderStyleNone', '无边框 (none)')}</option>
                <option value="single">{t('yudaoDocs.proPanel.borderStyleSingle', '单实线 (single)')}</option>
                <option value="double">{t('yudaoDocs.proPanel.borderStyleDouble', '双实线 (double)')}</option>
                <option value="dashed">{t('yudaoDocs.proPanel.borderStyleDashed', '虚线 (dashed)')}</option>
              </select>
            </label>
            <label style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11 }}>
              <span style={{ color: '#4e5565', whiteSpace: 'nowrap' }}>
                {t('yudaoDocs.proPanel.borderWidthLabel', '线宽(pt)')}
              </span>
              <input
                type="number"
                min={0.5}
                max={12}
                step={0.5}
                data-testid="yudao-page-border-width-input"
                value={pageBorderGutter.borderWidthPt}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetDocPageBorderAndGutterCommand.id, {
                    unitId: unit.getUnitId(),
                    config: {
                      ...pageBorderGutter,
                      borderWidthPt: Math.max(0.5, Number(e.target.value) || 1),
                    },
                  })
                }
                style={{
                  width: 50,
                  fontSize: 11,
                  padding: '2px 4px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 4,
                  background: '#ffffff',
                }}
              />
            </label>
            <input
              type="color"
              data-testid="yudao-page-border-color-input"
              title={t('yudaoDocs.proPanel.borderColorLabel', '边框颜色')}
              value={pageBorderGutter.borderColor}
              onChange={(e) =>
                commandService.syncExecuteCommand(SetDocPageBorderAndGutterCommand.id, {
                  unitId: unit.getUnitId(),
                  config: {
                    ...pageBorderGutter,
                    borderColor: e.target.value,
                  },
                })
              }
              style={{
                width: 24,
                height: 22,
                padding: 0,
                border: '1px solid #e3e5ea',
                borderRadius: 4,
                background: '#ffffff',
                cursor: 'pointer',
              }}
            />
          </div>
          <div style={{ display: 'flex', gap: 6, alignItems: 'center', flexWrap: 'wrap' }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11, flex: 1 }}>
              <span style={{ color: '#4e5565', whiteSpace: 'nowrap' }}>
                {t('yudaoDocs.proPanel.borderScopeLabel', '应用范围')}
              </span>
              <select
                data-testid="yudao-page-border-scope-select"
                value={pageBorderGutter.scope}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetDocPageBorderAndGutterCommand.id, {
                    unitId: unit.getUnitId(),
                    config: {
                      ...pageBorderGutter,
                      scope: e.target.value as DocPageBorderScope,
                    },
                  })
                }
                style={{
                  flex: 1,
                  fontSize: 10.5,
                  padding: '2px 4px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 4,
                  background: '#ffffff',
                }}
              >
                <option value="allPages">{t('yudaoDocs.proPanel.scopeAllPages', '整篇文档 (allPages)')}</option>
                <option value="firstPageOnly">{t('yudaoDocs.proPanel.scopeFirstPageOnly', '仅首页 (firstPageOnly)')}</option>
              </select>
            </label>
            <label style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11 }}>
              <span style={{ color: '#4e5565', whiteSpace: 'nowrap' }}>
                {t('yudaoDocs.proPanel.gutterWidthLabel', '装订线(pt)')}
              </span>
              <input
                type="number"
                min={0}
                max={144}
                step={2}
                data-testid="yudao-gutter-width-input"
                value={pageBorderGutter.gutterPt}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetDocPageBorderAndGutterCommand.id, {
                    unitId: unit.getUnitId(),
                    config: {
                      ...pageBorderGutter,
                      gutterPt: Math.max(0, Number(e.target.value) || 0),
                    },
                  })
                }
                style={{
                  width: 48,
                  fontSize: 11,
                  padding: '2px 4px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 4,
                  background: '#ffffff',
                }}
              />
            </label>
            <select
              data-testid="yudao-gutter-position-select"
              title={t('yudaoDocs.proPanel.gutterPositionLabel', '装订位置')}
              value={pageBorderGutter.gutterPosition}
              onChange={(e) =>
                commandService.syncExecuteCommand(SetDocPageBorderAndGutterCommand.id, {
                  unitId: unit.getUnitId(),
                  config: {
                    ...pageBorderGutter,
                    gutterPosition: e.target.value as 'left' | 'top',
                  },
                })
              }
              style={{
                width: 78,
                fontSize: 10.5,
                padding: '2px 4px',
                border: '1px solid #e3e5ea',
                borderRadius: 4,
                background: '#ffffff',
              }}
            >
              <option value="left">{t('yudaoDocs.proPanel.gutterPosLeft', '左侧 (left)')}</option>
              <option value="top">{t('yudaoDocs.proPanel.gutterPosTop', '顶部 (top)')}</option>
            </select>
          </div>
        </div>

        {/* Page Margin Line Numbers (`正文页边行号 <w:lnNumType>`) */}
        <div className="yudao-doc-section" data-testid="yudao-line-numbering-card">
          <div className="yudao-doc-section-title">
            <span>正文页边行号 (&lt;w:lnNumType&gt;)</span>
            <span
              style={{
                fontSize: 10.5,
                padding: '1px 6px',
                borderRadius: 999,
                background: lineNumbering.enabled ? '#f3f5ff' : '#eeeff1',
                color: lineNumbering.enabled ? '#2c53f1' : '#7d8698',
                fontWeight: 500,
              }}
            >
              {lineNumbering.enabled ? '已启用' : '未启用'}
            </span>
          </div>
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8 }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 11.5, cursor: 'pointer' }}>
              <input
                type="checkbox"
                data-testid="yudao-linenum-enable-checkbox"
                checked={Boolean(lineNumbering.enabled)}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetDocLineNumberingCommand.id, {
                    unitId: unit.getUnitId(),
                    config: {
                      ...lineNumbering,
                      enabled: e.target.checked,
                    },
                  })
                }
              />
              <span>启用行号</span>
            </label>
            <label style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11 }}>
              <span style={{ color: '#4e5565' }}>起始号</span>
              <input
                type="number"
                min={1}
                data-testid="yudao-linenum-start-input"
                value={lineNumbering.start ?? 1}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetDocLineNumberingCommand.id, {
                    unitId: unit.getUnitId(),
                    config: {
                      ...lineNumbering,
                      enabled: Boolean(lineNumbering.enabled ?? true),
                      start: Math.max(1, Number(e.target.value) || 1),
                    },
                  })
                }
                style={{
                  width: 54,
                  fontSize: 11,
                  padding: '2px 5px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 4,
                  background: '#ffffff',
                }}
              />
            </label>
          </div>
          <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11, flex: 1 }}>
              <span style={{ color: '#4e5565', whiteSpace: 'nowrap' }}>步长</span>
              <select
                data-testid="yudao-linenum-step-select"
                value={lineNumbering.countBy ?? 1}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetDocLineNumberingCommand.id, {
                    unitId: unit.getUnitId(),
                    config: {
                      ...lineNumbering,
                      enabled: Boolean(lineNumbering.enabled ?? true),
                      countBy: Math.max(1, Number(e.target.value) || 1),
                    },
                  })
                }
                style={{
                  flex: 1,
                  fontSize: 11,
                  padding: '3px 5px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 4,
                  background: '#ffffff',
                }}
              >
                <option value={1}>1 (逐行显示)</option>
                <option value={5}>5 (每 5 行)</option>
                <option value={10}>10 (每 10 行)</option>
              </select>
            </label>
            <label style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 11, flex: 1.3 }}>
              <span style={{ color: '#4e5565', whiteSpace: 'nowrap' }}>重编方式</span>
              <select
                data-testid="yudao-linenum-restart-select"
                value={lineNumbering.restart ?? 'newPage'}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetDocLineNumberingCommand.id, {
                    unitId: unit.getUnitId(),
                    config: {
                      ...lineNumbering,
                      enabled: Boolean(lineNumbering.enabled ?? true),
                      restart: e.target.value as DocLineNumberRestart,
                    },
                  })
                }
                style={{
                  flex: 1,
                  fontSize: 11,
                  padding: '3px 5px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 4,
                  background: '#ffffff',
                }}
              >
                <option value="newPage">每页重编</option>
                <option value="continuous">连续编号</option>
                <option value="newSection">每节重编</option>
              </select>
            </label>
          </div>
        </div>

        {/* Auto-Numbered Captions, Table of Figures & Cross-References */}
        <div className="yudao-doc-section" data-testid="yudao-captions-xrefs-card">
          <div className="yudao-doc-section-title">
            <span>题注、图表目录与交叉引用 ({captions.length})</span>
            <div style={{ display: 'flex', gap: 4 }}>
              <button
                type="button"
                data-testid="yudao-refresh-captions-xrefs-btn"
                className="yudao-doc-mini-btn"
                style={{ padding: '2px 6px', fontSize: 10.5 }}
                onClick={() =>
                  commandService.syncExecuteCommand(RefreshDocCaptionsAndCrossRefsCommand.id, {
                    unitId: unit.getUnitId(),
                  })
                }
              >
                刷新编号
              </button>
              <button
                type="button"
                data-testid="yudao-build-tof-btn"
                className="yudao-doc-mini-btn is-soft-primary"
                style={{ padding: '2px 6px', fontSize: 10.5 }}
                onClick={() =>
                  commandService.syncExecuteCommand(BuildDocTableOfFiguresCommand.id, {
                    unitId: unit.getUnitId(),
                    category: 'all',
                  })
                }
              >
                生成图表目录
              </button>
            </div>
          </div>

          <div style={{ display: 'flex', gap: 4 }}>
            <select
              data-testid="yudao-caption-category-select"
              value={captionCategoryInput}
              onChange={(e) => setCaptionCategoryInput(e.target.value as DocCaptionCategory)}
              style={{
                width: 76,
                fontSize: 11,
                padding: '3px 4px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                background: '#ffffff',
              }}
            >
              <option value="figure">图</option>
              <option value="table">表</option>
              <option value="equation">公式</option>
            </select>
            <input
              type="text"
              data-testid="yudao-caption-title-input"
              placeholder="题注标题（如：系统总体架构）"
              value={captionTitleInput}
              onChange={(e) => setCaptionTitleInput(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                background: '#ffffff',
              }}
            />
            <button
              type="button"
              data-testid="yudao-insert-caption-btn"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => {
                commandService.syncExecuteCommand(InsertDocCaptionCommand.id, {
                  unitId: unit.getUnitId(),
                  category: captionCategoryInput,
                  title: captionTitleInput.trim(),
                });
                setCaptionTitleInput('');
              }}
            >
              + 题注
            </button>
          </div>

          {captions.length > 0 && (
            <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
              <select
                data-testid="yudao-xref-target-select"
                value={
                  captions.some((c) => c.id === selectedCrossRefCapId)
                    ? selectedCrossRefCapId
                    : captions[0]!.id
                }
                onChange={(e) => setSelectedCrossRefCapId(e.target.value)}
                style={{
                  flex: 1.2,
                  fontSize: 11,
                  padding: '3px 5px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 6,
                  background: '#ffffff',
                }}
              >
                {captions.map((c) => (
                  <option key={c.id} value={c.id}>
                    {c.prefixLabel} {c.seqNumber}
                    {c.title ? `：${c.title}` : ''}
                  </option>
                ))}
              </select>
              <select
                data-testid="yudao-xref-mode-select"
                value={crossRefDisplayMode}
                onChange={(e) => setCrossRefDisplayMode(e.target.value as DocCrossRefDisplayMode)}
                style={{
                  width: 90,
                  fontSize: 11,
                  padding: '3px 4px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 6,
                  background: '#ffffff',
                }}
              >
                <option value="labelAndNumber">标签+编号</option>
                <option value="fullCaption">完整题注</option>
                <option value="pageNumber">所在页码</option>
              </select>
              <button
                type="button"
                data-testid="yudao-insert-xref-btn"
                className="yudao-doc-mini-btn is-soft-primary"
                onClick={() => {
                  const targetId = captions.some((c) => c.id === selectedCrossRefCapId)
                    ? selectedCrossRefCapId
                    : captions[0]?.id;
                  if (!targetId) return;
                  commandService.syncExecuteCommand(InsertDocCrossRefCommand.id, {
                    unitId: unit.getUnitId(),
                    targetCaptionId: targetId,
                    displayMode: crossRefDisplayMode,
                  });
                }}
              >
                + 引用
              </button>
            </div>
          )}

          {captions.length === 0 ? (
            <div style={{ fontSize: 11, color: '#7d8698' }}>
              支持自动重编号题注（图 1 / 表 1）、图表目录及 <code>SEQ</code> / <code>REF</code> 交叉引用自动刷新。
            </div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
              {captions.map((cap) => (
                <div
                  key={cap.id}
                  style={{
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'center',
                    fontSize: 11,
                    padding: '3px 7px',
                    borderRadius: 5,
                    background: '#ffffff',
                    border: '1px solid #e3e5ea',
                  }}
                >
                  <span style={{ color: '#1b1c1f', fontWeight: 500 }}>
                    {cap.prefixLabel} {cap.seqNumber}
                    {cap.title ? `：${cap.title}` : ''}
                  </span>
                  <span style={{ color: '#7d8698', fontSize: 10 }}>@{cap.anchorIndex}</span>
                </div>
              ))}
              {crossRefs.length > 0 && (
                <div style={{ fontSize: 10.5, color: '#4e5565' }}>
                  已关联交叉引用 ({crossRefs.length})：
                  {crossRefs.map((xr) => xr.renderedText).join('、')}
                </div>
              )}
            </div>
          )}
        </div>

        {features.legacyFormatIo && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">
            <span>邮件合并与多格式兼容 (.doc/.rtf/.odt)</span>
            {wave2IoTip && (
              <span style={{ fontSize: 10.5, color: '#2c53f1', fontWeight: 500 }}>{wave2IoTip}</span>
            )}
          </div>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
            <button
              type="button"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={triggerMailMergeBatch}
            >
              邮件合并批量生成
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={triggerLegacyImport}
            >
              导入 .doc/.rtf/.odt
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => triggerLegacyDownload('rtf')}
            >
              导出 .rtf
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => triggerLegacyDownload('odt')}
            >
              导出 .odt
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => triggerLegacyDownload('md')}
            >
              导出 .md
            </button>
          </div>
        </div>
        )}

        {features.inlineFormulas && (
          <div className="yudao-doc-section" data-testid="yudao-live-formula-card">
          <div className="yudao-doc-section-title">
            <span>行内与跨表实时公式 ({inlineFormulas.length})</span>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              style={{ padding: '2px 6px', fontSize: 10.5 }}
              onClick={() => {
                commandService.syncExecuteCommand(RecalculateAllDocLiveFormulasCommand.id, {
                  unitId: unit.getUnitId(),
                });
                commandService.syncExecuteCommand(RecalculateDocInlineFormulasCommand.id, {
                  unitId: unit.getUnitId(),
                });
              }}
            >
              重算全部
            </button>
          </div>
          <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap' }}>
            {[
              { label: '=SUM(Table1!...)', expr: '=SUM(Table1!B2:B5)' },
              { label: '=AVERAGE(Table0!...)', expr: '=AVERAGE(Table0!B2:B5)' },
              { label: '=CNMONEY(...)', expr: '=CNMONEY(SUM(Table1!B2:B5))' },
              { label: '跨工作簿引用', expr: "='[Budget]Sheet1'!C5" },
            ].map((preset) => (
              <button
                key={preset.label}
                type="button"
                className="yudao-doc-mini-btn"
                style={{ padding: '1px 6px', fontSize: 10 }}
                onClick={() => setInlineFormulaInput(preset.expr)}
              >
                {preset.label}
              </button>
            ))}
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              data-testid="yudao-live-formula-input"
              placeholder="例如 =SUM(Table1!B2:B10) 或 ='[Budget]Sheet1'!C5"
              value={inlineFormulaInput}
              onChange={(e) => setInlineFormulaInput(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
            <select
              value={inlineFormulaFormat}
              onChange={(e) => setInlineFormulaFormat(e.target.value as DocInlineFormulaFormat)}
              style={{
                width: 82,
                fontSize: 11,
                padding: '3px 4px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            >
              <option value="number">数值</option>
              <option value="currency">金额 ¥</option>
              <option value="percent">百分比</option>
              <option value="cnmoney">大写金额</option>
            </select>
            <button
              type="button"
              data-testid="yudao-insert-live-formula-btn"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => {
                if (!inlineFormulaInput.trim()) return;
                commandService.syncExecuteCommand(InsertDocLiveFormulaCommand.id, {
                  unitId: unit.getUnitId(),
                  expression: inlineFormulaInput.trim(),
                  options: {
                    format: inlineFormulaFormat,
                  },
                }) ||
                  commandService.syncExecuteCommand(InsertDocInlineFormulaCommand.id, {
                    unitId: unit.getUnitId(),
                    spec: {
                      formula: inlineFormulaInput.trim(),
                      format: inlineFormulaFormat,
                    },
                  });
              }}
            >
              + 插入
            </button>
          </div>
          {inlineFormulas.map((fml) => (
            <div
              key={fml.id}
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                gap: 6,
                padding: '4px 7px',
                borderRadius: 6,
                background: '#f9fafb',
                border: '1px solid #e3e5ea',
                fontSize: 11,
              }}
            >
              <span style={{ color: '#4e5565', fontFamily: 'ui-monospace, SFMono-Regular, Menlo, monospace', flex: 1, overflow: 'hidden', textOverflow: 'ellipsis' }}>
                {fml.formula}
              </span>
              <span style={{ fontWeight: 600, color: '#2c53f1' }}>{fml.value}</span>
              <button
                type="button"
                className="yudao-doc-mini-btn"
                style={{ padding: '1px 5px', fontSize: 10 }}
                onClick={() =>
                  commandService.syncExecuteCommand(RemoveDocLiveFormulaCommand.id, {
                    unitId: unit.getUnitId(),
                    id: fml.id,
                  })
                }
              >
                删除
              </button>
            </div>
          ))}
          </div>
        )}

        <div className="yudao-doc-section" data-testid="yudao-citations-bibliography-card">
          <div className="yudao-doc-section-title">
            <span>引文与参考文献 ({citations.length})</span>
            <select
              data-testid="yudao-citation-style-select"
              value={citationStyle}
              onChange={(e) =>
                commandService.syncExecuteCommand(SetDocCitationStyleCommand.id, {
                  unitId: unit.getUnitId(),
                  style: e.target.value as CitationStyle,
                })
              }
              style={{
                fontSize: 10.5,
                padding: '2px 5px',
                border: '1px solid #e3e5ea',
                borderRadius: 5,
                background: '#ffffff',
                color: '#1b1c1f',
              }}
            >
              {DOC_CITATION_STYLES.map((styleKey) => {
                const styleLabels: Record<CitationStyle, string> = {
                  GBT7714: 'GB/T 7714',
                  APA: 'APA (7th)',
                  IEEE: 'IEEE',
                  MLA: 'MLA (9th)',
                  Chicago: 'Chicago',
                  Harvard: 'Harvard',
                  Vancouver: 'Vancouver',
                  AMA: 'AMA',
                  Turabian: 'Turabian',
                  Bluebook: 'Bluebook',
                  OSCOLA: 'OSCOLA',
                  ACS: 'ACS',
                };
                return (
                  <option key={styleKey} value={styleKey}>
                    {styleLabels[styleKey] || styleKey}
                  </option>
                );
              })}
            </select>
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <input
              type="text"
              placeholder="作者（如 张三, 李四）"
              value={citAuthorInput}
              onChange={(e) => setCitAuthorInput(e.target.value)}
              style={{ fontSize: 11, padding: '3px 6px', border: '1px solid #e3e5ea', borderRadius: 5 }}
            />
            <input
              type="text"
              placeholder="文献题名"
              value={citTitleInput}
              onChange={(e) => setCitTitleInput(e.target.value)}
              style={{ fontSize: 11, padding: '3px 6px', border: '1px solid #e3e5ea', borderRadius: 5 }}
            />
            <input
              type="text"
              placeholder="期刊/出版方"
              value={citVenueInput}
              onChange={(e) => setCitVenueInput(e.target.value)}
              style={{ fontSize: 11, padding: '3px 6px', border: '1px solid #e3e5ea', borderRadius: 5 }}
            />
            <div style={{ display: 'flex', gap: 4 }}>
              <input
                type="text"
                placeholder="年份"
                value={citYearInput}
                onChange={(e) => setCitYearInput(e.target.value)}
                style={{ width: 54, fontSize: 11, padding: '3px 5px', border: '1px solid #e3e5ea', borderRadius: 5 }}
              />
              <select
                value={citSourceType}
                onChange={(e) => setCitSourceType(e.target.value as 'J' | 'M' | 'C' | 'EB/OL' | 'S')}
                style={{ flex: 1, fontSize: 10.5, padding: '2px 4px', border: '1px solid #e3e5ea', borderRadius: 5 }}
              >
                <option value="J">[J] 期刊</option>
                <option value="M">[M] 专著</option>
                <option value="C">[C] 会议</option>
                <option value="EB/OL">[EB/OL]</option>
                <option value="S">[S] 标准</option>
              </select>
            </div>
          </div>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
            <button
              type="button"
              data-testid="yudao-insert-citation-btn"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => {
                if (!citTitleInput.trim()) return;
                const src: IDocCitationSource = {
                  id: `cit_${Date.now().toString(36)}`,
                  author: citAuthorInput.trim() || '佚名',
                  title: citTitleInput.trim(),
                  year: citYearInput.trim() || '2026',
                  sourceType: citSourceType,
                  ...(citSourceType === 'J'
                    ? { journal: citVenueInput.trim() }
                    : citSourceType === 'C'
                      ? { conferenceName: citVenueInput.trim() }
                      : { publisher: citVenueInput.trim() }),
                };
                commandService.syncExecuteCommand(InsertDocCitationCommand.id, {
                  unitId: unit.getUnitId(),
                  source: src,
                  style: citationStyle,
                });
              }}
            >
              + 插入引文
            </button>
            <button
              type="button"
              data-testid="yudao-insert-bibliography-btn"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(InsertDocBibliographyCommand.id, {
                  unitId: unit.getUnitId(),
                  title: '参考文献',
                  style: citationStyle,
                })
              }
            >
              生成参考文献
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(RefreshDocCitationsAndBibliographyCommand.id, {
                  unitId: unit.getUnitId(),
                  style: citationStyle,
                })
              }
            >
              刷新引文格式
            </button>
          </div>
        </div>

        <div className="yudao-doc-section" data-testid="yudao-table-of-authorities-card">
          <div className="yudao-doc-section-title">
            <span>
              {t('yudaoDocs.proPanel.toaTitle', '法规判例引证表 (TA / TOA)')} ({authorityCitations.length})
            </span>
            <button
              type="button"
              data-testid="yudao-update-toa-btn"
              className="yudao-doc-mini-btn"
              style={{ padding: '2px 6px', fontSize: 10.5 }}
              onClick={() =>
                commandService.syncExecuteCommand(UpdateDocTableOfAuthoritiesCommand.id, {
                  unitId: unit.getUnitId(),
                })
              }
            >
              {t('yudaoDocs.proPanel.updateToaBtn', '刷新引证表')}
            </button>
          </div>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
            <div style={{ display: 'flex', gap: 4 }}>
              <input
                type="text"
                data-testid="yudao-toa-short-input"
                placeholder={t('yudaoDocs.proPanel.toaShortPlaceholder', '简称引证（如 民法典第509条）')}
                value={toaShortInput}
                onChange={(e) => setToaShortInput(e.target.value)}
                style={{ flex: 1, fontSize: 11, padding: '3px 6px', border: '1px solid #e3e5ea', borderRadius: 5 }}
              />
              <select
                data-testid="yudao-toa-category-select"
                value={toaCategoryInput}
                onChange={(e) =>
                  setToaCategoryInput(e.target.value as IDocAuthorityCitation['category'])
                }
                style={{ width: 132, fontSize: 10.5, padding: '2px 4px', border: '1px solid #e3e5ea', borderRadius: 5 }}
              >
                <option value="cases">{t('yudaoDocs.proPanel.toaCategoryCases', '判例与裁判文书 (cases)')}</option>
                <option value="statutes">{t('yudaoDocs.proPanel.toaCategoryStatutes', '法律与法规 (statutes)')}</option>
                <option value="otherAuthorities">{t('yudaoDocs.proPanel.toaCategoryOther', '其他权威引证 (otherAuthorities)')}</option>
                <option value="rules">{t('yudaoDocs.proPanel.toaCategoryRules', '规则与司法解释 (rules)')}</option>
                <option value="treatises">{t('yudaoDocs.proPanel.toaCategoryTreatises', '专著与学术文献 (treatises)')}</option>
                <option value="regulations">{t('yudaoDocs.proPanel.toaCategoryRegulations', '规章与标准规范 (regulations)')}</option>
                <option value="constitutionalProvisions">{t('yudaoDocs.proPanel.toaCategoryConstitutional', '宪法性条款 (constitutionalProvisions)')}</option>
              </select>
            </div>
            <input
              type="text"
              data-testid="yudao-toa-long-input"
              placeholder={t('yudaoDocs.proPanel.toaLongPlaceholder', '完整引证（如 《中华人民共和国民法典》第509条）')}
              value={toaLongInput}
              onChange={(e) => setToaLongInput(e.target.value)}
              style={{ fontSize: 11, padding: '3px 6px', border: '1px solid #e3e5ea', borderRadius: 5 }}
            />
          </div>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
            <button
              type="button"
              data-testid="yudao-mark-authority-btn"
              className="yudao-doc-mini-btn"
              onClick={() => {
                if (!toaShortInput.trim()) return;
                commandService.syncExecuteCommand(MarkDocAuthorityCitationCommand.id, {
                  unitId: unit.getUnitId(),
                  options: {
                    shortCitation: toaShortInput.trim(),
                    longCitation: toaLongInput.trim() || toaShortInput.trim(),
                    category: toaCategoryInput,
                    passim: toaPassimInput,
                  },
                });
              }}
            >
              {t('yudaoDocs.proPanel.markAuthorityBtn', '+ 标记引证 (TA)')}
            </button>
            <button
              type="button"
              data-testid="yudao-insert-toa-btn"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() =>
                commandService.syncExecuteCommand(InsertDocTableOfAuthoritiesCommand.id, {
                  unitId: unit.getUnitId(),
                  options: {
                    category: 'all',
                    includePassim: true,
                    leader: 'dot',
                  },
                })
              }
            >
              {t('yudaoDocs.proPanel.insertToaBtn', '插入引证表')}
            </button>
            <label
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 4,
                fontSize: 10.5,
                color: '#4e5565',
                cursor: 'pointer',
                marginLeft: 'auto',
              }}
            >
              <input
                type="checkbox"
                data-testid="yudao-toa-passim-checkbox"
                checked={toaPassimInput}
                onChange={(e) => setToaPassimInput(e.target.checked)}
              />
              <span>{t('yudaoDocs.proPanel.toaPassimLabel', 'passim')}</span>
            </label>
          </div>
          {authorityCitations.length > 0 && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
              {authorityCitations.map((entry) => (
                <div
                  key={entry.id}
                  data-testid="yudao-toa-entry-item"
                  style={{
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'center',
                    gap: 6,
                    padding: '4px 7px',
                    borderRadius: 5,
                    background: '#ffffff',
                    border: '1px solid #e3e5ea',
                    fontSize: 11,
                  }}
                >
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontWeight: 600, color: '#1b1c1f' }}>
                      {entry.shortCitation}
                      <span style={{ color: '#7d8698', fontWeight: 400, marginLeft: 5, fontSize: 10 }}>
                        [{entry.category}]
                      </span>
                    </div>
                    <div
                      style={{
                        color: '#4e5565',
                        fontSize: 10.5,
                        overflow: 'hidden',
                        textOverflow: 'ellipsis',
                        whiteSpace: 'nowrap',
                      }}
                    >
                      {entry.longCitation}
                    </div>
                  </div>
                  <button
                    type="button"
                    data-testid="yudao-remove-authority-btn"
                    className="yudao-doc-mini-btn"
                    style={{ padding: '1px 5px', fontSize: 10 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(RemoveDocAuthorityCitationCommand.id, {
                        unitId: unit.getUnitId(),
                        id: entry.id,
                      })
                    }
                  >
                    {t('yudaoDocs.proPanel.removeAuthorityBtn', '移除')}
                  </button>
                </div>
              ))}
            </div>
          )}
        </div>

        <div className="yudao-doc-section" data-testid="yudao-term-index-card">
          <div className="yudao-doc-section-title">
            <span>术语索引管理 (XE / INDEX · {indexEntries.length})</span>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              style={{ padding: '2px 6px', fontSize: 10.5 }}
              onClick={() =>
                commandService.syncExecuteCommand(RefreshDocTermIndexCommand.id, {
                  unitId: unit.getUnitId(),
                })
              }
            >
              刷新索引
            </button>
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              data-testid="yudao-index-term-input"
              placeholder="术语词条（如 数据透视表）"
              value={indexTermInput}
              onChange={(e) => setIndexTermInput(e.target.value)}
              style={{ flex: 1, fontSize: 11, padding: '3px 6px', border: '1px solid #e3e5ea', borderRadius: 5 }}
            />
            <input
              type="text"
              placeholder="另见（可选，如 交叉分析）"
              value={indexCrossRefInput}
              onChange={(e) => setIndexCrossRefInput(e.target.value)}
              style={{ flex: 1, fontSize: 11, padding: '3px 6px', border: '1px solid #e3e5ea', borderRadius: 5 }}
            />
          </div>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
            <button
              type="button"
              data-testid="yudao-mark-index-entry-btn"
              className="yudao-doc-mini-btn"
              onClick={() => {
                if (!indexTermInput.trim()) return;
                commandService.syncExecuteCommand(MarkDocIndexEntryCommand.id, {
                  unitId: unit.getUnitId(),
                  spec: {
                    term: indexTermInput.trim(),
                    ...(indexCrossRefInput.trim() ? { crossRefSee: indexCrossRefInput.trim() } : {}),
                  },
                });
              }}
            >
              + 标记索引项 (XE)
            </button>
            <button
              type="button"
              data-testid="yudao-insert-term-index-btn"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() =>
                commandService.syncExecuteCommand(InsertDocTermIndexCommand.id, {
                  unitId: unit.getUnitId(),
                  options: { title: '术语索引', groupByInitial: true },
                })
              }
            >
              插入术语索引
            </button>
          </div>
        </div>

        <div className="yudao-doc-section" data-testid="yudao-docx-password-card">
          <div className="yudao-doc-section-title">
            <span>DOCX 密码加密保护 (AES-256)</span>
            {docxCryptoTip && (
              <span style={{ fontSize: 10.5, color: '#2c53f1', fontWeight: 500 }}>{docxCryptoTip}</span>
            )}
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="password"
              data-testid="yudao-docx-password-input"
              placeholder="设置或输入 .docx 密码"
              value={docxPasswordInput}
              onChange={(e) => setDocxPasswordInput(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
            <button
              type="button"
              data-testid="yudao-export-encrypted-docx-btn"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => {
                if (!docxPasswordInput) {
                  setDocxCryptoTip('请先输入加密密码');
                  return;
                }
                try {
                  const encBytes = exportDocxBytes(unit.getSnapshot(), {
                    password: docxPasswordInput,
                  });
                  if (typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function') {
                    const ab = encBytes.buffer.slice(
                      encBytes.byteOffset,
                      encBytes.byteOffset + encBytes.byteLength
                    ) as ArrayBuffer;
                    const blob = new Blob([ab], {
                      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                    });
                    const url = URL.createObjectURL(blob);
                    const a = document.createElement('a');
                    a.href = url;
                    a.download = `${snapshot.title || 'document'}_encrypted.docx`;
                    a.click();
                    setTimeout(() => URL.revokeObjectURL(url), 1000);
                  }
                  setDocxCryptoTip('已加密导出 .docx');
                } catch (err: any) {
                  setDocxCryptoTip(`加密失败: ${err?.message || String(err)}`);
                }
              }}
            >
              加密导出 .docx
            </button>
          </div>
        </div>

        {features.bookmarks && (
        <div className="yudao-doc-section" data-testid="yudao-bookmarks-card">
          <div className="yudao-doc-section-title">
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
              <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                <path
                  d="M4 2.5H12C12.55 2.5 13 2.95 13 3.5V13.8L8 10.8L3 13.8V3.5C3 2.95 3.45 2.5 4 2.5Z"
                  stroke="#2c53f1"
                  strokeWidth="1.4"
                  strokeLinejoin="round"
                />
              </svg>
              {t('yudaoDocs.proPanel.bookmarkTitle', '文档书签管理')} ({bookmarks.length})
            </span>
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              data-testid="yudao-bookmark-name-input"
              placeholder={t('yudaoDocs.proPanel.bookmarkPlaceholder', '书签名称（如 Clause_Payment）')}
              value={bookmarkNameInput}
              onChange={(e) => setBookmarkNameInput(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
            <button
              type="button"
              data-testid="yudao-insert-bookmark-btn"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => {
                const name = bookmarkNameInput.trim();
                if (!name) return;
                let st = 0;
                let ed = Math.min(6, Math.max(0, (snapshot.body?.dataStream.length ?? 2) - 2));
                try {
                  const activeRange = selectionManagerService.getActiveTextRange();
                  if (activeRange && typeof activeRange.startOffset === 'number') {
                    st = activeRange.startOffset;
                    ed =
                      typeof activeRange.endOffset === 'number' && activeRange.endOffset >= st
                        ? activeRange.endOffset
                        : st;
                  }
                } catch {
                  // Ignore headless selection read
                }
                commandService.syncExecuteCommand(InsertDocBookmarkCommand.id, {
                  unitId: unit.getUnitId(),
                  spec: { name, startOffset: st, endOffset: ed },
                });
                setBookmarkNameInput('');
              }}
            >
              + {t('yudaoDocs.proPanel.addBookmarkBtn', '添加书签')}
            </button>
          </div>
          {bookmarks.length === 0 ? (
            <div style={{ fontSize: 11, color: '#7d8698' }}>
              {t('yudaoDocs.proPanel.bookmarkEmptyTip', '暂无书签（支持 Word 书签双向导入导出）')}
            </div>
          ) : (
            bookmarks.map((bm) => (
              <div
                key={bm.id}
                data-testid="yudao-bookmark-item"
                style={{
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'center',
                  padding: '4px 7px',
                  borderRadius: 6,
                  background: '#ffffff',
                  border: '1px solid #e3e5ea',
                  fontSize: 11,
                }}
              >
                <div
                  style={{ cursor: 'pointer', color: '#1b1c1f', fontWeight: 500, display: 'inline-flex', alignItems: 'center', gap: 4 }}
                  onClick={() => {
                    try {
                      selectionManagerService.replaceDocRanges(
                        [
                          {
                            startOffset: bm.startOffset,
                            endOffset: bm.endOffset,
                            collapsed: bm.startOffset === bm.endOffset,
                          },
                        ],
                        { unitId: unit.getUnitId(), subUnitId: unit.getUnitId() }
                      );
                    } catch {
                      // Ignore selection sync error
                    }
                  }}
                >
                  <span>{bm.name}</span>
                  <span style={{ color: '#7d8698', marginLeft: 4, fontSize: 10 }}>
                    [{bm.startOffset}..{bm.endOffset}]
                  </span>
                </div>
                <button
                  type="button"
                  data-testid="yudao-remove-bookmark-btn"
                  className="yudao-doc-mini-btn"
                  style={{ padding: '2px 5px', fontSize: 10.5, display: 'inline-flex', alignItems: 'center', gap: 3 }}
                  onClick={() =>
                    commandService.syncExecuteCommand(RemoveDocBookmarkCommand.id, {
                      unitId: unit.getUnitId(),
                      nameOrId: bm.id,
                    })
                  }
                >
                  <svg width="11" height="11" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                    <path d="M3.5 4.5H12.5M6.5 2.5H9.5M5 4.5V12.5C5 13.05 5.45 13.5 6 13.5H10C10.55 13.5 11 13.05 11 12.5V4.5" stroke="currentColor" strokeWidth="1.3" strokeLinecap="round" strokeLinejoin="round" />
                  </svg>
                  {t('yudaoDocs.proPanel.deleteBookmarkBtn', '删除')}
                </button>
              </div>
            ))
          )}
        </div>
        )}

        {/* Digital Document Cryptographic Signature Seal (`SHA-512`) */}
        <div className="yudao-doc-section" data-testid="yudao-signature-seal-card">
          <div className="yudao-doc-section-title">
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
              <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                <path
                  d="M8 1.8L13 3.8V7.6C13 10.8 10.85 13.35 8 14.3C5.15 13.35 3 10.8 3 7.6V3.8L8 1.8Z"
                  stroke={sealVerification.signed ? (sealVerification.valid ? '#15803d' : '#d93025') : '#2c53f1'}
                  strokeWidth="1.4"
                  strokeLinejoin="round"
                />
                <path
                  d="M5.8 8.1L7.3 9.6L10.3 6.5"
                  stroke={sealVerification.signed ? (sealVerification.valid ? '#15803d' : '#d93025') : '#2c53f1'}
                  strokeWidth="1.4"
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              </svg>
              {t('yudaoDocs.proPanel.signatureSealTitle', '文档数字摘要签章 (SHA-512)')}
            </span>
            <span
              data-testid="yudao-signature-seal-status"
              style={{
                fontSize: 10.5,
                padding: '1px 6px',
                borderRadius: 999,
                background: !sealVerification.signed
                  ? '#eeeff1'
                  : sealVerification.valid
                    ? '#dcfce7'
                    : '#fee2e2',
                color: !sealVerification.signed
                  ? '#7d8698'
                  : sealVerification.valid
                    ? '#15803d'
                    : '#b91c1c',
                fontWeight: 600,
              }}
            >
              {!sealVerification.signed
                ? t('yudaoDocs.proPanel.sealStatusUnsigned', '未签署')
                : sealVerification.valid
                  ? t('yudaoDocs.proPanel.sealStatusValid', '签名有效')
                  : t('yudaoDocs.proPanel.sealStatusTampered', '签名已失效')}
            </span>
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              data-testid="yudao-signer-name-input"
              placeholder={t('yudaoDocs.proPanel.signerNamePlaceholder', '签署人姓名')}
              value={signerNameInput}
              onChange={(e) => setSignerNameInput(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11,
                padding: '3px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 5,
                background: '#ffffff',
              }}
            />
            <input
              type="text"
              placeholder={t('yudaoDocs.proPanel.signLocationPlaceholder', '签署地点（如 上海）')}
              value={signLocationInput}
              onChange={(e) => setSignLocationInput(e.target.value)}
              style={{
                width: 84,
                fontSize: 11,
                padding: '3px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 5,
                background: '#ffffff',
              }}
            />
          </div>
          <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
            <input
              type="text"
              placeholder={t('yudaoDocs.proPanel.signReasonPlaceholder', '签署事由（如 法务终审）')}
              value={signReasonInput}
              onChange={(e) => setSignReasonInput(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11,
                padding: '3px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 5,
                background: '#ffffff',
              }}
            />
            <button
              type="button"
              data-testid="yudao-sign-doc-btn"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => {
                if (!signerNameInput.trim()) return;
                commandService.syncExecuteCommand(SignDocSnapshotCommand.id, {
                  unitId: unit.getUnitId(),
                  input: {
                    signerName: signerNameInput.trim(),
                    reason: signReasonInput.trim(),
                    location: signLocationInput.trim(),
                  },
                });
              }}
            >
              {t('yudaoDocs.proPanel.signDocBtn', '加盖数字签章')}
            </button>
            {sealVerification.signed && (
              <button
                type="button"
                data-testid="yudao-clear-sign-btn"
                className="yudao-doc-mini-btn"
                onClick={() =>
                  commandService.syncExecuteCommand(ClearDocSignatureCommand.id, {
                    unitId: unit.getUnitId(),
                  })
                }
              >
                {t('yudaoDocs.proPanel.clearSignBtn', '移除签章')}
              </button>
            )}
          </div>
          {sealVerification.signed && sealVerification.signature && (
            <div style={{ fontSize: 10.5, color: '#4e5565', lineHeight: 1.5 }}>
              <div>
                签署人：<strong>{sealVerification.signature.signerName}</strong>
                {sealVerification.signature.location ? ` · ${sealVerification.signature.location}` : ''}
                {sealVerification.signature.reason ? ` · ${sealVerification.signature.reason}` : ''}
              </div>
              <div style={{ fontFamily: 'monospace', color: '#7d8698', wordBreak: 'break-all' }}>
                SHA-512: {sealVerification.signature.digestHex.slice(0, 32)}...
              </div>
            </div>
          )}
        </div>

        {(validation.riskAlerts?.length ?? 0) > 0 && (
          <div className="yudao-doc-section" style={{ background: '#ffffff', borderColor: '#e3e5ea' }}>
            <div className="yudao-doc-section-title">
              <span>合同/病历风控高亮告警 ({validation.riskAlerts.length})</span>
            </div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
              {validation.riskAlerts.map((alert) => (
                <div
                  key={`${alert.controlId}_${alert.keyword}`}
                  style={{
                    fontSize: 11.5,
                    color: '#31363f',
                    background: '#f9fafb',
                    border: '1px solid #e3e5ea',
                    borderLeft: '2px solid #d93025',
                    padding: '4px 8px',
                    borderRadius: 6,
                    cursor: 'pointer',
                  }}
                  onClick={() => sdtService.setActiveControlId(alert.controlId)}
                >
                  • {alert.message}
                </div>
              ))}
            </div>
          </div>
        )}

        {features.trackChanges && (
          <div className="yudao-doc-section">
            <div className="yudao-doc-section-title">
              <span>修订留痕 (Track Changes)</span>
            <span
              style={{
                fontSize: 10.5,
                padding: '1px 6px',
                borderRadius: 999,
                background: metadata.trackChangesEnabled ? '#f3f5ff' : '#eeeff1',
                color: metadata.trackChangesEnabled ? '#2c53f1' : '#7d8698',
                fontWeight: 500,
              }}
            >
              {metadata.trackChangesEnabled ? '留痕已开启' : '未开启'}
            </span>
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 11.5, cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={Boolean(metadata.trackChangesEnabled)}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetDocTrackChangesCommand.id, {
                    unitId: unit.getUnitId(),
                    enabled: e.target.checked,
                    author: metadata.trackAuthor || '法务审阅',
                  })
                }
              />
              <span>开启修订留痕</span>
            </label>
            <input
              type="text"
              placeholder="审阅人姓名"
              value={metadata.trackAuthor || ''}
              onChange={(e) =>
                commandService.syncExecuteCommand(SetDocTrackChangesCommand.id, {
                  unitId: unit.getUnitId(),
                  enabled: Boolean(metadata.trackChangesEnabled ?? true),
                  author: e.target.value,
                })
              }
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '3px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
          </div>

          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              placeholder="输入修订补充文本（绿色留痕插入）"
              value={trackInsertInput}
              onChange={(e) => setTrackInsertInput(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => {
                if (!trackInsertInput.trim()) return;
                commandService.syncExecuteCommand(RecordDocRevisionCommand.id, {
                  unitId: unit.getUnitId(),
                  type: 'insert',
                  text: trackInsertInput,
                  author: metadata.trackAuthor || '法务审阅',
                });
                setTrackInsertInput('');
              }}
            >
              + 留痕插入
            </button>
          </div>

          {/* Multi-Reviewer Document Revisions Combine (`合并多方审阅副本`) */}
          <div
            style={{
              display: 'flex',
              flexDirection: 'column',
              gap: 5,
              padding: '6px 8px',
              borderRadius: 6,
              background: '#f8fafc',
              border: '1px dashed #cbd5e1',
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
              <span style={{ fontSize: 11, fontWeight: 600, color: '#334155' }}>
                多审阅副本合并 (Combine Revisions)
              </span>
              {combineStatusTip && (
                <span style={{ fontSize: 10, color: '#2c53f1', fontWeight: 500 }}>
                  {combineStatusTip}
                </span>
              )}
            </div>
            <div style={{ display: 'flex', gap: 4 }}>
              <input
                type="text"
                data-testid="yudao-combine-authors-input"
                value={combineAuthorsInput}
                onChange={(e) => setCombineAuthorsInput(e.target.value)}
                placeholder="审阅人列表（逗号分隔，如 法务张工,财务李工）"
                style={{
                  flex: 1,
                  fontSize: 11,
                  padding: '3px 6px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 5,
                  background: '#ffffff',
                  color: '#1b1c1f',
                }}
              />
              <button
                type="button"
                data-testid="yudao-combine-revisions-btn"
                className="yudao-doc-mini-btn is-soft-primary"
                style={{ whiteSpace: 'nowrap' }}
                onClick={() => {
                  const authors = combineAuthorsInput
                    .split(/[,，]+/)
                    .map((s) => s.trim())
                    .filter(Boolean);
                  if (versions.length >= 2) {
                    const baseSnap = versions[versions.length - 1]!.snapshot;
                    const copies: IDocReviewerCopyInput[] = versions
                      .slice(0, Math.min(3, versions.length - 1))
                      .map((ver, idx) => ({
                        author: authors[idx] || ver.label || `审阅人${idx + 1}`,
                        date: ver.createdAt,
                        doc: ver.snapshot,
                      }));
                    commandService.syncExecuteCommand(CombineDocRevisionsCommand.id, {
                      unitId: unit.getUnitId(),
                      baseDoc: baseSnap,
                      reviewerCopies: copies,
                    });
                    setCombineStatusTip(`已合并 ${copies.length} 份版本审阅副本`);
                    return;
                  }
                  if (typeof document === 'undefined') return;
                  const input = document.createElement('input');
                  input.type = 'file';
                  input.accept = '.docx';
                  input.multiple = true;
                  input.onchange = async () => {
                    const files = Array.from(input.files ?? []);
                    if (files.length === 0) return;
                    try {
                      const copies: IDocReviewerCopyInput[] = [];
                      for (let i = 0; i < files.length; i++) {
                        const file = files[i]!;
                        const buf = new Uint8Array(await file.arrayBuffer());
                        const parsed = await parseDocxBytesToDocData(buf);
                        const fallbackName = file.name.replace(/\.docx$/i, '');
                        copies.push({
                          author: authors[i] || fallbackName || `审阅人${i + 1}`,
                          doc: parsed,
                        });
                      }
                      commandService.syncExecuteCommand(CombineDocRevisionsCommand.id, {
                        unitId: unit.getUnitId(),
                        reviewerCopies: copies,
                      });
                      setCombineStatusTip(`已合并 ${copies.length} 份 .docx 审阅副本`);
                    } catch (err: any) {
                      setCombineStatusTip(`合并失败: ${err?.message || String(err)}`);
                    }
                  };
                  input.click();
                }}
              >
                合并多方审阅副本
              </button>
            </div>
          </div>

          {(() => {
            const pendingRevisions = (metadata.revisions ?? []).filter((r) => r.status === 'pending');
            if (pendingRevisions.length === 0) {
              return (
                <div style={{ fontSize: 11, color: '#7d8698' }}>
                  当前无待审阅修订记录（兼容 Word <code>&lt;w:ins&gt;</code> / <code>&lt;w:del&gt;</code> 双向读写）。
                </div>
              );
            }
            return (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span style={{ fontSize: 11, color: '#4e5565', fontWeight: 600 }}>
                    待审阅修订 ({pendingRevisions.length})
                  </span>
                  <div style={{ display: 'flex', gap: 4 }}>
                    <button
                      type="button"
                      className="yudao-doc-mini-btn is-soft-primary"
                      style={{ fontSize: 10.5, padding: '2px 6px' }}
                      onClick={() =>
                        commandService.syncExecuteCommand(ResolveDocRevisionCommand.id, {
                          unitId: unit.getUnitId(),
                          action: 'accept',
                          all: true,
                        })
                      }
                    >
                      全部接受
                    </button>
                    <button
                      type="button"
                      className="yudao-doc-mini-btn is-danger"
                      style={{ fontSize: 10.5, padding: '2px 6px' }}
                      onClick={() =>
                        commandService.syncExecuteCommand(ResolveDocRevisionCommand.id, {
                          unitId: unit.getUnitId(),
                          action: 'reject',
                          all: true,
                        })
                      }
                    >
                      全部拒绝
                    </button>
                  </div>
                </div>
                {pendingRevisions.map((item) => (
                  <div
                    key={item.id}
                    style={{
                      display: 'flex',
                      justifyContent: 'space-between',
                      alignItems: 'center',
                      gap: 6,
                      padding: '5px 7px',
                      borderRadius: 6,
                      background: '#ffffff',
                      border: '1px solid #e3e5ea',
                      fontSize: 11,
                    }}
                  >
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={{ fontWeight: 600, color: item.type === 'insert' ? '#2c53f1' : '#4e5565' }}>
                        {item.type === 'insert' ? '＋插入' : '－删除'} · {item.author}
                      </div>
                      <div
                        style={{
                          overflow: 'hidden',
                          textOverflow: 'ellipsis',
                          whiteSpace: 'nowrap',
                          color: '#1b1c1f',
                        }}
                      >
                        {item.text}
                      </div>
                    </div>
                    <div style={{ display: 'flex', gap: 3 }}>
                      <button
                        type="button"
                        className="yudao-doc-mini-btn is-soft-primary"
                        style={{ padding: '2px 5px', fontSize: 10.5 }}
                        onClick={() =>
                          commandService.syncExecuteCommand(ResolveDocRevisionCommand.id, {
                            unitId: unit.getUnitId(),
                            revisionId: item.id,
                            action: 'accept',
                          })
                        }
                      >
                        接受
                      </button>
                      <button
                        type="button"
                        className="yudao-doc-mini-btn is-danger"
                        style={{ padding: '2px 5px', fontSize: 10.5 }}
                        onClick={() =>
                          commandService.syncExecuteCommand(ResolveDocRevisionCommand.id, {
                            unitId: unit.getUnitId(),
                            revisionId: item.id,
                            action: 'reject',
                          })
                        }
                      >
                        拒绝
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            );
          })()}
          </div>
        )}

        {features.aiCopilot && (
          <div className="yudao-doc-section">
            <div className="yudao-doc-section-title">
              <span>AI 合同风控审查与起草</span>
            <button
              type="button"
              className="yudao-doc-mini-btn is-soft-primary"
              style={{ padding: '2px 7px', fontSize: 10.5 }}
              disabled={aiAuditing}
              onClick={async () => {
                setAiAuditing(true);
                try {
                  const res = await aiService.auditContract(unit.getUnitId(), unit.getSnapshot());
                  setAiFindings(res);
                } finally {
                  setAiAuditing(false);
                }
              }}
            >
              {aiAuditing ? '审查中...' : '一键审查'}
            </button>
          </div>

          {aiFindings && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
              {aiFindings.length === 0 ? (
                <div
                  style={{
                    fontSize: 11.5,
                    color: '#4e5565',
                    background: '#ffffff',
                    border: '1px solid #e3e5ea',
                    padding: '5px 8px',
                    borderRadius: 6,
                  }}
                >
                  未发现高危失衡条款或漏填必填项
                </div>
              ) : (
                aiFindings.map((f, idx) => (
                  <div
                    key={f.id || idx}
                    style={{
                      padding: '6px 8px',
                      borderRadius: 6,
                      background: '#ffffff',
                      border: '1px solid #e3e5ea',
                      borderLeft: f.severity === 'high' ? '2px solid #d93025' : '2px solid #2c53f1',
                      fontSize: 11,
                      lineHeight: 1.45,
                    }}
                  >
                    <div style={{ fontWeight: 600, color: f.severity === 'high' ? '#d93025' : '#1b1c1f' }}>
                      [{f.severity === 'high' ? '高危' : f.severity === 'medium' ? '中危' : '提示'}] {f.clauseTitle}
                    </div>
                    <div style={{ color: '#4e5565', marginTop: 2 }}>原文：{f.excerpt}</div>
                    <div style={{ color: '#1b1c1f', marginTop: 2 }}>建议：{f.suggestion}</div>
                  </div>
                ))
              )}
            </div>
          )}

          <div style={{ display: 'flex', gap: 4, marginTop: 2 }}>
            <input
              type="text"
              placeholder="起草需求（如：保密条款 / 争议管辖 / 违约上限）"
              value={aiDraftPrompt}
              onChange={(e) => setAiDraftPrompt(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={async () => {
                const text = await aiService.draftClause(
                  unit.getUnitId(),
                  unit.getSnapshot(),
                  aiDraftPrompt || '保密义务'
                );
                setAiDraftedClause(text);
              }}
            >
              起草条款
            </button>
          </div>

          {aiDraftedClause && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
              <textarea
                rows={3}
                value={aiDraftedClause}
                onChange={(e) => setAiDraftedClause(e.target.value)}
                style={{
                  fontSize: 11,
                  padding: 6,
                  border: '1px solid #e3e5ea',
                  borderRadius: 6,
                  color: '#1b1c1f',
                  background: '#ffffff',
                }}
              />
              <button
                type="button"
                className="yudao-doc-mini-btn is-soft-primary"
                onClick={() => {
                  commandService.syncExecuteCommand(RecordDocRevisionCommand.id, {
                    unitId: unit.getUnitId(),
                    type: 'insert',
                    text: aiDraftedClause,
                    author: metadata.trackAuthor || 'AI 法务助手',
                  });
                  setAiDraftedClause('');
                }}
              >
                + 以修订留痕插入正文
              </button>
            </div>
          )}
          </div>
        )}

        {features.versionHistory && (
          <div className="yudao-doc-section">
            <div className="yudao-doc-section-title">
              <span>历史版本记录 ({versions.length})</span>
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              placeholder="版本备注（如：法务初审版）"
              value={versionLabelInput}
              onChange={(e) => setVersionLabelInput(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
            <button
              type="button"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => {
                commandService.syncExecuteCommand(SaveDocVersionCommand.id, {
                  unitId: unit.getUnitId(),
                  label: versionLabelInput || undefined,
                });
                setVersionLabelInput('');
              }}
            >
              存版本
            </button>
          </div>
          {versions.slice(0, 5).map((ver) => (
            <div
              key={ver.id}
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                fontSize: 11,
                padding: '4px 6px',
                background: '#ffffff',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
              }}
            >
              <div>
                <div style={{ fontWeight: 600, color: '#1b1c1f' }}>{ver.label}</div>
                <div style={{ color: '#7d8698', fontSize: 10 }}>{ver.summary}</div>
              </div>
              <button
                type="button"
                className="yudao-doc-mini-btn"
                onClick={() =>
                  commandService.syncExecuteCommand(RestoreDocVersionCommand.id, {
                    unitId: unit.getUnitId(),
                    versionId: ver.id,
                  })
                }
              >
                回滚
              </button>
            </div>
          ))}
          </div>
        )}

        {features.sdtControls && (
          <div className="yudao-doc-section">
            <div className="yudao-doc-section-title">
              <span>表单必填项实时校验</span>
              <span
                style={{
                  fontSize: 11,
                  padding: '2px 6px',
                  borderRadius: 999,
                  background: validation.valid ? '#f3f5ff' : '#eeeff1',
                  color: validation.valid ? '#2c53f1' : '#4e5565',
                  fontWeight: 500,
                }}
              >
                {validation.valid ? '全部合规' : `${validation.issues.length} 项待填`}
              </span>
            </div>
            {!validation.valid && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                {validation.issues.map((issue) => (
                  <div
                    key={issue.controlId}
                    style={{
                      fontSize: 11.5,
                      color: '#31363f',
                      background: '#ffffff',
                      border: '1px solid #e3e5ea',
                      borderLeft: '2px solid #d93025',
                      padding: '4px 8px',
                      borderRadius: 6,
                      cursor: 'pointer',
                    }}
                    onClick={() => sdtService.setActiveControlId(issue.controlId)}
                  >
                    • {issue.message}
                  </div>
                ))}
              </div>
            )}
            <div style={{ fontSize: 11, color: '#4e5565' }}>实时结构化表单值 (getFormValues)：</div>
            <pre
              style={{
                margin: 0,
                maxHeight: 220,
                overflow: 'auto',
                background: '#ffffff',
                color: '#31363f',
                border: '1px solid #e3e5ea',
                padding: '8px 10px',
                borderRadius: 6,
                fontSize: 11,
                fontFamily: 'ui-monospace, SFMono-Regular, Menlo, monospace',
              }}
            >
              {JSON.stringify(validation.values, null, 2)}
            </pre>
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
              <button
                type="button"
                className="yudao-doc-mini-btn"
                onClick={() =>
                  commandService.syncExecuteCommand(HighlightInvalidDocSdtCommand.id, {
                    unitId: unit.getUnitId(),
                    clear: validation.valid,
                  })
                }
              >
                {validation.valid ? '清除校验标红' : '标红未通过控件'}
              </button>
              {features.builtinPreviewModal && (
                <button
                  type="button"
                  className="yudao-doc-mini-btn is-soft-primary"
                  style={{ flex: 1 }}
                  onClick={() =>
                    commandService.syncExecuteCommand(OpenDocModalOperation.id, { tab: 'preview' })
                  }
                >
                  打开套打预览与 Word (.docx) 导出
                </button>
              )}
            </div>
          </div>
        )}
      </div>
    );
  }

  const updateProps = (patch: Record<string, any>) => {
    commandService.syncExecuteCommand(UpdateDocSdtPropertiesCommand.id, {
      unitId: unit.getUnitId(),
      controlId: activeCtrl.id,
      segmentId: activeCtrl.segmentId,
      patch,
    });
  };

  const bindingInfo = resolveEffectiveSdtDatasetBinding(activeCtrl, metadata.datasets);
  const allKindOptions: Array<{ value: DocSdtControlKind; label: string }> = [
    { value: 'text', label: '单行/多行文本域 (Text)' },
    { value: 'richText', label: '富文本格式域 (RichText)' },
    { value: 'number', label: '数值校验域 (Number)' },
    { value: 'date', label: '日期时间选择 (Date)' },
    { value: 'dateRange', label: '起止日期区间 (DateRange)' },
    { value: 'dropDownList', label: '下拉字典单选 (Dropdown)' },
    { value: 'cascader', label: '多级级联选择 (Cascader)' },
    { value: 'radio', label: '行内平铺单选组 (Radio)' },
    { value: 'multiSelect', label: '多选标签组 (MultiSelect)' },
    { value: 'checkbox', label: '复选框/多选框组 (Checkbox)' },
    { value: 'picture', label: '图片绑定域 (Picture)' },
    { value: 'signature', label: '手写签名域 (Signature)' },
    { value: 'group', label: '组合外层锁定域 (Group)' },
    { value: 'repeatingSection', label: '数组重复节控件 (RepeatingSection)' },
  ];

  return (
    <div className="yudao-doc-inspector">
      <div className="yudao-doc-section">
        <div className="yudao-doc-section-title">
          <span>
            控件基础配置
            {activeCtrl.segmentId
              ? ` (${snapshot.headers?.[activeCtrl.segmentId] ? '页眉' : '页脚'})`
              : ''}
          </span>
          <button
            type="button"
            className="yudao-doc-mini-btn"
            style={{ padding: '2px 6px', fontSize: 11 }}
            onClick={() => sdtService.setActiveControlId(null)}
          >
            返回概览
          </button>
        </div>

        <label className="yudao-doc-field-row">
          <span>控件标题 (Alias)</span>
          <input
            type="text"
            value={activeCtrl.alias}
            onChange={(e) => updateProps({ alias: e.target.value })}
          />
        </label>

        <label className="yudao-doc-field-row">
          <span>表单字段键名 (Tag)</span>
          <input
            type="text"
            value={activeCtrl.tag}
            onChange={(e) => updateProps({ tag: e.target.value })}
          />
        </label>

        <label className="yudao-doc-field-row">
          <span>控件类型 (Kind)</span>
          <select
            value={activeCtrl.kind}
            onChange={(e) => updateProps({ kind: e.target.value as DocSdtControlKind })}
          >
            {allKindOptions
              .filter(
                (opt) =>
                  opt.value === activeCtrl.kind || isDocSdtKindAllowed(features, opt.value)
              )
              .map((opt) => (
                <option key={opt.value} value={opt.value}>
                  {opt.label}
                </option>
              ))}
          </select>
        </label>

        {features.cascadeRules && (
          <label className="yudao-doc-field-row">
            <span>联动概念组标识 (conceptId)</span>
            <input
              type="text"
              placeholder="如 taxClause（同一 conceptId 共享级联规则）"
              value={activeCtrl.conceptId || ''}
              onChange={(e) => updateProps({ conceptId: e.target.value.trim() || undefined })}
            />
          </label>
        )}

        {features.controlFormExtras && (
          <label className="yudao-doc-field-row">
            <span>填写辅助提示 (hint)</span>
            <input
              type="text"
              placeholder="点击控件时弹出的填写说明提示"
              value={activeCtrl.hint || ''}
              onChange={(e) => updateProps({ hint: e.target.value || undefined })}
            />
          </label>
        )}

        {activeCtrl.kind === 'repeatingSection' && (
          <label className="yudao-doc-field-row">
            <span>重复节行模板 (templateText)</span>
            <input
              type="text"
              placeholder="例如：担保人：${name}（电话：${phone}）"
              value={activeCtrl.templateText || ''}
              onChange={(e) => updateProps({ templateText: e.target.value })}
            />
          </label>
        )}

        <label className="yudao-doc-field-row">
          <span>当前控件值</span>
          {activeCtrl.kind === 'checkbox' && !(activeCtrl.options?.length || activeCtrl.listItems?.length) ? (
            <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={Boolean(activeCtrl.checked)}
                onChange={(e) =>
                  commandService.syncExecuteCommand(UpdateDocSdtValueCommand.id, {
                    unitId: unit.getUnitId(),
                    controlId: activeCtrl.id,
                    segmentId: activeCtrl.segmentId,
                    value: e.target.checked,
                    force: true,
                  })
                }
              />
              <span>{activeCtrl.checked ? '已勾选' : '未勾选'}</span>
            </label>
          ) : activeCtrl.kind === 'dateRange' ? (
            (() => {
              const pair = parseDateRangePair(typeof activeCtrl.value === 'string' ? activeCtrl.value : '');
              const startVal = pair?.startIso || '';
              const endVal = pair?.endIso || '';
              return (
                <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
                  <input
                    type="date"
                    value={startVal}
                    onChange={(e) => {
                      const nextStart = e.target.value;
                      if (!nextStart) return;
                      commandService.syncExecuteCommand(UpdateDocSdtValueCommand.id, {
                        unitId: unit.getUnitId(),
                        controlId: activeCtrl.id,
                        segmentId: activeCtrl.segmentId,
                        value: `${nextStart} 至 ${endVal || nextStart}`,
                        force: true,
                      });
                    }}
                    style={{ flex: 1, fontSize: 11.5 }}
                  />
                  <span style={{ fontSize: 11, color: '#7d8698' }}>至</span>
                  <input
                    type="date"
                    value={endVal}
                    onChange={(e) => {
                      const nextEnd = e.target.value;
                      if (!nextEnd) return;
                      commandService.syncExecuteCommand(UpdateDocSdtValueCommand.id, {
                        unitId: unit.getUnitId(),
                        controlId: activeCtrl.id,
                        segmentId: activeCtrl.segmentId,
                        value: `${startVal || nextEnd} 至 ${nextEnd}`,
                        force: true,
                      });
                    }}
                    style={{ flex: 1, fontSize: 11.5 }}
                  />
                </div>
              );
            })()
          ) : (
            <input
              type={activeCtrl.kind === 'date' && (!activeCtrl.dateFormat || activeCtrl.dateFormat === 'YYYY-MM-DD') ? 'date' : 'text'}
              value={typeof activeCtrl.value === 'string' ? activeCtrl.value : ''}
              placeholder={activeCtrl.placeholder}
              onChange={(e) =>
                commandService.syncExecuteCommand(UpdateDocSdtValueCommand.id, {
                  unitId: unit.getUnitId(),
                  controlId: activeCtrl.id,
                  segmentId: activeCtrl.segmentId,
                  value: e.target.value,
                  force: true,
                })
              }
            />
          )}
        </label>
      </div>

      {features.controlVisualChrome && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">外观样式与前后缀 (Visual Chrome)</div>

          <label className="yudao-doc-field-row">
            <span>外观样式</span>
            <select
              value={activeCtrl.visualChrome || 'highlight'}
              onChange={(e) =>
                updateProps({ visualChrome: e.target.value as DocSdtVisualChrome })
              }
            >
              <option value="highlight">高亮框 (Highlight 底色块)</option>
              <option value="underline">填空下划线 ___ (经典合同横线)</option>
              <option value="brackets">括号域 【】 (自动包裹前后缀)</option>
              <option value="clean">纯净无边框 (打印/导出隐去外框)</option>
            </select>
          </label>

          <div style={{ display: 'flex', gap: 6 }}>
            <label className="yudao-doc-field-row" style={{ flex: 1 }}>
              <span>常驻前缀 (Prefix)</span>
              <input
                type="text"
                placeholder={activeCtrl.visualChrome === 'brackets' ? '【' : '如 ¥ 或 【'}
                value={activeCtrl.prefix ?? ''}
                onChange={(e) =>
                  updateProps({ prefix: e.target.value === '' ? undefined : e.target.value })
                }
              />
            </label>
            <label className="yudao-doc-field-row" style={{ flex: 1 }}>
              <span>常驻后缀 (Postfix)</span>
              <input
                type="text"
                placeholder={activeCtrl.visualChrome === 'brackets' ? '】' : '如 元 或 】'}
                value={activeCtrl.postfix ?? ''}
                onChange={(e) =>
                  updateProps({ postfix: e.target.value === '' ? undefined : e.target.value })
                }
              />
            </label>
          </div>

          <div style={{ display: 'flex', gap: 6 }}>
            <label className="yudao-doc-field-row" style={{ flex: 1 }}>
              <span>非空前置词 (preText)</span>
              <input
                type="text"
                placeholder="仅非空时显示"
                value={activeCtrl.preText ?? ''}
                onChange={(e) =>
                  updateProps({ preText: e.target.value === '' ? undefined : e.target.value })
                }
              />
            </label>
            <label className="yudao-doc-field-row" style={{ flex: 1 }}>
              <span>非空后置词 (postText)</span>
              <input
                type="text"
                placeholder="仅非空时显示"
                value={activeCtrl.postText ?? ''}
                onChange={(e) =>
                  updateProps({ postText: e.target.value === '' ? undefined : e.target.value })
                }
              />
            </label>
          </div>

          <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 11.5, cursor: 'pointer', flex: 1 }}>
              <input
                type="checkbox"
                checked={Boolean(activeCtrl.underlineBlank)}
                onChange={(e) => updateProps({ underlineBlank: e.target.checked })}
              />
              <span>空值补齐横线 (underlineBlank)</span>
            </label>
            <input
              type="number"
              placeholder="最小宽度 pt"
              value={activeCtrl.minWidthPt ?? ''}
              onChange={(e) =>
                updateProps({
                  minWidthPt: e.target.value === '' ? undefined : Number(e.target.value),
                })
              }
              style={{
                width: 90,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
          </div>
        </div>
      )}

      <div className="yudao-doc-section">
        <div className="yudao-doc-section-title">局部保护与格式校验规则</div>

        <label className="yudao-doc-field-row">
          <span>保护锁策略 (Word OOXML Lock)</span>
          <select
            value={activeCtrl.lock}
            onChange={(e) => updateProps({ lock: e.target.value as DocSdtLockPolicy })}
          >
            <option value="sdtLocked">禁止误删控件外壳，允许填写内容 (推荐)</option>
            <option value="sdtContentLocked">完全锁定（禁止修改内容与删除控件）</option>
            <option value="contentLocked">仅内容只读锁定</option>
            <option value="unlocked">不锁定（允许自由编辑与删除）</option>
          </select>
        </label>

        <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={Boolean(activeCtrl.required)}
              onChange={(e) => updateProps({ required: e.target.checked })}
            />
            <span>设为表单必填项（未填时校验拦截）</span>
          </label>
          {features.controlFormExtras && (
            <>
              <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={Boolean(activeCtrl.pasteDisabled)}
                  onChange={(e) => updateProps({ pasteDisabled: e.target.checked })}
                />
                <span>禁止粘贴输入 (pasteDisabled)</span>
              </label>
              {(activeCtrl.kind === 'number' || activeCtrl.kind === 'text') && (
                <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={Boolean(activeCtrl.calculatorEnabled)}
                    onChange={(e) => updateProps({ calculatorEnabled: e.target.checked })}
                  />
                  <span>弹窗启用内联四则计算器 (Calculator)</span>
                </label>
              )}
            </>
          )}
        </div>

        {features.controlValidator && activeCtrl.kind !== 'checkbox' && (
          <>
            <label className="yudao-doc-field-row">
              <span>格式校验规则 (Validator)</span>
              <select
                value={activeCtrl.validatorPreset || ''}
                onChange={(e) =>
                  updateProps({
                    validatorPreset: (e.target.value || undefined) as
                      | DocSdtValidatorPreset
                      | undefined,
                  })
                }
              >
                <option value="">-- 不限格式 --</option>
                <option value="idCard">中国大陆居民身份证号 (18位)</option>
                <option value="mobile">中国大陆手机号 (11位)</option>
                <option value="creditCode">统一社会信用代码 (18位)</option>
                <option value="email">电子邮箱 (Email)</option>
                <option value="postalCode">邮政编码 (6位数字)</option>
                <option value="regex">自定义正则表达式 (Regex)</option>
              </select>
            </label>

            {(activeCtrl.validatorPreset === 'regex' || Boolean(activeCtrl.validatorPattern)) && (
              <label className="yudao-doc-field-row">
                <span>自定义正则 (validatorPattern)</span>
                <input
                  type="text"
                  placeholder="如 ^HT-\d{4}-\d{3}$"
                  value={activeCtrl.validatorPattern || ''}
                  onChange={(e) =>
                    updateProps({ validatorPattern: e.target.value || undefined })
                  }
                />
              </label>
            )}

            {(activeCtrl.validatorPreset || activeCtrl.validatorPattern) && (
              <label className="yudao-doc-field-row">
                <span>校验失败提示语 (可选)</span>
                <input
                  type="text"
                  placeholder={`默认提示：「${activeCtrl.alias}」格式不正确`}
                  value={activeCtrl.validatorMessage || ''}
                  onChange={(e) =>
                    updateProps({ validatorMessage: e.target.value || undefined })
                  }
                />
              </label>
            )}

            {activeCtrl.kind === 'text' && (
              <div style={{ display: 'flex', gap: 6 }}>
                <label className="yudao-doc-field-row" style={{ flex: 1 }}>
                  <span>最小字数 (minLength)</span>
                  <input
                    type="number"
                    value={activeCtrl.minLength ?? ''}
                    onChange={(e) =>
                      updateProps({
                        minLength: e.target.value === '' ? undefined : Number(e.target.value),
                      })
                    }
                  />
                </label>
                <label className="yudao-doc-field-row" style={{ flex: 1 }}>
                  <span>最大字数 (maxLength)</span>
                  <input
                    type="number"
                    value={activeCtrl.maxLength ?? ''}
                    onChange={(e) =>
                      updateProps({
                        maxLength: e.target.value === '' ? undefined : Number(e.target.value),
                      })
                    }
                  />
                </label>
              </div>
            )}
          </>
        )}

        {activeCtrl.kind !== 'checkbox' && (
          <label className="yudao-doc-field-row">
            <span>空值占位提示语</span>
            <input
              type="text"
              value={activeCtrl.placeholder || ''}
              onChange={(e) => updateProps({ placeholder: e.target.value })}
            />
          </label>
        )}

        {features.coSigningRoles && (
          <div className="yudao-doc-field-row">
            <span>可填写角色 (editableRoles · 多方协同签署权限)</span>
            <div style={{ display: 'flex', gap: 5, flexWrap: 'wrap', marginTop: 2 }}>
              {[
                { id: 'partyA', label: '甲方 (partyA)' },
                { id: 'partyB', label: '乙方 (partyB)' },
                { id: 'lawyer', label: '法务 (lawyer)' },
              ].map((roleOpt) => {
                const checked = Boolean(activeCtrl.editableRoles?.includes(roleOpt.id));
                return (
                  <button
                    key={roleOpt.id}
                    type="button"
                    className={`yudao-doc-mini-btn ${checked ? 'is-soft-primary' : ''}`}
                    style={{ fontSize: 10.5, padding: '2px 7px' }}
                    onClick={() => {
                      const set = new Set(activeCtrl.editableRoles ?? []);
                      if (set.has(roleOpt.id)) set.delete(roleOpt.id);
                      else set.add(roleOpt.id);
                      const arr = Array.from(set);
                      updateProps({ editableRoles: arr.length > 0 ? arr : undefined });
                    }}
                  >
                    {checked ? '已选: ' : '+ '}
                    {roleOpt.label}
                  </button>
                );
              })}
            </div>
            <input
              type="text"
              placeholder="留空则所有角色可填；多个角色逗号分隔"
              value={(activeCtrl.editableRoles ?? []).join(',')}
              onChange={(e) => {
                const parsed = e.target.value
                  .split(/[,，\s]+/)
                  .map((s) => s.trim())
                  .filter(Boolean);
                updateProps({ editableRoles: parsed.length > 0 ? parsed : undefined });
              }}
              style={{ marginTop: 4 }}
            />
          </div>
        )}
      </div>

      {features.coSigningRoles && renderRoleSwitcherCard()}

      {(activeCtrl.kind === 'date' || activeCtrl.kind === 'dateRange') && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">日期时间格式与范围</div>
          <select
            value={activeCtrl.dateFormat || 'YYYY-MM-DD'}
            onChange={(e) => updateProps({ dateFormat: e.target.value })}
          >
            <option value="YYYY-MM-DD">2026-11-30 (YYYY-MM-DD)</option>
            <option value="YYYY-MM-DD HH:mm:ss">2026-11-30 14:30:00 (YYYY-MM-DD HH:mm:ss)</option>
            <option value="YYYY-MM">2026-11 (YYYY-MM 年月)</option>
            <option value="YYYY">2026 (YYYY 年度)</option>
            <option value="YYYY年MM月DD日">2026年11月30日 (中文公文格式)</option>
            <option value="YYYY/MM/DD">2026/11/30 (YYYY/MM/DD)</option>
          </select>
          {features.controlValidator && (
            <div style={{ display: 'flex', gap: 6, marginTop: 4 }}>
              <label className="yudao-doc-field-row" style={{ flex: 1 }}>
                <span>最早日期 (minDate)</span>
                <input
                  type="date"
                  value={activeCtrl.minDate || ''}
                  onChange={(e) => updateProps({ minDate: e.target.value || undefined })}
                />
              </label>
              <label className="yudao-doc-field-row" style={{ flex: 1 }}>
                <span>最晚日期 (maxDate)</span>
                <input
                  type="date"
                  value={activeCtrl.maxDate || ''}
                  onChange={(e) => updateProps({ maxDate: e.target.value || undefined })}
                />
              </label>
            </div>
          )}
        </div>
      )}

      {(activeCtrl.kind === 'dropDownList' ||
        activeCtrl.kind === 'comboBox' ||
        activeCtrl.kind === 'radio' ||
        activeCtrl.kind === 'checkbox' ||
        activeCtrl.kind === 'multiSelect') && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">候选选项字典配置</div>
          {(activeCtrl.kind === 'checkbox' || activeCtrl.kind === 'radio') && (
            <div style={{ display: 'flex', gap: 6 }}>
              {activeCtrl.kind === 'checkbox' && (
                <label className="yudao-doc-field-row" style={{ flex: 1 }}>
                  <span>勾选标记样式</span>
                  <select
                    value={activeCtrl.checkboxMarkType || 'check'}
                    onChange={(e) =>
                      updateProps({ checkboxMarkType: e.target.value as 'check' | 'cross' })
                    }
                  >
                    <option value="check">对勾框</option>
                    <option value="cross">交叉框</option>
                  </select>
                </label>
              )}
              <label className="yudao-doc-field-row" style={{ flex: 1 }}>
                <span>排列方向</span>
                <select
                  value={activeCtrl.layoutDirection || 'row'}
                  onChange={(e) =>
                    updateProps({ layoutDirection: e.target.value as 'row' | 'column' })
                  }
                >
                  <option value="row">横向平铺 (row)</option>
                  <option value="column">纵向排列 (column)</option>
                </select>
              </label>
            </div>
          )}
          {(activeCtrl.listItems ?? []).map((item, idx) => (
            <div key={idx} style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
              <input
                type="text"
                style={{
                  flex: 1,
                  fontSize: 11.5,
                  padding: '4px 6px',
                  border: '1px solid #e3e5ea',
                  borderRadius: 6,
                  color: '#1b1c1f',
                  background: '#ffffff',
                }}
                value={item.displayText || item.value}
                onChange={(e) => {
                  const next = [...(activeCtrl.listItems ?? [])];
                  next[idx] = { ...next[idx], displayText: e.target.value };
                  updateProps({ listItems: next });
                }}
              />
              <button
                type="button"
                className="yudao-doc-mini-btn is-danger"
                onClick={() => {
                  const next = (activeCtrl.listItems ?? []).filter((_, i) => i !== idx);
                  updateProps({ listItems: next });
                }}
              >
                删除
              </button>
            </div>
          ))}
          <div style={{ display: 'flex', gap: 4, marginTop: 4 }}>
            <input
              type="text"
              placeholder="显示名称"
              value={newItemLabel}
              onChange={(e) => setNewItemLabel(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
            <input
              type="text"
              placeholder="编码值"
              value={newItemValue}
              onChange={(e) => setNewItemValue(e.target.value)}
              style={{
                width: 72,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
            <button
              type="button"
              className="yudao-doc-mini-btn is-soft-primary"
              onClick={() => {
                if (!newItemLabel.trim()) return;
                const next = [
                  ...(activeCtrl.listItems ?? []),
                  { displayText: newItemLabel.trim(), value: (newItemValue || newItemLabel).trim() },
                ];
                updateProps({ listItems: next });
                setNewItemLabel('');
                setNewItemValue('');
              }}
            >
              添加
            </button>
          </div>
          {features.controlValidator && (activeCtrl.kind === 'checkbox' || activeCtrl.kind === 'multiSelect') && (
            <div style={{ display: 'flex', gap: 6, marginTop: 4 }}>
              <label className="yudao-doc-field-row" style={{ flex: 1 }}>
                <span>最少勾选数 (minChecked)</span>
                <input
                  type="number"
                  value={activeCtrl.minChecked ?? ''}
                  onChange={(e) =>
                    updateProps({
                      minChecked: e.target.value === '' ? undefined : Number(e.target.value),
                    })
                  }
                />
              </label>
              <label className="yudao-doc-field-row" style={{ flex: 1 }}>
                <span>最多勾选数 (maxChecked)</span>
                <input
                  type="number"
                  value={activeCtrl.maxChecked ?? ''}
                  onChange={(e) =>
                    updateProps({
                      maxChecked: e.target.value === '' ? undefined : Number(e.target.value),
                    })
                  }
                />
              </label>
            </div>
          )}
        </div>
      )}

      {features.controlValidator && activeCtrl.kind === 'number' && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">数值上下限与精度校验</div>
          <div style={{ display: 'flex', gap: 6 }}>
            <label className="yudao-doc-field-row" style={{ flex: 1 }}>
              <span>最小值 (Min)</span>
              <input
                type="number"
                value={activeCtrl.min ?? ''}
                onChange={(e) =>
                  updateProps({ min: e.target.value === '' ? undefined : Number(e.target.value) })
                }
              />
            </label>
            <label className="yudao-doc-field-row" style={{ flex: 1 }}>
              <span>最大值 (Max)</span>
              <input
                type="number"
                value={activeCtrl.max ?? ''}
                onChange={(e) =>
                  updateProps({ max: e.target.value === '' ? undefined : Number(e.target.value) })
                }
              />
            </label>
          </div>
          <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
            <label style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 11.5, cursor: 'pointer', flex: 1 }}>
              <input
                type="checkbox"
                checked={Boolean(activeCtrl.integer)}
                onChange={(e) => updateProps({ integer: e.target.checked })}
              />
              <span>仅允许整数 (integer)</span>
            </label>
            <input
              type="number"
              placeholder="小数位 precision"
              value={activeCtrl.precision ?? ''}
              onChange={(e) =>
                updateProps({
                  precision: e.target.value === '' ? undefined : Number(e.target.value),
                })
              }
              style={{
                width: 110,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
          </div>
        </div>
      )}

      {features.controlComputedAndVisibleIf && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">合同/病历风控敏感词标红与条件显隐</div>
          <label className="yudao-doc-field-row">
            <span>联动计算公式 (computedExpr)</span>
            <input
              type="text"
              placeholder="如 =price * qty 或 =CNMONEY(totalAmount)"
              value={activeCtrl.computedExpr || ''}
              onChange={(e) => updateProps({ computedExpr: e.target.value || undefined })}
            />
          </label>
          <label className="yudao-doc-field-row">
            <span>条件显隐表达式 (visibleIf)</span>
            <input
              type="text"
              placeholder="如 payMode==stage 或 amount>50000"
              value={activeCtrl.visibleIf || ''}
              onChange={(e) => updateProps({ visibleIf: e.target.value || undefined })}
            />
          </label>
          <div style={{ fontSize: 11, color: '#4e5565' }}>命中以下关键词时控件自动标红预警：</div>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}>
            {(activeCtrl.highlightRules ?? []).map((rule, idx) => (
              <span
                key={`${rule.keyword}_${idx}`}
                style={{
                  fontSize: 11,
                  background: '#eeeff1',
                  color: '#31363f',
                  border: '1px solid #e3e5ea',
                  padding: '2px 6px',
                  borderRadius: 4,
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: 4,
                }}
              >
                {rule.keyword}
                <button
                  type="button"
                  style={{ border: 'none', background: 'transparent', color: '#7d8698', cursor: 'pointer', padding: 0 }}
                  onClick={() => {
                    const next = (activeCtrl.highlightRules ?? []).filter((_, i) => i !== idx);
                    updateProps({ highlightRules: next });
                  }}
                >
                  ×
                </button>
              </span>
            ))}
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              placeholder="新增风控词（如：违约 / 无限连带 / 危急）"
              value={newRiskKw}
              onChange={(e) => setNewRiskKw(e.target.value)}
              style={{
                flex: 1,
                fontSize: 11.5,
                padding: '4px 6px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => {
                if (!newRiskKw.trim()) return;
                const next = [
                  ...(activeCtrl.highlightRules ?? []),
                  { keyword: newRiskKw.trim(), level: 'danger' as const },
                ];
                updateProps({ highlightRules: next });
                setNewRiskKw('');
              }}
            >
              + 预警词
            </button>
          </div>
        </div>
      )}

      {features.datasetBinding && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">业务数据集绑定</div>
          <label className="yudao-doc-field-row">
            <span>绑定数据路径 (bindingPath)</span>
            <select
              value={bindingInfo.effectiveBindingPath}
              onChange={(e) => {
                const nextPath = e.target.value || undefined;
                if (!nextPath && bindingInfo.matchedByTagFallback) {
                  updateProps({ bindingPath: undefined, tag: `${activeCtrl.tag}_manual` });
                } else {
                  updateProps({ bindingPath: nextPath });
                }
              }}
            >
              <option value="">-- 未绑定（人工填写） --</option>
              {bindingInfo.options.map((opt) => (
                <option key={opt.value} value={opt.value}>
                  {opt.label}
                </option>
              ))}
            </select>
          </label>
          {bindingInfo.matchedByTagFallback && (
            <div style={{ fontSize: 11, color: '#2c53f1', lineHeight: 1.4 }}>
              已通过标签键名 ({activeCtrl.tag}) 自动关联数据集字段「{bindingInfo.effectiveBindingPath}」
            </div>
          )}
        </div>
      )}

      <div style={{ display: 'flex', gap: 6 }}>
        <button
          type="button"
          className="yudao-doc-mini-btn"
          style={{ flex: 1 }}
          onClick={() =>
            commandService.syncExecuteCommand(DeleteDocSdtCommand.id, {
              unitId: unit.getUnitId(),
              controlId: activeCtrl.id,
              segmentId: activeCtrl.segmentId,
              keepText: true,
            })
          }
        >
          解除控件保留文字
        </button>
        <button
          type="button"
          className="yudao-doc-mini-btn is-danger"
          style={{ flex: 1 }}
          onClick={() =>
            commandService.syncExecuteCommand(DeleteDocSdtCommand.id, {
              unitId: unit.getUnitId(),
              controlId: activeCtrl.id,
              segmentId: activeCtrl.segmentId,
              keepText: false,
            })
          }
        >
          删除整个控件
        </button>
      </div>
    </div>
  );
};
