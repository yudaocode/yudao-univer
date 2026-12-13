import { generateRandomId, ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  AddPdfAnnotationReplyCommand,
  AddPdfElementCommand,
  AlignSelectedPdfElementsCommand,
  AssignPdfElementLayerCommand,
  AutoDetectPdfFormFieldsCommand,
  autoFixPdfAccessibilityUnit,
  buildPdfApprovalStampSvg,
  buildPdfTableThemePatch,
  convertPdfUnitToDocxBytes,
  convertPdfUnitToPptxBytes,
  convertPdfUnitToXlsxBytes,
  createPdfApprovalStampElement,
  DeletePdfAnnotationReplyCommand,
  DeleteSelectedPdfElementsCommand,
  DistributeSelectedPdfElementsCommand,
  DuplicateSelectedPdfElementsCommand,
  exportFormDataToXfdf,
  extractNativeTextSpansFromPdfBytes,
  extractPdfFormValues,
  extractPdfTableThemeFromElement,
  FindAndReplacePdfTextCommand,
  formatBatesNumber,
  formatPdfDateTimeValue,
  formatPdfListItemRows,
  getDefaultDateTimeFormat,
  getPdfStandardStampPreset,
  groupPdfTableThemePresets,
  importFormDataFromXfdf,
  inspectPdfAccessibility,
  type IPdfAccessibilityReport,
  type IPdfAnnotationReply,
  type IPdfBatesConfig,
  type IPdfBookmarkItem,
  type IPdfHeaderFooterConfig,
  IPdfIoService,
  type IPdfPageElement,
  type IPdfSecurityConfig,
  type IPdfSecurityPermissionFlags,
  IPdfSelectionService,
  type IPdfTableColumn,
  type IPdfTableThemeOptions,
  isCircleMarkChecked,
  isPdfListPresetOrdered,
  mmToPt,
  normalizeImageCrop,
  type PdfAlignMode,
  PDF_LIST_PRESET_SPECS,
  PDF_PAGE_PRESETS,
  PDF_STANDARD_STAMP_PRESETS,
  type PdfAnnotationReviewStatus,
  type PdfAnnotationType,
  type PdfApprovalStampShape,
  type PdfBatesPosition,
  type PdfDateTimeKind,
  type PdfDistributeDirection,
  PdfElementType,
  PdfListPresetId,
  type PdfPageRotation,
  type PdfStandardStampPresetId,
  type PdfTextOverflowMode,
  type PdfUnitModel,
  ptToMm,
  recalculatePdfFormFields,
  ReorderPdfLayerCommand,
  ReplacePdfSnapshotCommand,
  resolveCanonicalPdfListPresetId,
  resolvePdfTableThemeStyle,
  resolvePolygonNormalizedPoints,
  RestorePdfVersionCommand,
  RotatePdfPageCommand,
  sanitizePdfUnit,
  SavePdfVersionCommand,
  SetPdfAnnotationReviewStatusCommand,
  SetPdfBatesConfigCommand,
  SetPdfBookmarksCommand,
  SetPdfHeaderFooterConfigCommand,
  SetPdfNativeTextSpansCommand,
  SetPdfPageCropBoxCommand,
  SetPdfPageSizeCommand,
  SetPdfSecurityConfigCommand,
  UpdatePdfElementsCommand,
  UpdatePdfUnitPropsCommand,
} from '@yudaocode/univer-pdfs';
import React, { useState } from 'react';
import { of } from 'rxjs';
import {
  UiAccessibilityIcon,
  UiAiLayoutIcon,
  UiBatesStampIcon,
  UiBookmarkIcon,
  UiCompareDiffIcon,
  UiCropIcon,
  UiDistributeHIcon,
  UiDistributeVIcon,
  UiDocxFileIcon,
  UiFilePdfIcon,
  UiFormIcon,
  UiLayersIcon,
  UiLinkIcon,
  UiMessageReplyIcon,
  UiPptxSlideIcon,
  UiRulerGridIcon,
  UiSanitizeIcon,
  UiSearchReplaceIcon,
  UiShieldLockIcon,
  UiSplitMergeIcon,
  UiStampSealIcon,
  UiXlsxSheetIcon,
} from '../../icons/pdf-icons';
import {
  OpenPdfCompareModalOperation,
  OpenPdfSplitModalOperation,
  SetPdfInteractionModeOperation,
  SwitchPdfDisplayUnitOperation,
  TogglePdfCalibrationGridOperation,
  UploadBasePdfOperation,
} from '../../operations/pdf-ui.operation';
import {
  IPdfsUIFeatureService,
  isPdfElementTypeAllowed,
  isPdfShapeTypeAllowed,
} from '../../services/pdfs-ui-feature.service';

export const PdfInspectorPanel: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IPdfSelectionService);
  const ioService = useDependency(IPdfIoService);
  const featureService = useDependency(IPdfsUIFeatureService);
  const features = useObservable(featureService.features$, featureService.getFeatures());
  const editorEnabled = useObservable(featureService.editorEnabled$, featureService.isEditorEnabled());

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<PdfUnitModel>(UniverInstanceType.UNIVER_PDF),
    instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF),
    false,
    [instanceService]
  );

  const snapshot = useObservable(
    () => (unit ? unit.snapshotChanged$ : of(null)),
    unit ? unit.getSnapshot() : null,
    false,
    [unit]
  );

  const selState = useObservable(selectionService.state$, selectionService.getState());
  const displayUnit = useObservable(selectionService.displayUnit$, selectionService.getDisplayUnit());
  const showCalibrationGrid = useObservable(
    selectionService.showCalibrationGrid$,
    selectionService.getShowCalibrationGrid()
  );
  const versionsTick = useObservable(selectionService.versionsChange$, '');
  const [versionLabelInput, setVersionLabelInput] = useState('');
  const [aiPromptInput, setAiPromptInput] = useState(
    '生成 240×140mm 顺丰电子面单/三联采购出库套打模板，含 DataMatrix 追溯码、明细表与签收红章'
  );
  const [aiGenerating, setAiGenerating] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceValue, setReplaceValue] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  const [includeNativeText, setIncludeNativeText] = useState(true);
  const [replaceNotice, setReplaceNotice] = useState('');
  const [replyAuthorInput, setReplyAuthorInput] = useState('Reviewer');
  const [replyContentInput, setReplyContentInput] = useState('');
  const [stampPresetId, setStampPresetId] = useState<PdfStandardStampPresetId>('approved');
  const [stampSignerInput, setStampSignerInput] = useState('审阅组');
  const [stampDateInput, setStampDateInput] = useState(() => new Date().toISOString().slice(0, 10));
  const [stampShapeInput, setStampShapeInput] = useState<PdfApprovalStampShape>('rect');
  const [accessibilityReport, setAccessibilityReport] = useState<IPdfAccessibilityReport | null>(null);
  const [inspectorActionNotice, setInspectorActionNotice] = useState('');

  const currentSnapshot = snapshot ?? unit?.getSnapshot() ?? null;
  if (!currentSnapshot || !unit) return null;
  void versionsTick;

  if (!editorEnabled) {
    return (
      <div className="univer-pdf-inspector">
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">只读浏览模式</div>
          <div style={{ fontSize: 11.5, color: '#4E5565', lineHeight: 1.6 }}>
            当前处于只读浏览模式 (editor.enabled = false)。文档名称：{currentSnapshot.name}，共{' '}
            {currentSnapshot.document.pageOrder.length} 页。
          </div>
          <label className="univer-pdf-form-row">
            <span>显示单位</span>
            <select
              value={displayUnit}
              onChange={(e) =>
                commandService.executeCommand(SwitchPdfDisplayUnitOperation.id, {
                  unit: e.target.value as 'mm' | 'pt',
                })
              }
            >
              <option value="mm">毫米 (mm)</option>
              <option value="pt">点 (pt, 1/72 inch)</option>
            </select>
          </label>
        </div>
      </div>
    );
  }

  const activePageId = selState.activePageId ?? currentSnapshot.document.pageOrder[0];
  const selectedId = selState.selectedElementIds[0];
  const element = activePageId && selectedId ? unit.getElement(activePageId, selectedId) : undefined;

  const toUnitVal = (pt: number) => (displayUnit === 'mm' ? ptToMm(pt) : Math.round(pt * 100) / 100);
  const fromUnitVal = (val: number) => (displayUnit === 'mm' ? mmToPt(val) : val);

  const allDatasetFields = (currentSnapshot.metadata?.datasets ?? []).flatMap((ds) => ds.fields);

  const updateElement = (patch: Partial<IPdfPageElement>) => {
    if (!element) return;
    commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
      updates: [{ id: element.id, patch }],
    });
  };

  const runAlign = (mode: PdfAlignMode) => {
    commandService.syncExecuteCommand(AlignSelectedPdfElementsCommand.id, { mode });
  };

  const runDistribute = (direction: PdfDistributeDirection) => {
    commandService.syncExecuteCommand(DistributeSelectedPdfElementsCommand.id, { direction });
  };

  // Document & Paper Inspector when no element is selected
  if (!element) {
    const pageSize = currentSnapshot.document.pageSize;
    const activePage = activePageId ? currentSnapshot.document.pages[activePageId] : undefined;
    const versions = selectionService.listVersionSnapshots(unit.getUnitId());
    const formValues = extractPdfFormValues(currentSnapshot);
    const bookmarks: IPdfBookmarkItem[] =
      currentSnapshot.bookmarks ?? currentSnapshot.metadata?.bookmarks ?? [];
    const securityConfig: IPdfSecurityConfig = currentSnapshot.security ??
      currentSnapshot.metadata?.security ?? {
        enabled: false,
        userPassword: '',
        ownerPassword: '',
        keyLength: 128,
        permissions: {
          print: true,
          highResPrint: true,
          modify: true,
          copy: true,
          annotate: true,
          fillForms: true,
          assemble: true,
        },
      };
    const secPerms: IPdfSecurityPermissionFlags = {
      print: securityConfig.permissions?.print !== false,
      highResPrint:
        securityConfig.permissions?.highResPrint !== undefined
          ? Boolean(securityConfig.permissions.highResPrint)
          : securityConfig.permissions?.print !== false,
      modify: securityConfig.permissions?.modify !== false,
      copy: securityConfig.permissions?.copy !== false,
      annotate: securityConfig.permissions?.annotate !== false,
      fillForms: securityConfig.permissions?.fillForms !== false,
      assemble: securityConfig.permissions?.assemble !== false,
    };
    const updateSecurityConfig = (patch: Partial<IPdfSecurityConfig>) => {
      commandService.syncExecuteCommand(SetPdfSecurityConfigCommand.id, {
        unitId: unit.getUnitId(),
        security: {
          ...securityConfig,
          ...patch,
          permissions: {
            ...secPerms,
            ...(patch.permissions ?? {}),
          },
        },
      });
    };
    const batesConfig: IPdfBatesConfig = currentSnapshot.metadata?.batesConfig ?? {
      enabled: false,
      prefix: 'YD-DOC-',
      suffix: '',
      startNumber: 1,
      digits: 6,
      position: 'topRight',
    };
    const nativeSpansMap =
      currentSnapshot.metadata?.nativeTextSpansByPage ?? currentSnapshot.editState.nativeTextSpansByPage ?? {};
    const suppressedIds = new Set(currentSnapshot.editState.suppressedSourceIds ?? []);
    const activeNativeSpanCount = Object.values(nativeSpansMap).reduce(
      (sum, list) => sum + list.filter((s) => !s.suppressed && !suppressedIds.has(s.id)).length,
      0
    );

    const handleExtractBaseNativeText = async () => {
      const uri = currentSnapshot.sourceDocumentRef?.dataUri;
      if (!uri) return;
      try {
        const comma = uri.indexOf(',');
        const b64 = comma >= 0 ? uri.slice(comma + 1) : uri;
        const bin = atob(b64);
        const bytes = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        const spansByPage = await extractNativeTextSpansFromPdfBytes(bytes, currentSnapshot.document.pageOrder);
        commandService.syncExecuteCommand(SetPdfNativeTextSpansCommand.id, {
          unitId: unit.getUnitId(),
          nativeTextSpansByPage: spansByPage,
        });
        const total = Object.values(spansByPage).reduce((acc, arr) => acc + arr.length, 0);
        setReplaceNotice(`已提取 ${total} 处底稿原生文本片段`);
      } catch {
        setReplaceNotice('底稿原生文本解析失败');
      }
    };
    return (
      <div className="univer-pdf-inspector">
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">文档信息</div>
          <label className="univer-pdf-form-row">
            <span>文档名称</span>
            <input
              type="text"
              value={currentSnapshot.name}
              onChange={(e) =>
                commandService.syncExecuteCommand(UpdatePdfUnitPropsCommand.id, {
                  unitId: unit.getUnitId(),
                  patch: { name: e.target.value },
                })
              }
            />
          </label>
          <label className="univer-pdf-form-row">
            <span>显示单位</span>
            <select
              value={displayUnit}
              onChange={(e) =>
                commandService.executeCommand(SwitchPdfDisplayUnitOperation.id, {
                  unit: e.target.value as 'mm' | 'pt',
                })
              }
            >
              <option value="mm">毫米 (mm)</option>
              <option value="pt">点 (pt, 1/72 inch)</option>
            </select>
          </label>
          <label className="univer-pdf-checkbox-row">
            <input
              type="checkbox"
              checked={showCalibrationGrid}
              onChange={(e) => {
                const nextChecked = e.target.checked;
                commandService.executeCommand(TogglePdfCalibrationGridOperation.id, {
                  visible: nextChecked,
                });
                if (nextChecked && displayUnit !== 'mm') {
                  commandService.executeCommand(SwitchPdfDisplayUnitOperation.id, {
                    unit: 'mm',
                  });
                }
              }}
            />
            <UiRulerGridIcon />
            <span>毫米校准网格线 (5mm / 10mm 套打标尺)</span>
          </label>
        </div>

        {features.ai && (
          <div className="univer-pdf-inspector-section">
            <div className="univer-pdf-inspector-heading" style={{ justifyContent: 'flex-start', gap: 5 }}>
              <UiAiLayoutIcon style={{ color: '#4E5565' }} />
              <span>AI 智能票据套打生成</span>
            </div>
            <textarea
              rows={3}
              value={aiPromptInput}
              onChange={(e) => setAiPromptInput(e.target.value)}
              placeholder="输入票据尺寸与版面需求，例如：生成 240×140mm 三联采购出库套打模板，含 DataMatrix 追溯码..."
              style={{
                width: '100%',
                boxSizing: 'border-box',
                fontSize: 11.5,
                padding: '5px 7px',
                border: '1px solid #D5D8DF',
                borderRadius: 5,
                color: '#1B1C1F',
                background: '#FFFFFF',
                resize: 'vertical',
              }}
            />
            <div className="univer-pdf-btn-row" style={{ flexWrap: 'wrap' }}>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                onClick={() =>
                  setAiPromptInput('生成 240×140mm 顺丰电子面单/三联采购出库套打模板，含 DataMatrix 追溯码、明细表与签收红章')
                }
              >
                240×140 套打单
              </button>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                onClick={() => setAiPromptInput('生成 100×180mm 顺丰智慧物流电子面单，含 GS1-128 追溯条码与签收章')}
              >
                100×180 电子面单
              </button>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                onClick={() => setAiPromptInput('生成 80mm 门店热敏收银小票，含 PDF417 二维条码与商品明细表')}
              >
                80mm 热敏小票
              </button>
            </div>
            <button
              type="button"
              className="univer-pdf-mini-btn is-soft-primary"
              style={{ width: '100%' }}
              disabled={aiGenerating}
              onClick={async () => {
                setAiGenerating(true);
                try {
                  const generated = await ioService.generateTemplateByAi(aiPromptInput);
                  commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                    unitId: unit.getUnitId(),
                    snapshot: {
                      ...generated,
                      id: unit.getUnitId(),
                    },
                  });
                } finally {
                  setAiGenerating(false);
                }
              }}
            >
              {aiGenerating ? '正在智能排布毫米级版式...' : '一键生成毫米级套打模板'}
            </button>
          </div>
        )}

        {features.versions && (
          <div className="univer-pdf-inspector-section">
            <div className="univer-pdf-inspector-heading" style={{ justifyContent: 'space-between' }}>
              <span>历史版本快照 ({versions.length})</span>
              <button
                type="button"
                data-testid="pdf-inspector-open-compare-btn"
                className="univer-pdf-mini-btn"
                style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
                onClick={() =>
                  void commandService.executeCommand(OpenPdfCompareModalOperation.id, { open: true })
                }
              >
                <UiCompareDiffIcon style={{ color: '#2C53F1' }} />
                <span>文档版本比对</span>
              </button>
            </div>
            <div className="univer-pdf-btn-row">
              <input
                type="text"
                placeholder="版本备注（如：财务核定版）"
                value={versionLabelInput}
                onChange={(e) => setVersionLabelInput(e.target.value)}
                style={{
                  flex: 1,
                  fontSize: 11.5,
                  padding: '4px 6px',
                  border: '1px solid #D5D8DF',
                  borderRadius: 4,
                  color: '#1B1C1F',
                  background: '#FFFFFF',
                }}
              />
              <button
                type="button"
                className="univer-pdf-mini-btn is-soft-primary"
                onClick={() => {
                  commandService.syncExecuteCommand(SavePdfVersionCommand.id, {
                    unitId: unit.getUnitId(),
                    label: versionLabelInput || undefined,
                  });
                  setVersionLabelInput('');
                }}
              >
                存版本
              </button>
            </div>
            {versions.slice(0, 4).map((ver) => (
              <div
                key={ver.id}
                style={{
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'center',
                  fontSize: 11,
                  padding: '5px 7px',
                  background: '#F9FAFB',
                  border: '1px solid #E3E5EA',
                  borderRadius: 4,
                }}
              >
                <div>
                  <div style={{ fontWeight: 600, color: '#1B1C1F' }}>{ver.label}</div>
                  <div style={{ fontSize: 10, color: '#7D8698' }}>{ver.summary}</div>
                </div>
                <button
                  type="button"
                  className="univer-pdf-mini-btn"
                  onClick={() =>
                    commandService.syncExecuteCommand(RestorePdfVersionCommand.id, {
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

        {(features.form || features.acroForm) && Object.keys(formValues).length > 0 && (
          <div className="univer-pdf-inspector-section">
            <div className="univer-pdf-inspector-heading">交互式表单取值 (getFormValues)</div>
            <pre
              style={{
                margin: 0,
                maxHeight: 140,
                overflow: 'auto',
                background: '#F9FAFB',
                color: '#31363F',
                border: '1px solid #E3E5EA',
                padding: '6px 8px',
                borderRadius: 5,
                fontSize: 10.5,
              }}
            >
              {JSON.stringify(formValues, null, 2)}
            </pre>
          </div>
        )}

        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">纸张尺寸 ({displayUnit})</div>
          <label className="univer-pdf-form-row">
            <span>预设规格</span>
            <select
              value={pageSize.preset || 'CUSTOM'}
              onChange={(e) => {
                const key = e.target.value as keyof typeof PDF_PAGE_PRESETS;
                if (PDF_PAGE_PRESETS[key]) {
                  commandService.syncExecuteCommand(SetPdfPageSizeCommand.id, {
                    pageSize: PDF_PAGE_PRESETS[key],
                  });
                }
              }}
            >
              <option value="A4">A4 纵向 (210 × 297 mm)</option>
              <option value="A4_LANDSCAPE">A4 横向 (297 × 210 mm)</option>
              <option value="A5">A5 纵向 (148 × 210 mm)</option>
              <option value="INVOICE_240_140">240 × 140 mm 二等分针式票据</option>
              <option value="INVOICE_240_93">240 × 93 mm 三等分针式票据</option>
              <option value="LETTER">US Letter</option>
              <option value="RECEIPT_80MM">80mm 热敏票据</option>
              <option value="CUSTOM">自定义尺寸</option>
            </select>
          </label>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>宽度 ({displayUnit})</span>
              <input
                type="number"
                value={toUnitVal(pageSize.width)}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetPdfPageSizeCommand.id, {
                    pageSize: {
                      width: Math.max(72, fromUnitVal(Number(e.target.value) || 0)),
                      height: pageSize.height,
                      preset: 'CUSTOM',
                    },
                  })
                }
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>高度 ({displayUnit})</span>
              <input
                type="number"
                value={toUnitVal(pageSize.height)}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetPdfPageSizeCommand.id, {
                    pageSize: {
                      width: pageSize.width,
                      height: Math.max(72, fromUnitVal(Number(e.target.value) || 0)),
                      preset: 'CUSTOM',
                    },
                  })
                }
              />
            </label>
          </div>
          {activePage && (
            <>
              {features.pageRotate && (
                <label className="univer-pdf-form-row" style={{ marginTop: 4 }}>
                  <span>当前页旋转</span>
                  <select
                    value={activePage.rotation ?? 0}
                    onChange={(e) =>
                      commandService.syncExecuteCommand(RotatePdfPageCommand.id, {
                        pageId: activePage.id,
                        rotation: (Number(e.target.value) || 0) as PdfPageRotation,
                      })
                    }
                  >
                    <option value={0}>0° 正常纵向</option>
                    <option value={90}>90° 顺时针旋转</option>
                    <option value={180}>180° 倒置翻转</option>
                    <option value={270}>270° 逆时针旋转</option>
                  </select>
                </label>
              )}
              {features.cropBox && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                  <label className="univer-pdf-checkbox-row">
                    <input
                      type="checkbox"
                      checked={Boolean(activePage.cropBox)}
                      onChange={(e) => {
                        if (e.target.checked) {
                          const pSz = activePage.pageSize ?? pageSize;
                          commandService.syncExecuteCommand(SetPdfPageCropBoxCommand.id, {
                            pageId: activePage.id,
                            cropBox: {
                              left: Math.round(pSz.width * 0.05),
                              top: Math.round(pSz.height * 0.05),
                              width: Math.round(pSz.width * 0.9),
                              height: Math.round(pSz.height * 0.9),
                            },
                          });
                        } else {
                          commandService.syncExecuteCommand(SetPdfPageCropBoxCommand.id, {
                            pageId: activePage.id,
                            cropBox: undefined,
                          });
                        }
                      }}
                    />
                    <UiCropIcon />
                    <span>启用当前页裁切框 (CropBox)</span>
                  </label>
                  <div className="univer-pdf-btn-row">
                    <button
                      type="button"
                      data-testid="pdf-inspector-enter-crop-btn"
                      className="univer-pdf-mini-btn"
                      style={{ flex: 1, display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                      onClick={() =>
                        void commandService.executeCommand(SetPdfInteractionModeOperation.id, { mode: 'crop' })
                      }
                    >
                      <UiCropIcon />
                      <span>画布拖拽裁切</span>
                    </button>
                    <button
                      type="button"
                      data-testid="pdf-inspector-open-split-btn"
                      className="univer-pdf-mini-btn"
                      style={{ flex: 1, display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                      onClick={() =>
                        void commandService.executeCommand(OpenPdfSplitModalOperation.id, { open: true })
                      }
                    >
                      <UiSplitMergeIcon />
                      <span>拆分提取</span>
                    </button>
                  </div>
                </div>
              )}
              <div className="univer-pdf-btn-row" style={{ marginTop: 4 }}>
                <button
                  type="button"
                  data-testid="pdf-inspector-export-docx-btn"
                  className="univer-pdf-mini-btn"
                  style={{ flex: 1, display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                  onClick={() => {
                    const docxBytes = convertPdfUnitToDocxBytes(currentSnapshot);
                    if (
                      typeof document !== 'undefined' &&
                      typeof URL !== 'undefined' &&
                      typeof URL.createObjectURL === 'function'
                    ) {
                      const blob = new Blob([docxBytes.slice().buffer as ArrayBuffer], {
                        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                      });
                      const url = URL.createObjectURL(blob);
                      const a = document.createElement('a');
                      a.href = url;
                      a.download = `${(currentSnapshot.name || 'document').replace(/[\\/:*?"<>|]+/g, '_')}.docx`;
                      document.body.appendChild(a);
                      a.click();
                      a.remove();
                      setTimeout(() => URL.revokeObjectURL(url), 10_000);
                    }
                    setInspectorActionNotice('已生成可编辑 Word (.docx) 文档');
                  }}
                >
                  <UiDocxFileIcon style={{ color: '#2C53F1' }} />
                  <span>导出 Word (.docx)</span>
                </button>
                <button
                  type="button"
                  data-testid="pdf-inspector-export-xlsx-btn"
                  className="univer-pdf-mini-btn"
                  style={{ flex: 1, display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                  onClick={() => {
                    const xlsxBytes = convertPdfUnitToXlsxBytes(currentSnapshot);
                    if (
                      typeof document !== 'undefined' &&
                      typeof URL !== 'undefined' &&
                      typeof URL.createObjectURL === 'function'
                    ) {
                      const blob = new Blob([xlsxBytes.slice().buffer as ArrayBuffer], {
                        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                      });
                      const url = URL.createObjectURL(blob);
                      const a = document.createElement('a');
                      a.href = url;
                      a.download = `${(currentSnapshot.name || 'workbook').replace(/[\\/:*?"<>|]+/g, '_')}.xlsx`;
                      document.body.appendChild(a);
                      a.click();
                      a.remove();
                      setTimeout(() => URL.revokeObjectURL(url), 10_000);
                    }
                    setInspectorActionNotice('已生成可编辑 Excel (.xlsx) 工作簿');
                  }}
                >
                  <UiXlsxSheetIcon style={{ color: '#16A34A' }} />
                  <span>导出 Excel (.xlsx)</span>
                </button>
              </div>
              <button
                type="button"
                data-testid="pdf-inspector-export-pptx-btn"
                className="univer-pdf-mini-btn"
                style={{ width: '100%', marginTop: 4, display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 5 }}
                onClick={() => {
                  const pptxBytes = convertPdfUnitToPptxBytes(currentSnapshot);
                  if (typeof document !== 'undefined' && typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function') {
                    const blob = new Blob([pptxBytes.slice().buffer as ArrayBuffer], {
                      type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
                    });
                    const url = URL.createObjectURL(blob);
                    const a = document.createElement('a');
                    a.href = url;
                    a.download = `${(currentSnapshot.name || 'presentation').replace(/[\\/:*?"<>|]+/g, '_')}.pptx`;
                    document.body.appendChild(a);
                    a.click();
                    a.remove();
                    setTimeout(() => URL.revokeObjectURL(url), 10_000);
                  }
                  setInspectorActionNotice('已生成可编辑 PPTX (.pptx) 演示文稿');
                }}
              >
                <UiPptxSlideIcon style={{ color: '#2C53F1' }} />
                <span>导出可编辑 PPTX 演示文稿 (.pptx)</span>
              </button>
            </>
          )}
        </div>

        {/* Standard Approval Stamp Library & Dynamic Stamp Builder */}
        {(isPdfElementTypeAllowed(PdfElementType.STAMP, features) ||
          isPdfElementTypeAllowed(PdfElementType.SVG, features)) && (() => {
          const activeStampPreset =
            getPdfStandardStampPreset(stampPresetId) ?? PDF_STANDARD_STAMP_PRESETS[0];
          const previewSvg = buildPdfApprovalStampSvg({
            preset: activeStampPreset.id,
            title: activeStampPreset.title,
            subtitle: activeStampPreset.subtitle,
            signer: stampSignerInput,
            dateText: stampDateInput,
            color: activeStampPreset.color,
            shape: stampShapeInput,
          });
          const previewDataUri = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(previewSvg)}`;

          return (
            <div className="univer-pdf-inspector-section" data-testid="pdf-inspector-stamp-library">
              <div className="univer-pdf-inspector-heading" style={{ justifyContent: 'flex-start', gap: 5 }}>
                <UiStampSealIcon style={{ color: '#4E5565' }} />
                <span>标准审阅图章库与动态签章</span>
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(4, 1fr)', gap: 4 }}>
                {PDF_STANDARD_STAMP_PRESETS.map((preset) => {
                  const selected = preset.id === activeStampPreset.id;
                  return (
                    <button
                      key={preset.id}
                      type="button"
                      data-testid={`pdf-stamp-preset-${preset.id}`}
                      onClick={() => {
                        setStampPresetId(preset.id);
                        setStampShapeInput(preset.shape);
                      }}
                      style={{
                        padding: '4px 3px',
                        fontSize: 10.5,
                        fontWeight: selected ? 600 : 500,
                        borderRadius: 4,
                        border: selected ? `1.5px solid ${preset.color}` : '1px solid #E3E5EA',
                        background: selected ? '#F9FAFB' : '#FFFFFF',
                        color: preset.color,
                        cursor: 'pointer',
                        overflow: 'hidden',
                        textOverflow: 'ellipsis',
                        whiteSpace: 'nowrap',
                      }}
                      title={`${preset.title} (${preset.subtitle})`}
                    >
                      {preset.title}
                    </button>
                  );
                })}
              </div>
              <div className="univer-pdf-grid-2">
                <label className="univer-pdf-form-col">
                  <span>签署人 / 部门</span>
                  <input
                    type="text"
                    data-testid="pdf-stamp-signer-input"
                    value={stampSignerInput}
                    placeholder="如：法务部 · 王工"
                    onChange={(e) => setStampSignerInput(e.target.value)}
                  />
                </label>
                <label className="univer-pdf-form-col">
                  <span>签章日期</span>
                  <input
                    type="text"
                    data-testid="pdf-stamp-date-input"
                    value={stampDateInput}
                    placeholder="YYYY-MM-DD"
                    onChange={(e) => setStampDateInput(e.target.value)}
                  />
                </label>
              </div>
              <label className="univer-pdf-form-row">
                <span>图章外框版式</span>
                <select
                  data-testid="pdf-stamp-shape-select"
                  value={stampShapeInput}
                  onChange={(e) => setStampShapeInput(e.target.value as PdfApprovalStampShape)}
                >
                  <option value="rect">标准方章 (rect)</option>
                  <option value="pill">圆角胶囊章 (pill)</option>
                  <option value="circle">双环公章圆章 (circle)</option>
                </select>
              </label>
              <div
                style={{
                  padding: '6px 8px',
                  background: '#F9FAFB',
                  border: '1px dashed #D5D8DF',
                  borderRadius: 5,
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  minHeight: 54,
                }}
              >
                <img
                  src={previewDataUri}
                  alt={activeStampPreset.title}
                  style={{ maxHeight: 58, maxWidth: '100%', objectFit: 'contain' }}
                />
              </div>
              <button
                type="button"
                data-testid="pdf-stamp-insert-btn"
                className="univer-pdf-mini-btn is-soft-primary"
                style={{ width: '100%' }}
                onClick={() => {
                  const useStampType = isPdfElementTypeAllowed(PdfElementType.STAMP, features);
                  const built = createPdfApprovalStampElement({
                    preset: activeStampPreset.id,
                    title: activeStampPreset.title,
                    subtitle: activeStampPreset.subtitle,
                    signer: stampSignerInput,
                    dateText: stampDateInput,
                    color: activeStampPreset.color,
                    shape: stampShapeInput,
                  });
                  commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                    pageId: activePageId,
                    elementType: useStampType ? PdfElementType.STAMP : PdfElementType.SVG,
                    element: useStampType
                      ? built
                      : {
                          type: PdfElementType.SVG,
                          name: built.name,
                          svgContent: previewSvg,
                          opacity: 0.92,
                          transform: built.transform,
                        },
                  });
                }}
              >
                一键加盖动态图章至当前页
              </button>
            </div>
          );
        })()}

        {/* Native Text Extraction & Find-and-Replace */}
        {features.findReplace && (
          <div className="univer-pdf-inspector-section">
            <div className="univer-pdf-inspector-heading" style={{ justifyContent: 'space-between' }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                <UiSearchReplaceIcon style={{ color: '#4E5565' }} />
                <span>全文与底稿文本查找替换</span>
              </span>
              {activeNativeSpanCount > 0 && (
                <code style={{ color: '#2C53F1' }}>原生片段 {activeNativeSpanCount}</code>
              )}
            </div>
            <div className="univer-pdf-grid-2">
              <label className="univer-pdf-form-col">
                <span>查找内容</span>
                <input
                  type="text"
                  placeholder="输入查找词..."
                  value={findQuery}
                  onChange={(e) => setFindQuery(e.target.value)}
                />
              </label>
              <label className="univer-pdf-form-col">
                <span>替换为</span>
                <input
                  type="text"
                  placeholder="输入替换内容..."
                  value={replaceValue}
                  onChange={(e) => setReplaceValue(e.target.value)}
                />
              </label>
            </div>
            <div style={{ display: 'flex', gap: 10 }}>
              <label className="univer-pdf-checkbox-row">
                <input
                  type="checkbox"
                  checked={matchCase}
                  onChange={(e) => setMatchCase(e.target.checked)}
                />
                <span>区分大小写</span>
              </label>
              <label className="univer-pdf-checkbox-row">
                <input
                  type="checkbox"
                  checked={includeNativeText}
                  onChange={(e) => setIncludeNativeText(e.target.checked)}
                />
                <span>含原稿底层文本</span>
              </label>
            </div>
            <div className="univer-pdf-btn-row">
              <button
                type="button"
                className="univer-pdf-mini-btn is-soft-primary"
                style={{ flex: 1 }}
                disabled={!findQuery}
                onClick={() => {
                  let count = 0;
                  commandService.syncExecuteCommand(FindAndReplacePdfTextCommand.id, {
                    unitId: unit.getUnitId(),
                    query: findQuery,
                    replacement: replaceValue,
                    matchCase,
                    includeNativeText,
                    onResult: (n: number) => {
                      count = n;
                    },
                  });
                  setReplaceNotice(count > 0 ? `已完成 ${count} 处替换（支持 Ctrl+Z 撤销）` : '未匹配到待替换内容');
                }}
              >
                全篇查找替换
              </button>
              {currentSnapshot.sourceDocumentRef?.dataUri && (
                <button type="button" className="univer-pdf-mini-btn" onClick={handleExtractBaseNativeText}>
                  提取底稿文本
                </button>
              )}
            </div>
            {replaceNotice && (
              <div style={{ fontSize: 10.5, color: '#2C53F1', background: '#F3F5FF', padding: '4px 6px', borderRadius: 4 }}>
                {replaceNotice}
              </div>
            )}
          </div>
        )}

        {/* Bookmarks (`/Outlines`) Configuration */}
        {features.bookmarks && (
          <div className="univer-pdf-inspector-section">
            <div className="univer-pdf-inspector-heading">
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                <UiBookmarkIcon style={{ color: '#4E5565' }} />
                <span>文档书签大纲 (/Outlines · {bookmarks.length})</span>
              </span>
              <button
                type="button"
                className="univer-pdf-mini-btn is-soft-primary"
                onClick={() => {
                  const activeIdx = Math.max(0, currentSnapshot.document.pageOrder.indexOf(activePageId));
                  const nextList: IPdfBookmarkItem[] = [
                    ...bookmarks,
                    {
                      id: `bm-${generateRandomId(5)}`,
                      title: `第 ${bookmarks.length + 1} 节`,
                      pageIndex: activeIdx,
                    },
                  ];
                  commandService.syncExecuteCommand(SetPdfBookmarksCommand.id, {
                    unitId: unit.getUnitId(),
                    bookmarks: nextList,
                  });
                }}
              >
                + 新增书签
              </button>
            </div>
            {bookmarks.map((bm, idx) => (
              <div key={bm.id} style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
                <input
                  type="text"
                  value={bm.title}
                  placeholder="书签标题"
                  onChange={(e) => {
                    const next = [...bookmarks];
                    next[idx] = { ...bm, title: e.target.value };
                    commandService.syncExecuteCommand(SetPdfBookmarksCommand.id, {
                      unitId: unit.getUnitId(),
                      bookmarks: next,
                    });
                  }}
                  style={{ flex: 1, fontSize: 11, padding: '3px 5px', border: '1px solid #E3E5EA', borderRadius: 4 }}
                />
                <select
                  value={bm.pageIndex}
                  onChange={(e) => {
                    const next = [...bookmarks];
                    next[idx] = { ...bm, pageIndex: Number(e.target.value) || 0 };
                    commandService.syncExecuteCommand(SetPdfBookmarksCommand.id, {
                      unitId: unit.getUnitId(),
                      bookmarks: next,
                    });
                  }}
                  style={{ fontSize: 10.5, padding: '3px 4px', border: '1px solid #E3E5EA', borderRadius: 4 }}
                >
                  {currentSnapshot.document.pageOrder.map((pid, pIdx) => (
                    <option key={pid} value={pIdx}>
                      P{pIdx + 1}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  className="univer-pdf-mini-btn is-danger"
                  onClick={() => {
                    const next = bookmarks.filter((_, i) => i !== idx);
                    commandService.syncExecuteCommand(SetPdfBookmarksCommand.id, {
                      unitId: unit.getUnitId(),
                      bookmarks: next,
                    });
                  }}
                >
                  ×
                </button>
              </div>
            ))}
          </div>
        )}

        {/* Bates Legal Numbering Configuration */}
        {features.bates && (
          <div className="univer-pdf-inspector-section">
            <div className="univer-pdf-inspector-heading">
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                <UiBatesStampIcon style={{ color: '#4E5565' }} />
                <span>Bates 归档编码 (连续证据码)</span>
              </span>
            </div>
            <label className="univer-pdf-checkbox-row">
              <input
                type="checkbox"
                checked={Boolean(batesConfig.enabled)}
                onChange={(e) =>
                  commandService.syncExecuteCommand(SetPdfBatesConfigCommand.id, {
                    unitId: unit.getUnitId(),
                    batesConfig: { ...batesConfig, enabled: e.target.checked },
                  })
                }
              />
              <span>导出时在每页自动印制连续 Bates 编码</span>
            </label>
            {batesConfig.enabled && (
              <>
                <div className="univer-pdf-grid-2">
                  <label className="univer-pdf-form-col">
                    <span>前缀 (Prefix)</span>
                    <input
                      type="text"
                      value={batesConfig.prefix ?? 'YD-DOC-'}
                      onChange={(e) =>
                        commandService.syncExecuteCommand(SetPdfBatesConfigCommand.id, {
                          unitId: unit.getUnitId(),
                          batesConfig: { ...batesConfig, prefix: e.target.value },
                        })
                      }
                    />
                  </label>
                  <label className="univer-pdf-form-col">
                    <span>起始序号</span>
                    <input
                      type="number"
                      min={0}
                      value={batesConfig.startNumber ?? 1}
                      onChange={(e) =>
                        commandService.syncExecuteCommand(SetPdfBatesConfigCommand.id, {
                          unitId: unit.getUnitId(),
                          batesConfig: { ...batesConfig, startNumber: Math.max(0, Number(e.target.value) || 0) },
                        })
                      }
                    />
                  </label>
                  <label className="univer-pdf-form-col">
                    <span>数字位数</span>
                    <input
                      type="number"
                      min={1}
                      max={12}
                      value={batesConfig.digits ?? 6}
                      onChange={(e) =>
                        commandService.syncExecuteCommand(SetPdfBatesConfigCommand.id, {
                          unitId: unit.getUnitId(),
                          batesConfig: {
                            ...batesConfig,
                            digits: Math.max(1, Math.min(12, Number(e.target.value) || 6)),
                          },
                        })
                      }
                    />
                  </label>
                  <label className="univer-pdf-form-col">
                    <span>位置</span>
                    <select
                      value={batesConfig.position ?? 'topRight'}
                      onChange={(e) =>
                        commandService.syncExecuteCommand(SetPdfBatesConfigCommand.id, {
                          unitId: unit.getUnitId(),
                          batesConfig: { ...batesConfig, position: e.target.value as PdfBatesPosition },
                        })
                      }
                    >
                      <option value="topRight">右上角</option>
                      <option value="topLeft">左上角</option>
                      <option value="bottomRight">右下角</option>
                      <option value="bottomLeft">左下角</option>
                    </select>
                  </label>
                </div>
                <div
                  style={{
                    fontSize: 10.5,
                    color: '#4E5565',
                    background: '#F9FAFB',
                    padding: '4px 6px',
                    borderRadius: 4,
                    border: '1px solid #E3E5EA',
                  }}
                >
                  编码预览：<code>{formatBatesNumber(batesConfig, 0)}</code>
                </div>
              </>
            )}
          </div>
        )}

        {/* Page Header & Footer Configuration */}
        {features.headerFooter &&
          (() => {
            const hf: IPdfHeaderFooterConfig = currentSnapshot.metadata?.headerFooterConfig ?? {
              enabled: false,
              headerCenter: '{{title}}',
              footerCenter: '第 {{page}} / {{totalPages}} 页',
              fontSize: 9,
            };
            return (
              <div className="univer-pdf-inspector-section">
                <div className="univer-pdf-inspector-heading">页眉页脚与页码配置</div>
                <label className="univer-pdf-checkbox-row">
                  <input
                    type="checkbox"
                    checked={Boolean(hf.enabled)}
                    onChange={(e) =>
                      commandService.syncExecuteCommand(SetPdfHeaderFooterConfigCommand.id, {
                        unitId: unit.getUnitId(),
                        headerFooterConfig: { ...hf, enabled: e.target.checked },
                      })
                    }
                  />
                  <span>导出时自动印制统一页眉与页脚</span>
                </label>
                {hf.enabled && (
                  <div className="univer-pdf-grid-2">
                    <label className="univer-pdf-form-col">
                      <span>页眉居中</span>
                      <input
                        type="text"
                        placeholder="{{title}}"
                        value={hf.headerCenter ?? ''}
                        onChange={(e) =>
                          commandService.syncExecuteCommand(SetPdfHeaderFooterConfigCommand.id, {
                            unitId: unit.getUnitId(),
                            headerFooterConfig: { ...hf, headerCenter: e.target.value },
                          })
                        }
                      />
                    </label>
                    <label className="univer-pdf-form-col">
                      <span>页脚居中</span>
                      <input
                        type="text"
                        placeholder="第 {{page}} / {{totalPages}} 页"
                        value={hf.footerCenter ?? ''}
                        onChange={(e) =>
                          commandService.syncExecuteCommand(SetPdfHeaderFooterConfigCommand.id, {
                            unitId: unit.getUnitId(),
                            headerFooterConfig: { ...hf, footerCenter: e.target.value },
                          })
                        }
                      />
                    </label>
                  </div>
                )}
              </div>
            );
          })()}

        {/* AcroForm Auto-Detect, Formula Recalc & XFDF Data IO */}
        {features.acroForm && (
          <div className="univer-pdf-inspector-section" data-testid="pdf-inspector-acroform-section">
            <div className="univer-pdf-inspector-heading" style={{ justifyContent: 'flex-start', gap: 5 }}>
              <UiFormIcon style={{ color: '#4E5565' }} />
              <span>智能表单域识别与 XFDF 数据互通</span>
            </div>
            <div className="univer-pdf-btn-row" style={{ flexWrap: 'wrap' }}>
              <button
                type="button"
                data-testid="pdf-inspector-auto-detect-forms-btn"
                className="univer-pdf-mini-btn is-soft-primary"
                onClick={() => {
                  let detectedEls: IPdfPageElement[] = [];
                  commandService.syncExecuteCommand(AutoDetectPdfFormFieldsCommand.id, {
                    unitId: unit.getUnitId(),
                    scope: 'all',
                    onDetected: (els: IPdfPageElement[]) => {
                      detectedEls = els;
                    },
                  });
                  if (detectedEls.length > 0) {
                    const msg = `已智能识别并生成 ${detectedEls.length} 个可填表单域`;
                    setReplaceNotice(msg);
                    setInspectorActionNotice(msg);
                  } else {
                    const msg = '未发现可识别的标签或下划线表单域';
                    setReplaceNotice(msg);
                    setInspectorActionNotice(msg);
                  }
                }}
              >
                智能识别可填表单域
              </button>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                onClick={() => {
                  const next = recalculatePdfFormFields(currentSnapshot);
                  commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                    unitId: unit.getUnitId(),
                    snapshot: next,
                  });
                  setReplaceNotice('已完成表单计算公式求值更新');
                  setInspectorActionNotice('已完成表单计算公式求值更新');
                }}
              >
                重算公式
              </button>
            </div>
            <div className="univer-pdf-btn-row">
              <button
                type="button"
                className="univer-pdf-mini-btn"
                style={{ flex: 1 }}
                onClick={() => {
                  const xml = exportFormDataToXfdf(currentSnapshot);
                  const blob = new Blob([xml], { type: 'application/vnd.adobe.xfdf' });
                  const url = URL.createObjectURL(blob);
                  const a = document.createElement('a');
                  a.href = url;
                  a.download = `${unit.getName() || 'form-data'}.xfdf`;
                  a.click();
                  setTimeout(() => URL.revokeObjectURL(url), 1000);
                }}
              >
                导出 XFDF
              </button>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                style={{ flex: 1 }}
                onClick={() => {
                  const input = document.createElement('input');
                  input.type = 'file';
                  input.accept = '.xfdf,.xml,application/xml,text/xml';
                  input.onchange = async () => {
                    const file = input.files?.[0];
                    if (!file) return;
                    const xml = await file.text();
                    const next = importFormDataFromXfdf(currentSnapshot, xml);
                    commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                      unitId: unit.getUnitId(),
                      snapshot: next,
                    });
                    setReplaceNotice('已从 XFDF 导入表单数据并更新计算域');
                  };
                  input.click();
                }}
              >
                导入 XFDF
              </button>
            </div>
          </div>
        )}

        {/* Standard PDF Password Encryption & Permissions */}
        <div className="univer-pdf-inspector-section" data-testid="pdf-inspector-security-section">
          <div className="univer-pdf-inspector-heading" style={{ justifyContent: 'space-between' }}>
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
              <UiShieldLockIcon style={{ color: '#4E5565' }} />
              <span>文档加密与权限控制 (/Standard)</span>
            </span>
            {securityConfig.enabled && (
              <code style={{ color: '#2C53F1' }}>{securityConfig.keyLength ?? 128}-bit RC4</code>
            )}
          </div>
          <label className="univer-pdf-checkbox-row">
            <input
              type="checkbox"
              data-testid="pdf-security-enabled-checkbox"
              checked={Boolean(securityConfig.enabled)}
              onChange={(e) => updateSecurityConfig({ enabled: e.target.checked })}
            />
            <span>导出 PDF 时启用标准密码加密与权限控制</span>
          </label>
          {securityConfig.enabled && (
            <>
              <div className="univer-pdf-grid-2">
                <label className="univer-pdf-form-col">
                  <span>打开密码 (userPassword)</span>
                  <input
                    type="password"
                    data-testid="pdf-security-user-password"
                    placeholder="留空则免密打开"
                    value={securityConfig.userPassword ?? ''}
                    onChange={(e) => updateSecurityConfig({ userPassword: e.target.value })}
                  />
                </label>
                <label className="univer-pdf-form-col">
                  <span>权限主密码 (ownerPassword)</span>
                  <input
                    type="password"
                    data-testid="pdf-security-owner-password"
                    placeholder="主权限控制密码"
                    value={securityConfig.ownerPassword ?? ''}
                    onChange={(e) => updateSecurityConfig({ ownerPassword: e.target.value })}
                  />
                </label>
              </div>
              <label className="univer-pdf-form-row">
                <span>加密位数</span>
                <select
                  data-testid="pdf-security-key-length"
                  value={securityConfig.keyLength ?? 128}
                  onChange={(e) =>
                    updateSecurityConfig({
                      keyLength: Number(e.target.value) === 40 ? 40 : 128,
                    })
                  }
                >
                  <option value={128}>128-bit RC4 (PDF 1.4+ V=2, R=3)</option>
                  <option value={40}>40-bit RC4 (PDF 1.1 V=1, R=2)</option>
                </select>
              </label>
              <div className="univer-pdf-grid-2" style={{ gap: 5 }}>
                <label className="univer-pdf-checkbox-row" style={{ fontSize: 11 }}>
                  <input
                    type="checkbox"
                    checked={Boolean(secPerms.print)}
                    onChange={(e) =>
                      updateSecurityConfig({
                        permissions: {
                          ...secPerms,
                          print: e.target.checked,
                          ...(!e.target.checked ? { highResPrint: false } : {}),
                        },
                      })
                    }
                  />
                  <span>允许打印</span>
                </label>
                <label className="univer-pdf-checkbox-row" style={{ fontSize: 11 }}>
                  <input
                    type="checkbox"
                    checked={Boolean(secPerms.highResPrint)}
                    disabled={!secPerms.print}
                    onChange={(e) =>
                      updateSecurityConfig({
                        permissions: { ...secPerms, highResPrint: e.target.checked },
                      })
                    }
                  />
                  <span>允许高清打印</span>
                </label>
                <label className="univer-pdf-checkbox-row" style={{ fontSize: 11 }}>
                  <input
                    type="checkbox"
                    checked={Boolean(secPerms.copy)}
                    onChange={(e) =>
                      updateSecurityConfig({
                        permissions: { ...secPerms, copy: e.target.checked },
                      })
                    }
                  />
                  <span>允许复制文本</span>
                </label>
                <label className="univer-pdf-checkbox-row" style={{ fontSize: 11 }}>
                  <input
                    type="checkbox"
                    checked={Boolean(secPerms.modify)}
                    onChange={(e) =>
                      updateSecurityConfig({
                        permissions: { ...secPerms, modify: e.target.checked },
                      })
                    }
                  />
                  <span>允许修改内容</span>
                </label>
                <label className="univer-pdf-checkbox-row" style={{ fontSize: 11 }}>
                  <input
                    type="checkbox"
                    checked={Boolean(secPerms.annotate)}
                    onChange={(e) =>
                      updateSecurityConfig({
                        permissions: { ...secPerms, annotate: e.target.checked },
                      })
                    }
                  />
                  <span>允许批注签批</span>
                </label>
                <label className="univer-pdf-checkbox-row" style={{ fontSize: 11 }}>
                  <input
                    type="checkbox"
                    checked={Boolean(secPerms.fillForms)}
                    onChange={(e) =>
                      updateSecurityConfig({
                        permissions: { ...secPerms, fillForms: e.target.checked },
                      })
                    }
                  />
                  <span>允许填写表单</span>
                </label>
                <label className="univer-pdf-checkbox-row" style={{ fontSize: 11, gridColumn: 'span 2' }}>
                  <input
                    type="checkbox"
                    checked={Boolean(secPerms.assemble)}
                    onChange={(e) =>
                      updateSecurityConfig({
                        permissions: { ...secPerms, assemble: e.target.checked },
                      })
                    }
                  />
                  <span>允许页面组装与书签调整 (assemble)</span>
                </label>
              </div>
            </>
          )}
        </div>

        {/* PDF/UA Accessibility Inspection & Auto-Fix */}
        <div className="univer-pdf-inspector-section" data-testid="pdf-inspector-accessibility-section">
          <div className="univer-pdf-inspector-heading" style={{ justifyContent: 'space-between' }}>
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
              <UiAccessibilityIcon style={{ color: '#4E5565' }} />
              <span>无障碍检查与自动修复 (PDF/UA)</span>
            </span>
            {accessibilityReport && (
              <code
                data-testid="pdf-inspector-accessibility-score"
                style={{ color: accessibilityReport.compliant ? '#16A34A' : '#DC2626' }}
              >
                {accessibilityReport.compliant ? '合规 100%' : `${accessibilityReport.issues.length} 项待修复`}
              </code>
            )}
          </div>
          <label className="univer-pdf-checkbox-row">
            <input
              type="checkbox"
              data-testid="pdf-inspector-tagged-pdf-checkbox"
              checked={Boolean(
                currentSnapshot.accessibilityTagged ??
                  currentSnapshot.document?.metadata?.taggedPdf ??
                  currentSnapshot.metadata?.taggedPdf
              )}
              onChange={(e) => {
                const enabled = e.target.checked;
                commandService.syncExecuteCommand(UpdatePdfUnitPropsCommand.id, {
                  unitId: unit.getUnitId(),
                  patch: {
                    accessibilityTagged: enabled,
                    metadata: {
                      ...(currentSnapshot.metadata ?? {}),
                      accessibilityTagged: enabled,
                      taggedPdf: enabled,
                    },
                  },
                });
              }}
            />
            <span>导出 PDF 时嵌入标签阅读顺序树 (/StructTreeRoot)</span>
          </label>
          <div className="univer-pdf-btn-row">
            <button
              type="button"
              data-testid="pdf-inspector-check-accessibility-btn"
              className="univer-pdf-mini-btn"
              style={{ flex: 1 }}
              onClick={() => {
                const report = inspectPdfAccessibility(currentSnapshot);
                setAccessibilityReport(report);
                setInspectorActionNotice(
                  report.compliant
                    ? 'PDF/UA 无障碍检查通过，未发现合规问题'
                    : `无障碍检查发现 ${report.issues.length} 项待优化问题`
                );
              }}
            >
              无障碍检查
            </button>
            <button
              type="button"
              data-testid="pdf-inspector-autofix-accessibility-btn"
              className="univer-pdf-mini-btn is-soft-primary"
              style={{ flex: 1 }}
              onClick={() => {
                const fixed = autoFixPdfAccessibilityUnit(currentSnapshot);
                commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                  unitId: unit.getUnitId(),
                  snapshot: fixed,
                });
                const verified = inspectPdfAccessibility(fixed);
                setAccessibilityReport(verified);
                setInspectorActionNotice('已自动补全文档语言、标题、替代文本与对比度无障碍属性');
              }}
            >
              自动修复无障碍
            </button>
          </div>
          {accessibilityReport && accessibilityReport.issues.length > 0 && (
            <div
              data-testid="pdf-inspector-accessibility-issues"
              style={{
                display: 'flex',
                flexDirection: 'column',
                gap: 4,
                maxHeight: 120,
                overflowY: 'auto',
                padding: '6px 8px',
                background: '#FEF2F2',
                border: '1px solid #FECACA',
                borderRadius: 4,
                fontSize: 10.5,
                color: '#991B1B',
              }}
            >
              {accessibilityReport.issues.map((issue, idx) => (
                <div key={`${issue.code}-${idx}`}>
                  <strong>[{issue.code}]</strong> {issue.message}
                </div>
              ))}
            </div>
          )}
        </div>

        {/* Metadata Sanitize Action */}
        {features.sanitize && (
          <div className="univer-pdf-inspector-section" data-testid="pdf-inspector-sanitize-section">
            <div className="univer-pdf-inspector-heading" style={{ justifyContent: 'flex-start', gap: 5 }}>
              <UiSanitizeIcon style={{ color: '#4E5565' }} />
              <span>隐私与元数据脱敏 (Sanitize)</span>
            </div>
            <button
              type="button"
              data-testid="pdf-inspector-sanitize-btn"
              className="univer-pdf-mini-btn"
              style={{ width: '100%' }}
              onClick={() => {
                const cleaned = sanitizePdfUnit(currentSnapshot);
                commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                  unitId: unit.getUnitId(),
                  snapshot: cleaned,
                });
                const msg = '已完成隐私与元数据脱敏：清理隐藏元数据、审阅批注、内嵌脚本与敏感附件';
                setReplaceNotice(msg);
                setInspectorActionNotice(msg);
              }}
            >
              隐私与元数据脱敏 (Sanitize)
            </button>
          </div>
        )}

        {inspectorActionNotice && (
          <div
            data-testid="pdf-inspector-action-notice"
            style={{
              fontSize: 11,
              color: '#2C53F1',
              background: '#F3F5FF',
              border: '1px solid #D2DAFA',
              padding: '6px 8px',
              borderRadius: 5,
            }}
          >
            {inspectorActionNotice}
          </div>
        )}

        {features.basePdfOverlay && (
          <div className="univer-pdf-inspector-section">
            <div className="univer-pdf-inspector-heading">套打底图 PDF (sourceDocumentRef)</div>
            {currentSnapshot.sourceDocumentRef ? (
              <div className="univer-pdf-source-card">
                <div style={{ display: 'flex', alignItems: 'center', gap: 5 }}>
                  <UiFilePdfIcon />
                  <span>{currentSnapshot.sourceDocumentRef.fileName || 'Imported PDF'}</span>
                </div>
                <div className="univer-pdf-btn-row">
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    onClick={() => commandService.syncExecuteCommand(UploadBasePdfOperation.id)}
                  >
                    更换底图
                  </button>
                  <button
                    type="button"
                    className="univer-pdf-mini-btn is-danger"
                    onClick={() =>
                      commandService.syncExecuteCommand(UpdatePdfUnitPropsCommand.id, {
                        unitId: unit.getUnitId(),
                        patch: { sourceDocumentRef: null },
                      })
                    }
                  >
                    移除底图
                  </button>
                </div>
              </div>
            ) : (
              <button
                type="button"
                className="univer-pdf-mini-btn is-soft-primary"
                style={{ width: '100%' }}
                onClick={() => commandService.syncExecuteCommand(UploadBasePdfOperation.id)}
              >
                上传已有 PDF 作为套打底稿
              </button>
            )}
          </div>
        )}
      </div>
    );
  }

  return (
    <div className="univer-pdf-inspector">
      {/* Quick Actions & 8-Way Alignment / Distribution */}
      <div className="univer-pdf-inspector-section">
        <div className="univer-pdf-inspector-heading">
          <span>
            元素：{element.type.toUpperCase()}
            {selState.selectedElementIds.length > 1 ? ` (多选 ${selState.selectedElementIds.length} 项)` : ''}
          </span>
          <code>{element.id}</code>
        </div>
        <div className="univer-pdf-btn-row">
          <button
            type="button"
            className="univer-pdf-mini-btn"
            onClick={() => commandService.syncExecuteCommand(ReorderPdfLayerCommand.id, { mode: 'front' })}
          >
            置顶
          </button>
          <button
            type="button"
            className="univer-pdf-mini-btn"
            onClick={() => commandService.syncExecuteCommand(ReorderPdfLayerCommand.id, { mode: 'back' })}
          >
            置底
          </button>
          <button
            type="button"
            className="univer-pdf-mini-btn"
            onClick={() => commandService.syncExecuteCommand(DuplicateSelectedPdfElementsCommand.id)}
          >
            复制
          </button>
          <button
            type="button"
            className="univer-pdf-mini-btn is-danger"
            onClick={() => commandService.syncExecuteCommand(DeleteSelectedPdfElementsCommand.id)}
          >
            删除
          </button>
        </div>

        <div className="univer-pdf-btn-row">
          <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('left')}>
            左对齐
          </button>
          <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('center')}>
            水平居中
          </button>
          <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('right')}>
            右对齐
          </button>
          <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('top')}>
            顶对齐
          </button>
          <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('middle')}>
            垂直居中
          </button>
          <button type="button" className="univer-pdf-mini-btn" onClick={() => runAlign('bottom')}>
            底对齐
          </button>
          <button
            type="button"
            className="univer-pdf-mini-btn"
            style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
            disabled={selState.selectedElementIds.length < 3}
            title="选择 3 个及以上元素执行水平等距分布"
            onClick={() => runDistribute('horizontal')}
          >
            <UiDistributeHIcon />
            <span>水平等距分布</span>
          </button>
          <button
            type="button"
            className="univer-pdf-mini-btn"
            style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}
            disabled={selState.selectedElementIds.length < 3}
            title="选择 3 个及以上元素执行垂直等距分布"
            onClick={() => runDistribute('vertical')}
          >
            <UiDistributeVIcon />
            <span>垂直等距分布</span>
          </button>
        </div>
      </div>

      {/* Geometry & Rotation */}
      <div className="univer-pdf-inspector-section">
        <div className="univer-pdf-inspector-heading">坐标、尺寸 ({displayUnit}) 与旋转</div>
        <div className="univer-pdf-grid-2">
          <label className="univer-pdf-form-col">
            <span>X ({displayUnit})</span>
            <input
              type="number"
              step="0.5"
              value={toUnitVal(element.transform.left)}
              onChange={(e) =>
                updateElement({
                  transform: { ...element.transform, left: fromUnitVal(Number(e.target.value) || 0) },
                })
              }
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>Y ({displayUnit})</span>
            <input
              type="number"
              step="0.5"
              value={toUnitVal(element.transform.top)}
              onChange={(e) =>
                updateElement({
                  transform: { ...element.transform, top: fromUnitVal(Number(e.target.value) || 0) },
                })
              }
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>宽 W ({displayUnit})</span>
            <input
              type="number"
              step="0.5"
              value={toUnitVal(element.transform.width)}
              onChange={(e) =>
                updateElement({
                  transform: { ...element.transform, width: Math.max(10, fromUnitVal(Number(e.target.value) || 10)) },
                })
              }
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>高 H ({displayUnit})</span>
            <input
              type="number"
              step="0.5"
              value={toUnitVal(element.transform.height)}
              onChange={(e) =>
                updateElement({
                  transform: { ...element.transform, height: Math.max(6, fromUnitVal(Number(e.target.value) || 6)) },
                })
              }
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>旋转角度 (°)</span>
            <input
              type="number"
              step="5"
              value={element.transform.angle ?? 0}
              onChange={(e) =>
                updateElement({
                  transform: { ...element.transform, angle: Number(e.target.value) || 0 },
                })
              }
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>不透明度 (0~1)</span>
            <input
              type="number"
              step="0.05"
              min="0.1"
              max="1"
              value={element.opacity ?? 1}
              onChange={(e) => updateElement({ opacity: Math.min(1, Math.max(0.1, Number(e.target.value) || 1)) })}
            />
          </label>
        </div>
        <label className="univer-pdf-checkbox-row">
          <input
            type="checkbox"
            checked={Boolean(element.locked)}
            onChange={(e) => updateElement({ locked: e.target.checked })}
          />
          <span>锁定位置与尺寸</span>
        </label>
        {features.layers && (currentSnapshot.layers ?? []).length > 0 && (
          <label className="univer-pdf-form-row" style={{ marginTop: 4 }}>
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
              <UiLayersIcon style={{ color: '#4E5565' }} />
              <span>所属图层</span>
            </span>
            <select
              value={element.layerId || ''}
              onChange={(e) =>
                commandService.syncExecuteCommand(AssignPdfElementLayerCommand.id, {
                  unitId: unit.getUnitId(),
                  pageId: activePageId,
                  elementIds: [element.id],
                  layerId: e.target.value || undefined,
                })
              }
            >
              <option value="">-- 默认主层 --</option>
              {(currentSnapshot.layers ?? []).map((layer) => (
                <option key={layer.id} value={layer.id}>
                  {layer.name}
                </option>
              ))}
            </select>
          </label>
        )}
        <label className="univer-pdf-form-row" style={{ marginTop: 4 }}>
          <span>无障碍 Alt-Text</span>
          <input
            type="text"
            placeholder="PDF/UA 屏幕阅读器替代说明..."
            value={element.altText || ''}
            onChange={(e) => updateElement({ altText: e.target.value || undefined })}
          />
        </label>
      </div>

      {/* Form Field Validation & Calculation Inspector */}
      {features.form &&
        (element.type === PdfElementType.TEXT ||
          element.type === PdfElementType.CHECKBOX ||
          element.type === PdfElementType.CIRCLE_MARK ||
          element.type === PdfElementType.DATE_TIME ||
          element.type === PdfElementType.RADIO_GROUP ||
          element.type === PdfElementType.SELECT ||
          element.type === PdfElementType.SIGNATURE) && (
          <div className="univer-pdf-inspector-section">
            <div className="univer-pdf-inspector-heading">表单键名、校验与公式计算</div>
            <label className="univer-pdf-form-row">
              <span>表单域名称</span>
              <input
                type="text"
                placeholder="如 qty, price, total"
                value={element.formFieldName || element.fieldKey || ''}
                onChange={(e) =>
                  updateElement({
                    formFieldName: e.target.value || undefined,
                    fieldKey: e.target.value || undefined,
                  })
                }
              />
            </label>
            <label className="univer-pdf-checkbox-row">
              <input
                type="checkbox"
                checked={Boolean(element.required)}
                onChange={(e) => updateElement({ required: e.target.checked })}
              />
              <span>必填表单域 (required)</span>
            </label>
            {element.type === PdfElementType.TEXT && (
              <div className="univer-pdf-grid-2">
                <label className="univer-pdf-form-col">
                  <span>正则校验 (Regex)</span>
                  <input
                    type="text"
                    placeholder="如 ^\d+$"
                    value={element.validationPattern || ''}
                    onChange={(e) => updateElement({ validationPattern: e.target.value || undefined })}
                  />
                </label>
                <label className="univer-pdf-form-col">
                  <span>计算公式 (calc)</span>
                  <input
                    type="text"
                    placeholder="=qty * price"
                    value={element.calcExpression || ''}
                    onChange={(e) => updateElement({ calcExpression: e.target.value || undefined })}
                  />
                </label>
              </div>
            )}
          </div>
        )}

      {/* Hyperlink Action (`linkUrl` / `linkDest` / `linkPageIndex`) */}
      {features.links && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading" style={{ justifyContent: 'flex-start', gap: 5 }}>
            <UiLinkIcon style={{ color: '#4E5565' }} />
            <span>超链接与跳转动作 (/Subtype /Link)</span>
          </div>
          <label className="univer-pdf-form-row">
            <span>外部链接或锚点</span>
            <input
              type="text"
              placeholder="https://... 或 #元素名称"
              value={element.linkUrl || ''}
              onChange={(e) => updateElement({ linkUrl: e.target.value || undefined })}
            />
          </label>
          <label className="univer-pdf-form-row">
            <span>目标元素锚点</span>
            <input
              type="text"
              placeholder="#targetElementName"
              value={element.linkDest || ''}
              onChange={(e) => updateElement({ linkDest: e.target.value || undefined })}
            />
          </label>
          <label className="univer-pdf-form-row">
            <span>文档内跳页</span>
            <select
              value={typeof element.linkPageIndex === 'number' ? String(element.linkPageIndex) : ''}
              onChange={(e) =>
                updateElement({
                  linkPageIndex: e.target.value === '' ? undefined : Math.max(0, Number(e.target.value) || 0),
                })
              }
            >
              <option value="">-- 无内部跳页 --</option>
              {currentSnapshot.document.pageOrder.map((pid, idx) => (
                <option key={pid} value={String(idx)}>
                  跳转至第 {idx + 1} 页 ({currentSnapshot.document.pages[pid]?.title || `Page ${idx + 1}`})
                </option>
              ))}
            </select>
          </label>
        </div>
      )}

      {/* Review Annotation Thread & Status Inspector */}
      {isPdfElementTypeAllowed(PdfElementType.ANNOTATION, features) && element.type === PdfElementType.ANNOTATION && (() => {
        const rawStatus = element.reviewStatus ?? element.status ?? 'open';
        const effectiveReviewStatus: PdfAnnotationReviewStatus =
          rawStatus === 'accepted' ||
          rawStatus === 'rejected' ||
          rawStatus === 'completed' ||
          rawStatus === 'cancelled'
            ? rawStatus
            : rawStatus === 'resolved'
              ? 'completed'
              : 'open';

        const statusMetaMap: Record<
          PdfAnnotationReviewStatus,
          { label: string; color: string; bg: string; border: string }
        > = {
          open: { label: '待处理', color: '#4E5565', bg: '#F9FAFB', border: '#D5D8DF' },
          accepted: { label: '已接受', color: '#16A34A', bg: '#F0FDF4', border: '#BBF7D0' },
          rejected: { label: '已拒绝', color: '#DC2626', bg: '#FEF2F2', border: '#FECACA' },
          completed: { label: '已完成', color: '#2C53F1', bg: '#F3F5FF', border: '#D2DAFA' },
          cancelled: { label: '已取消', color: '#64748B', bg: '#F1F5F9', border: '#CBD5E1' },
        };
        const curBadge = statusMetaMap[effectiveReviewStatus];

        return (
          <div className="univer-pdf-inspector-section" data-testid="pdf-inspector-annotation-thread">
            <div className="univer-pdf-inspector-heading" style={{ justifyContent: 'space-between' }}>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                <UiMessageReplyIcon style={{ color: '#4E5565' }} />
                <span>批注回复线程与审阅状态流转</span>
              </span>
              <span
                data-testid="pdf-annot-review-status-badge"
                style={{
                  fontSize: 10.5,
                  fontWeight: 600,
                  padding: '1px 7px',
                  borderRadius: 999,
                  color: curBadge.color,
                  background: curBadge.bg,
                  border: `1px solid ${curBadge.border}`,
                }}
              >
                {curBadge.label}
              </span>
            </div>

            {/* Quick Review Status Transition Pills */}
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}>
              {(
                ['open', 'accepted', 'rejected', 'completed', 'cancelled'] as readonly PdfAnnotationReviewStatus[]
              ).map((st) => {
                const m = statusMetaMap[st];
                const isCur = effectiveReviewStatus === st;
                return (
                  <button
                    key={st}
                    type="button"
                    data-testid={`pdf-annot-status-btn-${st}`}
                    onClick={() =>
                      commandService.syncExecuteCommand(SetPdfAnnotationReviewStatusCommand.id, {
                        unitId: unit.getUnitId(),
                        pageId: activePageId,
                        elementId: element.id,
                        reviewStatus: st,
                      })
                    }
                    style={{
                      padding: '2px 7px',
                      fontSize: 10.5,
                      fontWeight: isCur ? 600 : 500,
                      borderRadius: 4,
                      border: isCur ? `1.5px solid ${m.color}` : '1px solid #E3E5EA',
                      background: isCur ? m.bg : '#FFFFFF',
                      color: isCur ? m.color : '#4E5565',
                      cursor: 'pointer',
                    }}
                  >
                    {m.label}
                  </button>
                );
              })}
            </div>

            <div className="univer-pdf-grid-2">
              <label className="univer-pdf-form-col">
                <span>批注类型</span>
                <select
                  value={element.annotationType}
                  onChange={(e) => updateElement({ annotationType: e.target.value as PdfAnnotationType } as any)}
                >
                  <option value="highlight">荧光高亮 (Highlight)</option>
                  <option value="underline">下划线 (Underline)</option>
                  <option value="strikeout">删除线 (Strikeout)</option>
                  <option value="squiggly">波浪线 (Squiggly)</option>
                  <option value="stickyNote">审阅便签 (Sticky Note)</option>
                </select>
              </label>
              <label className="univer-pdf-form-col">
                <span>审阅状态</span>
                <select
                  data-testid="pdf-annot-review-status-select"
                  value={effectiveReviewStatus}
                  onChange={(e) =>
                    commandService.syncExecuteCommand(SetPdfAnnotationReviewStatusCommand.id, {
                      unitId: unit.getUnitId(),
                      pageId: activePageId,
                      elementId: element.id,
                      reviewStatus: e.target.value as PdfAnnotationReviewStatus,
                    })
                  }
                >
                  <option value="open">待处理 (open)</option>
                  <option value="accepted">已接受 (accepted)</option>
                  <option value="rejected">已拒绝 (rejected)</option>
                  <option value="completed">已完成 (completed)</option>
                  <option value="cancelled">已取消 (cancelled)</option>
                </select>
              </label>
              <label className="univer-pdf-form-col">
                <span>审阅人</span>
                <input
                  type="text"
                  value={element.author ?? 'Reviewer'}
                  onChange={(e) => updateElement({ author: e.target.value } as any)}
                />
              </label>
              <label className="univer-pdf-form-col">
                <span>标记颜色</span>
                <input
                  type="color"
                  value={element.color || '#2C53F1'}
                  onChange={(e) => updateElement({ color: e.target.value } as any)}
                />
              </label>
            </div>
            <label className="univer-pdf-form-col">
              <span>批注正文</span>
              <textarea
                rows={2}
                value={element.comment ?? ''}
                placeholder="输入审阅意见..."
                onChange={(e) => updateElement({ comment: e.target.value } as any)}
              />
            </label>
            <div data-testid="pdf-annot-reply-list" style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
              <span style={{ fontSize: 11, fontWeight: 600, color: '#31363F' }}>
                回复串 ({(element.replies ?? []).length})
              </span>
              {(element.replies ?? []).map((rep: IPdfAnnotationReply) => (
                <div
                  key={rep.id}
                  data-testid={`pdf-annot-reply-item-${rep.id}`}
                  style={{
                    padding: '5px 7px',
                    background: '#F9FAFB',
                    border: '1px solid #E3E5EA',
                    borderRadius: 4,
                    fontSize: 11,
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'flex-start',
                    gap: 6,
                  }}
                >
                  <div>
                    <div>
                      <strong style={{ color: '#1B1C1F' }}>{rep.author}: </strong>
                      <span style={{ color: '#31363F' }}>{rep.content}</span>
                    </div>
                    {rep.createdAt && (
                      <div style={{ fontSize: 9.5, color: '#7D8698', marginTop: 1 }}>
                        {rep.createdAt.slice(0, 16).replace('T', ' ')}
                      </div>
                    )}
                  </div>
                  <button
                    type="button"
                    data-testid={`pdf-annot-delete-reply-${rep.id}`}
                    className="univer-pdf-mini-btn is-danger"
                    onClick={() =>
                      commandService.syncExecuteCommand(DeletePdfAnnotationReplyCommand.id, {
                        unitId: unit.getUnitId(),
                        pageId: activePageId,
                        elementId: element.id,
                        replyId: rep.id,
                      })
                    }
                  >
                    ×
                  </button>
                </div>
              ))}
              <div style={{ display: 'flex', gap: 4 }}>
                <input
                  type="text"
                  placeholder="回复人"
                  value={replyAuthorInput}
                  onChange={(e) => setReplyAuthorInput(e.target.value)}
                  style={{ width: 68, fontSize: 11, padding: '3px 5px', border: '1px solid #E3E5EA', borderRadius: 4 }}
                />
                <input
                  type="text"
                  data-testid="pdf-annot-reply-input"
                  placeholder="输入批注回复内容..."
                  value={replyContentInput}
                  onChange={(e) => setReplyContentInput(e.target.value)}
                  style={{ flex: 1, fontSize: 11, padding: '3px 5px', border: '1px solid #E3E5EA', borderRadius: 4 }}
                />
                <button
                  type="button"
                  data-testid="pdf-annot-add-reply-btn"
                  className="univer-pdf-mini-btn is-soft-primary"
                  disabled={!replyContentInput.trim()}
                  onClick={() => {
                    commandService.syncExecuteCommand(AddPdfAnnotationReplyCommand.id, {
                      unitId: unit.getUnitId(),
                      pageId: activePageId,
                      elementId: element.id,
                      reply: {
                        author: replyAuthorInput.trim() || 'Reviewer',
                        content: replyContentInput.trim(),
                        createdAt: new Date().toISOString(),
                      },
                    });
                    setReplyContentInput('');
                  }}
                >
                  + 添加回复
                </button>
              </div>
            </div>
          </div>
        );
      })()}

      {/* Redaction Blackout Inspector */}
      {isPdfElementTypeAllowed(PdfElementType.REDACTION, features) && element.type === PdfElementType.REDACTION && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">永久脱敏涂黑 (导出自动剥离底层文本)</div>
          <label className="univer-pdf-form-row">
            <span>遮盖填充色</span>
            <input
              type="color"
              value={element.fillColor || '#000000'}
              onChange={(e) => updateElement({ fillColor: e.target.value } as any)}
            />
          </label>
          <label className="univer-pdf-form-row">
            <span>脱敏覆盖标签</span>
            <input
              type="text"
              placeholder="[CONFIDENTIAL]"
              value={element.overlayLabel ?? '[CONFIDENTIAL]'}
              onChange={(e) => updateElement({ overlayLabel: e.target.value } as any)}
            />
          </label>
        </div>
      )}

      {/* Dataset Field Binding (only shown when datasetBinding feature is enabled) */}
      {features.datasetBinding && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">数据集字段绑定 (bindingField)</div>
          {allDatasetFields.length > 0 && (
            <label className="univer-pdf-form-row">
              <span>快速选择</span>
              <select
                value={element.bindingField || ''}
                onChange={(e) => updateElement({ bindingField: e.target.value || undefined })}
              >
                <option value="">-- 不绑定字段 --</option>
                {allDatasetFields.map((f) => (
                  <option key={f.key} value={f.key}>
                    {f.label} ({f.key})
                  </option>
                ))}
              </select>
            </label>
          )}
          <label className="univer-pdf-form-row">
            <span>字段路径</span>
            <input
              type="text"
              placeholder="例如 order.orderNo 或 items"
              value={element.bindingField || ''}
              onChange={(e) => updateElement({ bindingField: e.target.value || undefined })}
            />
          </label>
        </div>
      )}

      {/* TEXT Inspector */}
      {element.type === PdfElementType.TEXT && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">文本内容与排版</div>
          <label className="univer-pdf-form-col">
            <span>文本内容（支持 {'${field}'} 表达式）</span>
            <textarea
              rows={3}
              value={element.content}
              onChange={(e) => updateElement({ content: e.target.value } as any)}
            />
          </label>
          <label className="univer-pdf-form-row">
            <span>溢出模式 (overflow)</span>
            <select
              value={element.overflow ?? (element.autoFitFontSize ? 'shrink' : 'clip')}
              onChange={(e) => {
                const nextOverflow = e.target.value as PdfTextOverflowMode;
                updateElement({
                  overflow: nextOverflow,
                  autoFitFontSize: nextOverflow === 'shrink',
                } as any);
              }}
            >
              <option value="clip">超出裁切 (clip)</option>
              <option value="shrink">自动缩小字号 (shrink)</option>
              <option value="expand">自动纵向撑高并跨页 (expand)</option>
            </select>
          </label>
          <label className="univer-pdf-checkbox-row">
            <input
              type="checkbox"
              checked={Boolean(element.autoFitFontSize || element.overflow === 'shrink')}
              onChange={(e) =>
                updateElement({
                  autoFitFontSize: e.target.checked,
                  overflow: e.target.checked
                    ? 'shrink'
                    : element.overflow === 'shrink'
                      ? 'clip'
                      : element.overflow,
                } as any)
              }
            />
            <span>溢出自动缩小字号 (Auto-Fit Dynamic Font)</span>
          </label>
          <label className="univer-pdf-checkbox-row">
            <input
              type="checkbox"
              checked={Boolean(element.dynamicFontSize)}
              onChange={(e) =>
                updateElement({
                  dynamicFontSize: e.target.checked
                    ? {
                        min: Math.max(4, Math.min(element.style?.fontSize ?? 12, 8)),
                        max: Math.max(element.style?.fontSize ?? 12, 24),
                        fit: 'vertical',
                      }
                    : undefined,
                } as any)
              }
            />
            <span>双向动态字号 (dynamicFontSize)</span>
          </label>
          {element.dynamicFontSize && (
            <div className="univer-pdf-grid-2">
              <label className="univer-pdf-form-col">
                <span>最小字号 (min)</span>
                <input
                  type="number"
                  min={4}
                  max={96}
                  step={0.5}
                  value={element.dynamicFontSize.min}
                  onChange={(e) =>
                    updateElement({
                      dynamicFontSize: {
                        ...element.dynamicFontSize!,
                        min: Math.max(4, Number(e.target.value) || 6),
                      },
                    } as any)
                  }
                />
              </label>
              <label className="univer-pdf-form-col">
                <span>最大字号 (max)</span>
                <input
                  type="number"
                  min={4}
                  max={144}
                  step={0.5}
                  value={element.dynamicFontSize.max}
                  onChange={(e) =>
                    updateElement({
                      dynamicFontSize: {
                        ...element.dynamicFontSize!,
                        max: Math.max(element.dynamicFontSize!.min, Number(e.target.value) || 24),
                      },
                    } as any)
                  }
                />
              </label>
              <label className="univer-pdf-form-col" style={{ gridColumn: '1 / -1' }}>
                <span>动态适配方向 (fit)</span>
                <select
                  value={element.dynamicFontSize.fit ?? 'vertical'}
                  onChange={(e) =>
                    updateElement({
                      dynamicFontSize: {
                        ...element.dynamicFontSize!,
                        fit: e.target.value as 'vertical' | 'horizontal',
                      },
                    } as any)
                  }
                >
                  <option value="vertical">纵向多行撑满 (vertical)</option>
                  <option value="horizontal">横向单行适配 (horizontal)</option>
                </select>
              </label>
            </div>
          )}
          {(() => {
            const builtinFonts = [
              { value: 'Helvetica', label: 'Helvetica (西文无衬线)' },
              { value: 'Times-Roman', label: 'Times-Roman (西文衬线)' },
              { value: 'Courier', label: 'Courier (等宽字体)' },
              { value: 'PingFang SC, Microsoft YaHei, sans-serif', label: '黑体 / 微软雅黑' },
              { value: 'SimSun, STSong, serif', label: '宋体 / 华文宋体' },
              { value: 'KaiTi, STKaiti, serif', label: '楷体 / 华文楷体' },
            ];
            const customFonts = Object.values(currentSnapshot.resourceBindings ?? {}).filter(
              (b) => b.type === 'font' && b.name
            );
            const currentFont = element.style?.fontFamily || 'Helvetica';
            const knownValues = new Set([
              ...builtinFonts.map((f) => f.value),
              ...customFonts.map((f) => f.name),
            ]);
            return (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                <label className="univer-pdf-form-row">
                  <span>字体 (fontFamily)</span>
                  <select
                    value={currentFont}
                    onChange={(e) =>
                      updateElement({
                        style: { ...element.style, fontFamily: e.target.value },
                      } as any)
                    }
                  >
                    {!knownValues.has(currentFont) && (
                      <option value={currentFont}>{currentFont}</option>
                    )}
                    {builtinFonts.map((f) => (
                      <option key={f.value} value={f.value}>
                        {f.label}
                      </option>
                    ))}
                    {customFonts.map((f) => (
                      <option key={f.id} value={f.name}>
                        {f.name} (内嵌 .ttf)
                      </option>
                    ))}
                  </select>
                </label>
                <button
                  type="button"
                  className="univer-pdf-mini-btn"
                  style={{ width: '100%' }}
                  onClick={() => {
                    const input = document.createElement('input');
                    input.type = 'file';
                    input.accept = '.ttf,font/ttf,application/x-font-ttf';
                    input.onchange = () => {
                      const file = input.files?.[0];
                      if (!file) return;
                      const reader = new FileReader();
                      reader.onload = () => {
                        const dataUri = String(reader.result || '');
                        const fontFamilyName =
                          file.name.replace(/\.(ttf|otf)$/i, '').trim() || `CustomFont-${generateRandomId(4)}`;
                        const resId = `font-${generateRandomId(6)}`;
                        commandService.syncExecuteCommand(UpdatePdfUnitPropsCommand.id, {
                          unitId: unit.getUnitId(),
                          patch: {
                            resourceBindings: {
                              ...(currentSnapshot.resourceBindings ?? {}),
                              [resId]: {
                                id: resId,
                                type: 'font',
                                name: fontFamilyName,
                                mimeType: 'font/ttf',
                                dataUri,
                              },
                            },
                          },
                        });
                        updateElement({
                          style: { ...element.style, fontFamily: fontFamilyName },
                        } as any);
                      };
                      reader.readAsDataURL(file);
                    };
                    input.click();
                  }}
                >
                  上传 .ttf 字体并应用
                </button>
              </div>
            );
          })()}
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>字号 (pt)</span>
              <input
                type="number"
                min={6}
                max={96}
                value={element.style?.fontSize ?? 12}
                onChange={(e) =>
                  updateElement({ style: { ...element.style, fontSize: Number(e.target.value) || 12 } } as any)
                }
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>行高倍数</span>
              <input
                type="number"
                step="0.1"
                min={1}
                max={3}
                value={element.style?.lineHeight ?? 1.4}
                onChange={(e) =>
                  updateElement({ style: { ...element.style, lineHeight: Number(e.target.value) || 1.4 } } as any)
                }
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>字间距 (pt)</span>
              <input
                type="number"
                step="0.25"
                min={-2}
                max={24}
                value={element.style?.characterSpacing ?? 0}
                onChange={(e) =>
                  updateElement({
                    style: {
                      ...element.style,
                      characterSpacing: Number(e.target.value) || 0,
                    },
                  } as any)
                }
              />
            </label>
            {features.textColumns && (
              <>
                <label className="univer-pdf-form-col">
                  <span>多栏排版 (栏数)</span>
                  <select
                    value={element.columns ?? 1}
                    onChange={(e) => updateElement({ columns: Number(e.target.value) || 1 } as any)}
                  >
                    <option value={1}>单栏 (1 列)</option>
                    <option value={2}>双栏流式 (2 列)</option>
                    <option value={3}>三栏流式 (3 列)</option>
                  </select>
                </label>
                <label className="univer-pdf-form-col">
                  <span>栏间距 (pt)</span>
                  <input
                    type="number"
                    min={4}
                    max={48}
                    step={2}
                    value={element.columnGapPt ?? 12}
                    onChange={(e) => updateElement({ columnGapPt: Number(e.target.value) || 12 } as any)}
                  />
                </label>
              </>
            )}
          </div>
          <div className="univer-pdf-btn-row">
            <button
              type="button"
              className={`univer-pdf-mini-btn ${element.style?.fontWeight === 'bold' ? 'is-soft-primary' : ''}`}
              onClick={() =>
                updateElement({
                  style: {
                    ...element.style,
                    fontWeight: element.style?.fontWeight === 'bold' ? 'normal' : 'bold',
                  },
                } as any)
              }
            >
              B 加粗
            </button>
            <button
              type="button"
              className={`univer-pdf-mini-btn ${element.style?.italic ? 'is-soft-primary' : ''}`}
              onClick={() =>
                updateElement({ style: { ...element.style, italic: !element.style?.italic } } as any)
              }
            >
              I 斜体
            </button>
            <button
              type="button"
              className={`univer-pdf-mini-btn ${element.style?.underline ? 'is-soft-primary' : ''}`}
              onClick={() =>
                updateElement({ style: { ...element.style, underline: !element.style?.underline } } as any)
              }
            >
              U 下划线
            </button>
            <button
              type="button"
              className={`univer-pdf-mini-btn ${element.style?.strikethrough ? 'is-soft-primary' : ''}`}
              onClick={() =>
                updateElement({ style: { ...element.style, strikethrough: !element.style?.strikethrough } } as any)
              }
            >
              S 删除线
            </button>
          </div>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>水平对齐</span>
              <select
                value={element.style?.textAlign ?? 'left'}
                onChange={(e) =>
                  updateElement({ style: { ...element.style, textAlign: e.target.value as any } } as any)
                }
              >
                <option value="left">左对齐</option>
                <option value="center">居中</option>
                <option value="right">右对齐</option>
                <option value="justify">两端对齐 (justify)</option>
              </select>
            </label>
            <label className="univer-pdf-form-col">
              <span>垂直对齐</span>
              <select
                value={element.style?.verticalAlign ?? 'middle'}
                onChange={(e) =>
                  updateElement({ style: { ...element.style, verticalAlign: e.target.value as any } } as any)
                }
              >
                <option value="top">顶部</option>
                <option value="middle">居中</option>
                <option value="bottom">底部</option>
              </select>
            </label>
            <label className="univer-pdf-form-col">
              <span>文字颜色</span>
              <input
                type="color"
                value={element.style?.color || '#1B1C1F'}
                onChange={(e) => updateElement({ style: { ...element.style, color: e.target.value } } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>背景填充</span>
              <div style={{ display: 'flex', gap: 4 }}>
                <input
                  type="color"
                  value={element.style?.backgroundColor || '#FFFFFF'}
                  onChange={(e) =>
                    updateElement({ style: { ...element.style, backgroundColor: e.target.value } } as any)
                  }
                />
                <button
                  type="button"
                  className="univer-pdf-mini-btn"
                  onClick={() => updateElement({ style: { ...element.style, backgroundColor: undefined } } as any)}
                >
                  透明
                </button>
              </div>
            </label>
          </div>
        </div>
      )}

      {/* LIST Inspector */}
      {element.type === PdfElementType.LIST && (() => {
        const rawPreset = element.listPreset ?? element.presetId;
        const activePreset = resolveCanonicalPdfListPresetId(rawPreset, element.listType);
        const isOrderedActive =
          element.listType === 'ordered' || isPdfListPresetOrdered(rawPreset ?? activePreset);
        const isChecklistActive =
          element.listType === 'check' || activePreset === PdfListPresetId.CHECKLIST;
        const bulletPresets = PDF_LIST_PRESET_SPECS.filter((s) => s.category === 'bullet');
        const orderedPresets = PDF_LIST_PRESET_SPECS.filter((s) => s.category === 'ordered');
        const currentLevels = element.items.map((_, i) =>
          Math.max(0, Math.min(4, Math.floor(element.itemLevels?.[i] ?? 0)))
        );
        const currentChecked = element.items.map((_, i) =>
          element.itemChecked?.[i] !== undefined ? Boolean(element.itemChecked[i]) : true
        );
        const defaultIndentLevel = currentLevels[0] ?? 0;
        const formattedPreviewRows = formatPdfListItemRows(element);

        const setAllIndentLevels = (nextLvl: number) => {
          const clamped = Math.max(0, Math.min(4, Math.floor(nextLvl)));
          updateElement({
            itemLevels: element.items.map(() => clamped),
          } as any);
        };

        const shiftAllIndentLevels = (delta: number) => {
          updateElement({
            itemLevels: currentLevels.map((lv) => Math.max(0, Math.min(4, lv + delta))),
          } as any);
        };

        const setSingleItemIndent = (itemIdx: number, nextLvl: number) => {
          const next = [...currentLevels];
          next[itemIdx] = Math.max(0, Math.min(4, Math.floor(nextLvl)));
          updateElement({ itemLevels: next } as any);
        };

        return (
          <div className="univer-pdf-inspector-section" data-testid="pdf-list-inspector-section">
            <div className="univer-pdf-inspector-heading">项目列表配置</div>
            <label className="univer-pdf-form-row">
              <span>列表样式</span>
              <select
                data-testid="pdf-list-style-select"
                value={isChecklistActive ? 'check' : isOrderedActive ? 'ordered' : 'bullet'}
                onChange={(e) => {
                  const nextType = e.target.value as 'bullet' | 'ordered' | 'check';
                  const syncedPreset: PdfListPresetId =
                    nextType === 'ordered'
                      ? isPdfListPresetOrdered(activePreset)
                        ? activePreset
                        : PdfListPresetId.numberedDecimal
                      : nextType === 'check'
                        ? PdfListPresetId.CHECKLIST
                        : !isPdfListPresetOrdered(activePreset) &&
                            activePreset !== PdfListPresetId.CHECKLIST
                          ? activePreset
                          : PdfListPresetId.bulletDisc;
                  updateElement({
                    listType: nextType,
                    listPreset: syncedPreset,
                    presetId: syncedPreset,
                  } as any);
                }}
              >
                <option value="bullet">圆点/符号无序列表 (bullet)</option>
                <option value="ordered">1. 数字/字母有序列表 (ordered)</option>
                <option value="check">勾选清单列表 (checklist)</option>
              </select>
            </label>

            <label className="univer-pdf-form-col">
              <span>列表编号/符号样式</span>
              <select
                data-testid="pdf-list-preset-select"
                value={activePreset}
                onChange={(e) => {
                  const nextPreset = e.target.value as PdfListPresetId;
                  const nextType: 'bullet' | 'ordered' | 'check' = isPdfListPresetOrdered(nextPreset)
                    ? 'ordered'
                    : nextPreset === PdfListPresetId.CHECKLIST
                      ? 'check'
                      : 'bullet';
                  updateElement({
                    listType: nextType,
                    listPreset: nextPreset,
                    presetId: nextPreset,
                  } as any);
                }}
              >
                <optgroup label="无序符号样式 (6 种)">
                  {bulletPresets.map((spec) => (
                    <option key={spec.id} value={spec.id}>
                      {spec.labelZh}
                    </option>
                  ))}
                </optgroup>
                <optgroup label="有序编号样式 (6 种)">
                  {orderedPresets.map((spec) => (
                    <option key={spec.id} value={spec.id}>
                      {spec.labelZh}
                    </option>
                  ))}
                </optgroup>
                <optgroup label="任务清单">
                  <option value={PdfListPresetId.CHECKLIST}>[x] 任务勾选清单 (checklist)</option>
                </optgroup>
              </select>
            </label>

            <div className="univer-pdf-grid-2">
              <label className="univer-pdf-form-col">
                <span>起始编号</span>
                <input
                  data-testid="pdf-list-start-number-input"
                  type="number"
                  min={1}
                  max={999}
                  disabled={!isOrderedActive}
                  value={Math.max(1, Math.min(999, Math.floor(element.startNumber ?? 1)))}
                  onChange={(e) => {
                    const nextStart = Math.max(
                      1,
                      Math.min(999, Math.floor(Number(e.target.value) || 1))
                    );
                    updateElement({ startNumber: nextStart } as any);
                  }}
                />
              </label>
              <div className="univer-pdf-form-col">
                <span>缩进层级 (0-4)</span>
                <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
                  <select
                    data-testid="pdf-list-default-indent-select"
                    value={defaultIndentLevel}
                    onChange={(e) => setAllIndentLevels(Number(e.target.value) || 0)}
                    style={{ flex: 1 }}
                  >
                    {[0, 1, 2, 3, 4].map((lv) => (
                      <option key={lv} value={lv}>
                        层级 {lv}
                      </option>
                    ))}
                  </select>
                  <button
                    type="button"
                    data-testid="pdf-list-batch-outdent-btn"
                    className="univer-pdf-mini-btn"
                    title="全部减少缩进"
                    onClick={() => shiftAllIndentLevels(-1)}
                  >
                    {'<'}
                  </button>
                  <button
                    type="button"
                    data-testid="pdf-list-batch-indent-btn"
                    className="univer-pdf-mini-btn"
                    title="全部增加缩进"
                    onClick={() => shiftAllIndentLevels(1)}
                  >
                    {'>'}
                  </button>
                </div>
              </div>
            </div>

            {element.items.length > 0 && (
              <div
                data-testid="pdf-list-item-indent-controls"
                style={{
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 4,
                  padding: '5px 6px',
                  background: '#F9FAFB',
                  border: '1px solid #E3E5EA',
                  borderRadius: 5,
                  maxHeight: 150,
                  overflowY: 'auto',
                }}
              >
                {element.items.map((it, idx) => {
                  const rowInfo = formattedPreviewRows[idx];
                  const lvl = currentLevels[idx] ?? 0;
                  return (
                    <div
                      key={idx}
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        gap: 4,
                        fontSize: 11,
                      }}
                    >
                      <div
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          gap: 4,
                          minWidth: 0,
                          flex: 1,
                          paddingLeft: lvl * 8,
                        }}
                      >
                        {isChecklistActive && (
                          <input
                            type="checkbox"
                            data-testid={`pdf-list-item-check-${idx}`}
                            checked={currentChecked[idx] !== false}
                            onChange={(e) => {
                              const nextCk = [...currentChecked];
                              nextCk[idx] = e.target.checked;
                              updateElement({ itemChecked: nextCk } as any);
                            }}
                          />
                        )}
                        <span style={{ fontWeight: 600, color: '#2C53F1', flexShrink: 0 }}>
                          {rowInfo?.marker ?? '\u2022'}
                        </span>
                        <span
                          style={{
                            overflow: 'hidden',
                            textOverflow: 'ellipsis',
                            whiteSpace: 'nowrap',
                            color: '#31363F',
                          }}
                        >
                          {it || `项目 ${idx + 1}`}
                        </span>
                      </div>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 3, flexShrink: 0 }}>
                        <span
                          data-testid={`pdf-list-item-level-${idx}`}
                          style={{ fontSize: 10, color: '#64748B', minWidth: 18, textAlign: 'center' }}
                        >
                          L{lvl}
                        </span>
                        <button
                          type="button"
                          data-testid={`pdf-list-item-outdent-${idx}`}
                          className="univer-pdf-mini-btn"
                          style={{ padding: '1px 5px', fontSize: 10.5 }}
                          disabled={lvl <= 0}
                          onClick={() => setSingleItemIndent(idx, lvl - 1)}
                        >
                          -
                        </button>
                        <button
                          type="button"
                          data-testid={`pdf-list-item-indent-${idx}`}
                          className="univer-pdf-mini-btn"
                          style={{ padding: '1px 5px', fontSize: 10.5 }}
                          disabled={lvl >= 4}
                          onClick={() => setSingleItemIndent(idx, lvl + 1)}
                        >
                          +
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}

            <label className="univer-pdf-form-col">
              <span>列表项（每行一条）</span>
              <textarea
                rows={4}
                value={element.items.join('\n')}
                onChange={(e) => {
                  const nextItems = e.target.value.split('\n');
                  const nextLevels = nextItems.map((_, i) => currentLevels[i] ?? 0);
                  const nextChecked = isChecklistActive
                    ? nextItems.map((_, i) => currentChecked[i] ?? true)
                    : element.itemChecked;
                  updateElement({
                    items: nextItems,
                    itemLevels: nextLevels,
                    ...(nextChecked ? { itemChecked: nextChecked } : {}),
                  } as any);
                }}
              />
            </label>
          </div>
        );
      })()}

      {/* STAMP Inspector */}
      {element.type === PdfElementType.STAMP && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">电子签章与标准审阅章配置</div>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(4, 1fr)', gap: 4 }}>
            {PDF_STANDARD_STAMP_PRESETS.map((preset) => (
              <button
                key={preset.id}
                type="button"
                className="univer-pdf-mini-btn"
                style={{ fontSize: 10, padding: '3px 2px', color: preset.color, borderColor: element.preset === preset.id ? preset.color : undefined }}
                onClick={() => {
                  const nextShape = preset.shape;
                  const nextSvg = buildPdfApprovalStampSvg({
                    preset: preset.id,
                    title: preset.title,
                    subtitle: preset.subtitle,
                    signer: element.signer,
                    dateText: element.dateText,
                    color: preset.color,
                    shape: nextShape,
                  });
                  updateElement({
                    preset: preset.id,
                    stampShape: nextShape,
                    primaryText: preset.title,
                    secondaryText: preset.subtitle,
                    color: preset.color,
                    svgContent: nextSvg,
                  } as any);
                }}
              >
                {preset.title}
              </button>
            ))}
          </div>
          <label className="univer-pdf-form-row">
            <span>印章外框</span>
            <select
              value={element.stampShape || 'oval'}
              onChange={(e) => {
                const nextShape = e.target.value as 'oval' | 'circle' | 'rect' | 'pill';
                const rebuildSvg =
                  element.svgContent && nextShape !== 'oval'
                    ? buildPdfApprovalStampSvg({
                        preset: element.preset,
                        title: element.primaryText,
                        subtitle: element.secondaryText,
                        signer: element.signer,
                        dateText: element.dateText,
                        color: element.color,
                        shape: nextShape,
                      })
                    : undefined;
                updateElement({
                  stampShape: nextShape,
                  ...(rebuildSvg !== undefined ? { svgContent: rebuildSvg } : {}),
                } as any);
              }}
            >
              <option value="oval">椭圆公章 / 专用章</option>
              <option value="circle">正圆标准公章 (circle)</option>
              <option value="rect">方型财务/审阅章 (rect)</option>
              <option value="pill">胶囊审阅状态章 (pill)</option>
            </select>
          </label>
          <label className="univer-pdf-form-col">
            <span>主章文字</span>
            <input
              type="text"
              value={element.primaryText}
              onChange={(e) => {
                const nextTitle = e.target.value;
                const nextSvg = element.svgContent
                  ? buildPdfApprovalStampSvg({
                      preset: element.preset,
                      title: nextTitle,
                      subtitle: element.secondaryText,
                      signer: element.signer,
                      dateText: element.dateText,
                      color: element.color,
                      shape:
                        element.stampShape === 'circle' || element.stampShape === 'pill'
                          ? element.stampShape
                          : 'rect',
                    })
                  : undefined;
                updateElement({
                  primaryText: nextTitle,
                  ...(nextSvg ? { svgContent: nextSvg } : {}),
                } as any);
              }}
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>副章文字</span>
            <input
              type="text"
              value={element.secondaryText || ''}
              onChange={(e) => {
                const nextSub = e.target.value;
                const nextSvg = element.svgContent
                  ? buildPdfApprovalStampSvg({
                      preset: element.preset,
                      title: element.primaryText,
                      subtitle: nextSub,
                      signer: element.signer,
                      dateText: element.dateText,
                      color: element.color,
                      shape:
                        element.stampShape === 'circle' || element.stampShape === 'pill'
                          ? element.stampShape
                          : 'rect',
                    })
                  : undefined;
                updateElement({
                  secondaryText: nextSub,
                  ...(nextSvg ? { svgContent: nextSvg } : {}),
                } as any);
              }}
            />
          </label>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>签署人</span>
              <input
                type="text"
                placeholder="如：张工"
                value={element.signer || ''}
                onChange={(e) => {
                  const nextSigner = e.target.value;
                  const nextSvg = element.svgContent
                    ? buildPdfApprovalStampSvg({
                        preset: element.preset,
                        title: element.primaryText,
                        subtitle: element.secondaryText,
                        signer: nextSigner,
                        dateText: element.dateText,
                        color: element.color,
                        shape:
                          element.stampShape === 'circle' || element.stampShape === 'pill'
                            ? element.stampShape
                            : 'rect',
                      })
                    : undefined;
                  updateElement({
                    signer: nextSigner || undefined,
                    ...(nextSvg ? { svgContent: nextSvg } : {}),
                  } as any);
                }}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>日期</span>
              <input
                type="text"
                placeholder="YYYY-MM-DD"
                value={element.dateText || ''}
                onChange={(e) => {
                  const nextDate = e.target.value;
                  const nextSvg = element.svgContent
                    ? buildPdfApprovalStampSvg({
                        preset: element.preset,
                        title: element.primaryText,
                        subtitle: element.secondaryText,
                        signer: element.signer,
                        dateText: nextDate,
                        color: element.color,
                        shape:
                          element.stampShape === 'circle' || element.stampShape === 'pill'
                            ? element.stampShape
                            : 'rect',
                      })
                    : undefined;
                  updateElement({
                    dateText: nextDate || undefined,
                    ...(nextSvg ? { svgContent: nextSvg } : {}),
                  } as any);
                }}
              />
            </label>
          </div>
          <label className="univer-pdf-form-row">
            <span>印泥颜色</span>
            <input
              type="color"
              value={element.color || '#dc2626'}
              onChange={(e) => {
                const nextColor = e.target.value;
                const nextSvg = element.svgContent
                  ? buildPdfApprovalStampSvg({
                      preset: element.preset,
                      title: element.primaryText,
                      subtitle: element.secondaryText,
                      signer: element.signer,
                      dateText: element.dateText,
                      color: nextColor,
                      shape:
                        element.stampShape === 'circle' || element.stampShape === 'pill'
                          ? element.stampShape
                          : 'rect',
                    })
                  : undefined;
                updateElement({
                  color: nextColor,
                  ...(nextSvg ? { svgContent: nextSvg } : {}),
                } as any);
              }}
            />
          </label>
        </div>
      )}

      {/* INK Inspector */}
      {features.ink && element.type === PdfElementType.INK && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">手写签批笔迹</div>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>笔迹颜色</span>
              <input
                type="color"
                value={element.strokeColor || '#ef4444'}
                onChange={(e) => updateElement({ strokeColor: e.target.value } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>笔迹粗细 (pt)</span>
              <input
                type="number"
                step="0.5"
                min="1"
                max="12"
                value={element.strokeWidth ?? 2.2}
                onChange={(e) => updateElement({ strokeWidth: Number(e.target.value) || 2 } as any)}
              />
            </label>
          </div>
        </div>
      )}

      {/* IMAGE Inspector */}
      {element.type === PdfElementType.IMAGE && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">图片资源设置</div>
          <button
            type="button"
            className="univer-pdf-mini-btn is-soft-primary"
            style={{ width: '100%' }}
            onClick={() => {
              const input = document.createElement('input');
              input.type = 'file';
              input.accept = 'image/png,image/jpeg,image/webp';
              input.onchange = () => {
                const file = input.files?.[0];
                if (!file) return;
                const reader = new FileReader();
                reader.onload = () => {
                  updateElement({ src: String(reader.result || '') } as any);
                };
                reader.readAsDataURL(file);
              };
              input.click();
            }}
          >
            上传本地图片 (PNG / JPG)
          </button>
          <label className="univer-pdf-form-col">
            <span>图片 URL / DataURI</span>
            <input
              type="text"
              placeholder="https://... 或 data:image/png;base64,..."
              value={element.src || ''}
              onChange={(e) => updateElement({ src: e.target.value } as any)}
            />
          </label>
          <label className="univer-pdf-form-row">
            <span>缩放模式</span>
            <select
              value={element.fit || 'contain'}
              onChange={(e) => updateElement({ fit: e.target.value as any } as any)}
            >
              <option value="contain">等比完整显示 (contain)</option>
              <option value="cover">裁切铺满 (cover)</option>
              <option value="fill">拉伸填充 (fill)</option>
            </select>
          </label>
          {(() => {
            const crop = normalizeImageCrop(element.crop);
            const setCropEdge = (edge: 'left' | 'top' | 'right' | 'bottom', pct: number) => {
              const nextRatio = Math.max(0, Math.min(0.9, (Number(pct) || 0) / 100));
              updateElement({
                crop: normalizeImageCrop({ ...crop, [edge]: nextRatio }),
              } as any);
            };
            return (
              <div style={{ marginTop: 4, display: 'flex', flexDirection: 'column', gap: 5 }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span style={{ fontSize: 11, fontWeight: 600, color: '#31363F', display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                    <UiCropIcon style={{ color: '#4E5565' }} />
                    <span>左/上/右/下裁剪 %</span>
                  </span>
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ padding: '1px 6px', fontSize: 10 }}
                    onClick={() => updateElement({ crop: undefined } as any)}
                  >
                    重置裁剪
                  </button>
                </div>
                <div className="univer-pdf-grid-2">
                  <label className="univer-pdf-form-col">
                    <span>左裁剪 (%)</span>
                    <input
                      type="number"
                      min={0}
                      max={90}
                      step={5}
                      value={Math.round(crop.left * 100)}
                      onChange={(e) => setCropEdge('left', Number(e.target.value))}
                    />
                  </label>
                  <label className="univer-pdf-form-col">
                    <span>上裁剪 (%)</span>
                    <input
                      type="number"
                      min={0}
                      max={90}
                      step={5}
                      value={Math.round(crop.top * 100)}
                      onChange={(e) => setCropEdge('top', Number(e.target.value))}
                    />
                  </label>
                  <label className="univer-pdf-form-col">
                    <span>右裁剪 (%)</span>
                    <input
                      type="number"
                      min={0}
                      max={90}
                      step={5}
                      value={Math.round(crop.right * 100)}
                      onChange={(e) => setCropEdge('right', Number(e.target.value))}
                    />
                  </label>
                  <label className="univer-pdf-form-col">
                    <span>下裁剪 (%)</span>
                    <input
                      type="number"
                      min={0}
                      max={90}
                      step={5}
                      value={Math.round(crop.bottom * 100)}
                      onChange={(e) => setCropEdge('bottom', Number(e.target.value))}
                    />
                  </label>
                </div>
              </div>
            );
          })()}
        </div>
      )}

      {/* QRCODE / BARCODE Inspector */}
      {(element.type === PdfElementType.QRCODE || element.type === PdfElementType.BARCODE) && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">码值与外观</div>
          <label className="univer-pdf-form-col">
            <span>码值内容 / 表达式</span>
            <input
              type="text"
              value={element.content}
              onChange={(e) => updateElement({ content: e.target.value } as any)}
            />
          </label>
          {element.type === PdfElementType.BARCODE && (
            <>
              <label className="univer-pdf-form-row">
                <span>条码制式</span>
                <select
                  value={element.barcodeFormat || 'CODE128'}
                  onChange={(e) => updateElement({ barcodeFormat: e.target.value as any } as any)}
                >
                  <option value="CODE128">CODE128 (通用物流/单号)</option>
                  <option value="GS1_128">GS1-128 (供应链 AI 追溯码)</option>
                  <option value="nw7">NW7 / Codabar (医疗检验/宅配传票)</option>
                  <option value="japanpost">JapanPost (日本邮政 4-State 客户条码)</option>
                  <option value="DATAMATRIX">DataMatrix (ECC200 高密工业二维码)</option>
                  <option value="gs1datamatrix">GS1 DataMatrix (FNC1 医疗器械追溯)</option>
                  <option value="PDF417">PDF417 (堆叠式二维条码/单证)</option>
                  <option value="qrcode">QR Code (等比居中二维码)</option>
                  <option value="EAN13">EAN13 (13位商品码)</option>
                  <option value="EAN8">EAN8 (8位短商品码)</option>
                  <option value="UPC">UPC-A (北美零售码)</option>
                  <option value="upce">UPC-E (零压缩零售短码)</option>
                  <option value="CODE39">CODE39 (工业资产码)</option>
                  <option value="ITF14">ITF14 (外箱储运码)</option>
                </select>
              </label>
              <label className="univer-pdf-checkbox-row">
                <input
                  type="checkbox"
                  checked={element.displayValue ?? true}
                  onChange={(e) => updateElement({ displayValue: e.target.checked } as any)}
                />
                <span>底部显示可读字符</span>
              </label>
            </>
          )}
          <div className="univer-pdf-grid-2">
            {element.type === PdfElementType.BARCODE ? (
              <>
                <label className="univer-pdf-form-col">
                  <span>条码颜色 (barColor)</span>
                  <input
                    type="color"
                    value={element.barColor || element.foregroundColor || '#1B1C1F'}
                    onChange={(e) =>
                      updateElement({
                        barColor: e.target.value,
                        foregroundColor: e.target.value,
                      } as any)
                    }
                  />
                </label>
                <label className="univer-pdf-form-col">
                  <span>字符颜色 (textColor)</span>
                  <input
                    type="color"
                    value={element.textColor || element.foregroundColor || '#1B1C1F'}
                    onChange={(e) => updateElement({ textColor: e.target.value } as any)}
                  />
                </label>
              </>
            ) : (
              <label className="univer-pdf-form-col">
                <span>前景色</span>
                <input
                  type="color"
                  value={element.foregroundColor || '#1B1C1F'}
                  onChange={(e) => updateElement({ foregroundColor: e.target.value } as any)}
                />
              </label>
            )}
            <label className="univer-pdf-form-col">
              <span>背景色</span>
              <input
                type="color"
                value={element.backgroundColor || '#FFFFFF'}
                onChange={(e) => updateElement({ backgroundColor: e.target.value } as any)}
              />
            </label>
          </div>
        </div>
      )}

      {/* SHAPE / HIGHLIGHT Inspector */}
      {element.type === PdfElementType.SHAPE && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">图形 / 高亮样式</div>
          <label className="univer-pdf-form-row">
            <span>图形类型</span>
            <select
              value={element.shapeType}
              onChange={(e) => updateElement({ shapeType: e.target.value as any } as any)}
            >
              {isPdfShapeTypeAllowed('rect', features) && <option value="rect">矩形 / 边框块</option>}
              {isPdfShapeTypeAllowed('line', features) && <option value="line">分割线 / 批注线</option>}
              {isPdfShapeTypeAllowed('ellipse', features) && <option value="ellipse">椭圆框</option>}
              {isPdfShapeTypeAllowed('highlight', features) && <option value="highlight">荧光高亮块</option>}
            </select>
          </label>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>填充色</span>
              <input
                type="color"
                value={element.fillColor || '#fde047'}
                onChange={(e) => updateElement({ fillColor: e.target.value } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>描边色</span>
              <input
                type="color"
                value={element.strokeColor || '#2C53F1'}
                onChange={(e) => updateElement({ strokeColor: e.target.value } as any)}
              />
            </label>
          </div>
          <label className="univer-pdf-form-row">
            <span>线宽 (pt)</span>
            <input
              type="number"
              min={0}
              max={12}
              step={0.5}
              value={element.strokeWidth ?? 1}
              onChange={(e) => updateElement({ strokeWidth: Number(e.target.value) || 0 } as any)}
            />
          </label>
        </div>
      )}

      {/* ELLIPSE / POLYGON / LINE Vector Shape Inspectors */}
      {(element.type === PdfElementType.ELLIPSE ||
        element.type === PdfElementType.POLYGON ||
        element.type === PdfElementType.LINE) && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">
            {element.type === PdfElementType.ELLIPSE
              ? '椭圆矢量样式'
              : element.type === PdfElementType.POLYGON
                ? '多边形矢量样式'
                : '箭头与矢量线样式'}
          </div>

          {element.type === PdfElementType.POLYGON && (
            <label className="univer-pdf-form-row">
              <span>边数预设 (sides)</span>
              <select
                value={element.sides ?? 6}
                onChange={(e) => {
                  const nextSides = Number(e.target.value) || 6;
                  updateElement({
                    sides: nextSides,
                    points: resolvePolygonNormalizedPoints(undefined, nextSides, element.innerRadiusRatio),
                  } as any);
                }}
              >
                <option value={3}>正三角形 (3 边)</option>
                <option value={4}>菱形 (4 边)</option>
                <option value={5}>正五边形 (5 边)</option>
                <option value={6}>正六边形 (6 边)</option>
                <option value={8}>正八边形 (8 边)</option>
              </select>
            </label>
          )}

          {element.type === PdfElementType.LINE && (
            <div className="univer-pdf-btn-row">
              <label className="univer-pdf-checkbox-row">
                <input
                  type="checkbox"
                  checked={Boolean(element.startArrow)}
                  onChange={(e) => updateElement({ startArrow: e.target.checked } as any)}
                />
                <span>起点箭头</span>
              </label>
              <label className="univer-pdf-checkbox-row">
                <input
                  type="checkbox"
                  checked={Boolean(element.endArrow)}
                  onChange={(e) => updateElement({ endArrow: e.target.checked } as any)}
                />
                <span>终点箭头</span>
              </label>
            </div>
          )}

          <div className="univer-pdf-grid-2">
            {element.type !== PdfElementType.LINE && (
              <label className="univer-pdf-form-col">
                <span>填充色</span>
                <input
                  type="color"
                  value={element.fillColor || '#F3F5FF'}
                  onChange={(e) => updateElement({ fillColor: e.target.value } as any)}
                />
              </label>
            )}
            <label className="univer-pdf-form-col">
              <span>描边色</span>
              <input
                type="color"
                value={element.strokeColor || '#2C53F1'}
                onChange={(e) => updateElement({ strokeColor: e.target.value } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>线宽 (pt)</span>
              <input
                type="number"
                min={0.5}
                max={12}
                step={0.5}
                value={element.strokeWidth ?? 1.5}
                onChange={(e) => updateElement({ strokeWidth: Number(e.target.value) || 1 } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>虚线样式</span>
              <select
                value={element.dashArray?.length ? 'dashed' : 'solid'}
                onChange={(e) =>
                  updateElement({
                    dashArray: e.target.value === 'dashed' ? [4, 2] : undefined,
                  } as any)
                }
              >
                <option value="solid">实线</option>
                <option value="dashed">虚线 [4, 2]</option>
              </select>
            </label>
          </div>
        </div>
      )}

      {/* SVG Vector Inspector */}
      {element.type === PdfElementType.SVG && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">SVG 矢量源码</div>
          <label className="univer-pdf-form-col">
            <span>SVG XML（矢量无损缩放）</span>
            <textarea
              rows={5}
              value={element.svgContent}
              onChange={(e) => updateElement({ svgContent: e.target.value } as any)}
            />
          </label>
        </div>
      )}

      {/* CIRCLE_MARK Oval Marker Inspector */}
      {element.type === PdfElementType.CIRCLE_MARK && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">预印单据圈选标记 (circleMark)</div>
          <label className="univer-pdf-checkbox-row">
            <input
              type="checkbox"
              checked={isCircleMarkChecked(element)}
              onChange={(e) =>
                updateElement({
                  checked: e.target.checked,
                  content: e.target.checked ? 'true' : 'false',
                } as any)
              }
            />
            <span>圈选启用 (勾选导出矢量椭圆，未选套打留白)</span>
          </label>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>椭圆描边色</span>
              <input
                type="color"
                value={element.strokeColor || '#1B1C1F'}
                onChange={(e) => updateElement({ strokeColor: e.target.value } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>线宽 (mm)</span>
              <input
                type="number"
                min={0.2}
                max={4}
                step={0.1}
                value={element.strokeWidthMm ?? 0.6}
                onChange={(e) =>
                  updateElement({
                    strokeWidthMm: Math.max(0.2, Number(e.target.value) || 0.6),
                  } as any)
                }
              />
            </label>
          </div>
        </div>
      )}

      {/* DATE_TIME Formatted Date/Time Inspector */}
      {element.type === PdfElementType.DATE_TIME && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">日期与时间格式配置</div>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>组件子类型</span>
              <select
                value={element.dateKind}
                onChange={(e) => {
                  const nextKind = e.target.value as PdfDateTimeKind;
                  updateElement({
                    dateKind: nextKind,
                    format: getDefaultDateTimeFormat(nextKind),
                  } as any);
                }}
              >
                <option value="date">日期 (date)</option>
                <option value="time">时间 (time)</option>
                <option value="dateTime">日期时间 (dateTime)</option>
              </select>
            </label>
            <label className="univer-pdf-form-col">
              <span>区域语言 (locale)</span>
              <select
                value={element.locale || 'zh-CN'}
                onChange={(e) => updateElement({ locale: e.target.value } as any)}
              >
                <option value="zh-CN">中文 (zh-CN)</option>
                <option value="ja-JP">日本語 (ja-JP)</option>
                <option value="en-US">English (en-US)</option>
              </select>
            </label>
          </div>
          <label className="univer-pdf-form-row">
            <span>格式预设</span>
            <select
              value={
                [
                  'YYYY/MM/DD',
                  'YYYY-MM-DD',
                  'YYYY年MM月DD日',
                  'HH:mm',
                  'HH:mm:ss',
                  'YYYY/MM/DD HH:mm',
                ].includes(element.format)
                  ? element.format
                  : '__custom__'
              }
              onChange={(e) => {
                if (e.target.value !== '__custom__') {
                  updateElement({ format: e.target.value } as any);
                }
              }}
            >
              <option value="YYYY/MM/DD">YYYY/MM/DD</option>
              <option value="YYYY-MM-DD">YYYY-MM-DD</option>
              <option value="YYYY年MM月DD日">YYYY年MM月DD日</option>
              <option value="HH:mm">HH:mm</option>
              <option value="HH:mm:ss">HH:mm:ss</option>
              <option value="YYYY/MM/DD HH:mm">YYYY/MM/DD HH:mm</option>
              <option value="__custom__">自定义格式...</option>
            </select>
          </label>
          <label className="univer-pdf-form-col">
            <span>自定义格式串 (format)</span>
            <input
              type="text"
              placeholder="如 YYYY/MM/DD HH:mm:ss"
              value={element.format}
              onChange={(e) => updateElement({ format: e.target.value } as any)}
            />
          </label>
          <label className="univer-pdf-form-col">
            <span>当前原始值 (ISO / 时间戳 / HH:mm)</span>
            <input
              type="text"
              placeholder="2026-12-01T14:30:00"
              value={element.value || ''}
              onChange={(e) => updateElement({ value: e.target.value } as any)}
            />
          </label>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>字号 (pt)</span>
              <input
                type="number"
                min={6}
                max={72}
                value={element.fontSize ?? element.style?.fontSize ?? 11}
                onChange={(e) => updateElement({ fontSize: Number(e.target.value) || 11 } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>字间距 (pt)</span>
              <input
                type="number"
                step={0.5}
                min={0}
                max={20}
                value={element.characterSpacing ?? 0}
                onChange={(e) => updateElement({ characterSpacing: Number(e.target.value) || 0 } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>对齐方式</span>
              <select
                value={element.align ?? 'left'}
                onChange={(e) => updateElement({ align: e.target.value as any } as any)}
              >
                <option value="left">居左</option>
                <option value="center">居中</option>
                <option value="right">居右</option>
              </select>
            </label>
            <label className="univer-pdf-form-col">
              <span>文字颜色</span>
              <input
                type="color"
                value={element.color || '#1B1C1F'}
                onChange={(e) => updateElement({ color: e.target.value } as any)}
              />
            </label>
          </div>
          <div
            style={{
              fontSize: 10.5,
              color: '#4E5565',
              background: '#F9FAFB',
              padding: '4px 6px',
              borderRadius: 4,
              border: '1px solid #E3E5EA',
            }}
          >
            格式化预览：
            <code>
              {formatPdfDateTimeValue(element.value, element.format, element.dateKind, element.locale) || '—'}
            </code>
          </div>
        </div>
      )}

      {/* SIGNATURE Handwritten / Electronic Signature Inspector */}
      {element.type === PdfElementType.SIGNATURE && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">手写签名域配置 (signature)</div>
          <label className="univer-pdf-form-col">
            <span>提示标签</span>
            <input
              type="text"
              value={element.label ?? 'Authorized Signature'}
              onChange={(e) => updateElement({ label: e.target.value } as any)}
            />
          </label>
          <div className="univer-pdf-grid-2">
            <label className="univer-pdf-form-col">
              <span>签署人姓名</span>
              <input
                type="text"
                placeholder="签署人"
                value={element.signerName ?? ''}
                onChange={(e) => updateElement({ signerName: e.target.value || undefined } as any)}
              />
            </label>
            <label className="univer-pdf-form-col">
              <span>签署时间</span>
              <input
                type="text"
                placeholder="2026-12-01"
                value={element.signedAt ?? ''}
                onChange={(e) => updateElement({ signedAt: e.target.value || undefined } as any)}
              />
            </label>
          </div>
          <div className="univer-pdf-btn-row">
            <button
              type="button"
              className="univer-pdf-mini-btn is-soft-primary"
              style={{ flex: 1 }}
              onClick={() => {
                const input = document.createElement('input');
                input.type = 'file';
                input.accept = 'image/png,image/jpeg';
                input.onchange = () => {
                  const file = input.files?.[0];
                  if (!file) return;
                  const reader = new FileReader();
                  reader.onload = () => {
                    updateElement({ signatureDataUri: String(reader.result || '') } as any);
                  };
                  reader.readAsDataURL(file);
                };
                input.click();
              }}
            >
              上传手写签名图片
            </button>
            {element.signatureDataUri && (
              <button
                type="button"
                className="univer-pdf-mini-btn is-danger"
                onClick={() => updateElement({ signatureDataUri: undefined } as any)}
              >
                清除图片
              </button>
            )}
          </div>
        </div>
      )}

      {/* Interactive Form Widgets Inspector (CHECKBOX / RADIO_GROUP / SELECT) */}
      {features.form &&
        (element.type === PdfElementType.CHECKBOX ||
          element.type === PdfElementType.RADIO_GROUP ||
          element.type === PdfElementType.SELECT) && (
        <div className="univer-pdf-inspector-section">
          <div className="univer-pdf-inspector-heading">交互式表单控件配置</div>
          <label className="univer-pdf-form-row">
            <span>表单键名 (fieldKey)</span>
            <input
              type="text"
              value={element.fieldKey || ''}
              onChange={(e) => updateElement({ fieldKey: e.target.value })}
            />
          </label>
          {element.type === PdfElementType.CHECKBOX ? (
            <>
              <label className="univer-pdf-form-row">
                <span>显示标签</span>
                <input
                  type="text"
                  value={element.label}
                  onChange={(e) => updateElement({ label: e.target.value } as any)}
                />
              </label>
              <label className="univer-pdf-checkbox-row">
                <input
                  type="checkbox"
                  checked={Boolean(element.checked)}
                  onChange={(e) => updateElement({ checked: e.target.checked } as any)}
                />
                <span>默认勾选状态</span>
              </label>
            </>
          ) : (
            <>
              <label className="univer-pdf-form-col">
                <span>候选选项（每行一项）</span>
                <textarea
                  rows={3}
                  value={(element.options ?? []).join('\n')}
                  onChange={(e) =>
                    updateElement({
                      options: e.target.value
                        .split('\n')
                        .map((s) => s.trim())
                        .filter(Boolean),
                    } as any)
                  }
                />
              </label>
              <label className="univer-pdf-form-row">
                <span>当前值</span>
                <input
                  type="text"
                  value={element.value || ''}
                  onChange={(e) => updateElement({ value: e.target.value } as any)}
                />
              </label>
            </>
          )}
        </div>
      )}

      {/* TABLE Inspector */}
      {element.type === PdfElementType.TABLE && (() => {
        const themeGroups = groupPdfTableThemePresets(true);
        const extractedTheme = extractPdfTableThemeFromElement(element);
        const activeThemeId = extractedTheme.themeId ?? '';
        const activeThemeOptions = extractedTheme.themeOptions;
        const resolvedTheme = resolvePdfTableThemeStyle(
          extractedTheme.themeId,
          activeThemeOptions
        );
        const activeFamilyGroup =
          extractedTheme.preset?.group ?? themeGroups[2]?.group ?? 'blue';
        const activeFamily =
          themeGroups.find((g) => g.group === activeFamilyGroup) ?? themeGroups[0];

        const applyThemeChange = (
          nextThemeId: string | null,
          optPatch?: Partial<IPdfTableThemeOptions>
        ) => {
          const nextOpts = optPatch
            ? { ...activeThemeOptions, ...optPatch }
            : undefined;
          updateElement(buildPdfTableThemePatch(element, nextThemeId, nextOpts) as any);
        };

        const themeOptionItems: ReadonlyArray<{
          key: keyof IPdfTableThemeOptions;
          label: string;
        }> = [
          { key: 'firstRow', label: '标题首行' },
          { key: 'lastRow', label: '汇总末行' },
          { key: 'bandedRows', label: '斑马纹行' },
          { key: 'bandedColumns', label: '斑马纹列' },
          { key: 'firstColumn', label: '强调首列' },
          { key: 'lastColumn', label: '强调末列' },
        ];

        return (
          <div className="univer-pdf-inspector-section" data-testid="pdf-table-theme-section">
            <div className="univer-pdf-inspector-heading">表格主题样式 (64+ Univer 预设)</div>

            <label className="univer-pdf-form-col">
              <span>表格主题样式</span>
              <select
                data-testid="pdf-table-theme-select"
                value={activeThemeId}
                onChange={(e) => {
                  const val = e.target.value;
                  applyThemeChange(val ? val : null);
                }}
              >
                <option value="">自定义样式 (Custom)</option>
                {themeGroups.map((fam) => (
                  <optgroup key={fam.group} label={`${fam.labelZh} (${fam.presets.length})`}>
                    {fam.presets.map((preset) => (
                      <option key={preset.id} value={preset.id}>
                        {preset.name} ({preset.id})
                      </option>
                    ))}
                  </optgroup>
                ))}
              </select>
            </label>

            {/* Color Family Quick Swatches + Active Family Variant Preview Chips */}
            <div
              data-testid="pdf-table-theme-swatches"
              style={{ display: 'flex', flexDirection: 'column', gap: 6 }}
            >
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}>
                {themeGroups.map((fam) => {
                  const repPreset =
                    fam.presets.find((p) => p.id.endsWith('HeaderAccent')) ?? fam.presets[0];
                  const isFamActive = fam.group === activeFamily?.group;
                  return (
                    <button
                      key={fam.group}
                      type="button"
                      data-testid={`pdf-table-family-chip-${fam.group}`}
                      title={fam.labelZh}
                      onClick={() => repPreset && applyThemeChange(repPreset.id)}
                      style={{
                        display: 'inline-flex',
                        alignItems: 'center',
                        gap: 4,
                        padding: '2px 6px',
                        fontSize: 10.5,
                        borderRadius: 4,
                        cursor: 'pointer',
                        background: isFamActive ? '#EFF6FF' : '#FFFFFF',
                        border: isFamActive ? '1.5px solid #2563EB' : '1px solid #D5D8DF',
                        color: '#1E293B',
                      }}
                    >
                      <span
                        style={{
                          width: 10,
                          height: 10,
                          borderRadius: 2,
                          background: fam.accentColor,
                          border: '1px solid rgba(15,23,42,0.18)',
                          display: 'inline-block',
                        }}
                      />
                      <span>{fam.labelEn}</span>
                    </button>
                  );
                })}
              </div>

              {activeFamily && (
                <div
                  style={{
                    display: 'grid',
                    gridTemplateColumns: 'repeat(4, 1fr)',
                    gap: 4,
                  }}
                >
                  {activeFamily.presets
                    .filter((p) => p.id.startsWith('univer'))
                    .map((preset) => {
                      const isSelected = preset.id === activeThemeId;
                      const shortVariant = preset.name.replace(/^[A-Za-z]+\s+/, '');
                      return (
                        <button
                          key={preset.id}
                          type="button"
                          data-testid={`pdf-table-theme-chip-${preset.id}`}
                          title={`${preset.name} (${preset.id})`}
                          onClick={() => applyThemeChange(preset.id)}
                          style={{
                            display: 'flex',
                            flexDirection: 'column',
                            gap: 2,
                            padding: 3,
                            borderRadius: 4,
                            cursor: 'pointer',
                            background: isSelected ? '#EFF6FF' : '#FFFFFF',
                            border: isSelected ? '1.5px solid #2563EB' : '1px solid #E3E5EA',
                          }}
                        >
                          <div
                            style={{
                              width: '100%',
                              height: 16,
                              borderRadius: 2,
                              overflow: 'hidden',
                              border: `1px solid ${preset.borderColor}`,
                              display: 'flex',
                              flexDirection: 'column',
                            }}
                          >
                            <div
                              style={{
                                height: 6,
                                background: preset.headerBackgroundColor,
                                borderBottom: `1px solid ${preset.borderColor}`,
                              }}
                            />
                            <div style={{ height: 5, background: '#FFFFFF' }} />
                            <div
                              style={{
                                height: 5,
                                background:
                                  preset.zebraStripeColor ??
                                  preset.firstColumnBackgroundColor ??
                                  '#FFFFFF',
                              }}
                            />
                          </div>
                          <span
                            style={{
                              fontSize: 9.5,
                              color: '#334155',
                              overflow: 'hidden',
                              textOverflow: 'ellipsis',
                              whiteSpace: 'nowrap',
                              width: '100%',
                              textAlign: 'center',
                            }}
                          >
                            {shortVariant}
                          </span>
                        </button>
                      );
                    })}
                </div>
              )}
            </div>

            {/* 6 Table Theme Option Toggles */}
            <div
              data-testid="pdf-table-theme-options"
              style={{
                display: 'grid',
                gridTemplateColumns: '1fr 1fr',
                gap: '4px 8px',
                padding: '6px 8px',
                background: '#F9FAFB',
                border: '1px solid #E3E5EA',
                borderRadius: 5,
              }}
            >
              {themeOptionItems.map((opt) => (
                <label key={opt.key} className="univer-pdf-checkbox-row" style={{ fontSize: 11.5 }}>
                  <input
                    type="checkbox"
                    data-testid={`pdf-table-theme-opt-${opt.key}`}
                    checked={Boolean(activeThemeOptions[opt.key])}
                    onChange={(e) =>
                      applyThemeChange(extractedTheme.themeId, {
                        [opt.key]: e.target.checked,
                      })
                    }
                  />
                  <span>{opt.label}</span>
                </label>
              ))}
            </div>

            <div className="univer-pdf-inspector-heading" style={{ marginTop: 4 }}>
              票据明细汇总与斑马纹
            </div>
            <label className="univer-pdf-checkbox-row">
              <input
                type="checkbox"
                checked={element.showHead !== false}
                onChange={(e) => updateElement({ showHead: e.target.checked } as any)}
              />
              <span>显示表头行 (showHead)</span>
            </label>
            <label className="univer-pdf-form-row">
              <span>边框线型</span>
              <select
                value={element.borderStyle ?? 'solid'}
                onChange={(e) =>
                  updateElement({
                    borderStyle: e.target.value as 'solid' | 'dashed' | 'dotted',
                  } as any)
                }
              >
                <option value="solid">实线边框 (solid)</option>
                <option value="dashed">虚线边框 (dashed)</option>
                <option value="dotted">点线边框 (dotted)</option>
              </select>
            </label>
            {features.tableTotals && (
              <>
                <label className="univer-pdf-checkbox-row">
                  <input
                    type="checkbox"
                    checked={Boolean(element.showPageSubtotal)}
                    onChange={(e) => updateElement({ showPageSubtotal: e.target.checked } as any)}
                  />
                  <span>启用本页小计 (showPageSubtotal)</span>
                </label>
                {element.showPageSubtotal && (
                  <label className="univer-pdf-form-row">
                    <span>小计标签</span>
                    <input
                      type="text"
                      placeholder="本页小计"
                      value={element.pageSubtotalLabel ?? '本页小计'}
                      onChange={(e) => updateElement({ pageSubtotalLabel: e.target.value } as any)}
                    />
                  </label>
                )}
                <label className="univer-pdf-checkbox-row">
                  <input
                    type="checkbox"
                    checked={Boolean(element.showGrandTotal)}
                    onChange={(e) => updateElement({ showGrandTotal: e.target.checked } as any)}
                  />
                  <span>启用末尾总计 (showGrandTotal)</span>
                </label>
                {element.showGrandTotal && (
                  <label className="univer-pdf-form-row">
                    <span>总计标签</span>
                    <input
                      type="text"
                      placeholder="总计"
                      value={element.grandTotalLabel ?? '总计'}
                      onChange={(e) => updateElement({ grandTotalLabel: e.target.value } as any)}
                    />
                  </label>
                )}
              </>
            )}
            <div className="univer-pdf-grid-2">
              <label className="univer-pdf-form-row">
                <span>表头底色</span>
                <input
                  type="color"
                  data-testid="pdf-table-head-bg-input"
                  value={element.headerStyle?.backgroundColor || resolvedTheme.headBgColor || '#F9FAFB'}
                  onChange={(e) =>
                    updateElement({
                      headerStyle: {
                        ...(element.headerStyle ?? {}),
                        backgroundColor: e.target.value,
                      },
                    } as any)
                  }
                />
              </label>
              <label className="univer-pdf-form-row">
                <span>边框颜色</span>
                <input
                  type="color"
                  data-testid="pdf-table-border-color-input"
                  value={element.borderColor || resolvedTheme.borderColor || '#E3E5EA'}
                  onChange={(e) => updateElement({ borderColor: e.target.value } as any)}
                />
              </label>
            </div>
            <label className="univer-pdf-form-row">
              <span>斑马纹颜色</span>
              <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
                <input
                  type="color"
                  data-testid="pdf-table-stripe-bg-input"
                  value={
                    element.zebraStripeColor ||
                    element.stripedColor ||
                    resolvedTheme.stripeBgColor ||
                    '#F9FAFB'
                  }
                  onChange={(e) =>
                    updateElement({
                      zebraStripeColor: e.target.value,
                      stripedColor: e.target.value,
                    } as any)
                  }
                />
                <button
                  type="button"
                  className="univer-pdf-mini-btn"
                  onClick={() => updateElement({ zebraStripeColor: '', stripedColor: '' } as any)}
                >
                  无斑马纹
                </button>
              </div>
            </label>

            <div className="univer-pdf-inspector-heading" style={{ marginTop: 6 }}>
              <span>{features.dynamicTable || features.datasetBinding ? '动态表格列配置' : '表格列配置'}</span>
              <button
                type="button"
                className="univer-pdf-mini-btn is-soft-primary"
                onClick={() => {
                  const nextCols: IPdfTableColumn[] = [
                    ...element.columns,
                    {
                      id: `col-${generateRandomId(4)}`,
                      header: `新列 ${element.columns.length + 1}`,
                      field: `col${element.columns.length + 1}`,
                      widthRatio: 1,
                      align: 'left',
                      format: 'text',
                      summaryType: 'none',
                    },
                  ];
                  updateElement({ columns: nextCols } as any);
                }}
              >
                + 添加列
              </button>
            </div>

            {element.columns.map((col, idx) => (
              <div
                key={col.id || idx}
                style={{ display: 'flex', flexDirection: 'column', gap: 4, paddingBottom: 6, borderBottom: '1px dashed #E3E5EA' }}
              >
                <div className="univer-pdf-col-editor">
                  <input
                    type="text"
                    placeholder="表头"
                    value={col.header}
                    onChange={(e) => {
                      const next = [...element.columns];
                      next[idx] = { ...col, header: e.target.value };
                      updateElement({ columns: next } as any);
                    }}
                  />
                  {(features.dynamicTable || features.datasetBinding) && (
                    <input
                      type="text"
                      placeholder="field"
                      value={col.field}
                      onChange={(e) => {
                        const next = [...element.columns];
                        next[idx] = { ...col, field: e.target.value };
                        updateElement({ columns: next } as any);
                      }}
                    />
                  )}
                  <input
                    type="number"
                    min={0.5}
                    step={0.5}
                    title="列宽权重"
                    style={{ width: 46 }}
                    value={col.widthRatio}
                    onChange={(e) => {
                      const next = [...element.columns];
                      next[idx] = { ...col, widthRatio: Math.max(0.5, Number(e.target.value) || 1) };
                      updateElement({ columns: next } as any);
                    }}
                  />
                  {element.columns.length > 1 && (
                    <button
                      type="button"
                      className="univer-pdf-mini-btn is-danger"
                      onClick={() => {
                        const next = element.columns.filter((_, i) => i !== idx);
                        updateElement({ columns: next } as any);
                      }}
                    >
                      {'\u00D7'}
                    </button>
                  )}
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                  <select
                    title="水平对齐"
                    value={col.align ?? 'left'}
                    onChange={(e) => {
                      const next = [...element.columns];
                      next[idx] = { ...col, align: e.target.value as any };
                      updateElement({ columns: next } as any);
                    }}
                    style={{ fontSize: 10.5 }}
                  >
                    <option value="left">居左</option>
                    <option value="center">居中</option>
                    <option value="right">居右</option>
                  </select>
                  <select
                    title="垂直对齐"
                    value={col.verticalAlign ?? 'middle'}
                    onChange={(e) => {
                      const next = [...element.columns];
                      next[idx] = { ...col, verticalAlign: e.target.value as any };
                      updateElement({ columns: next } as any);
                    }}
                    style={{ fontSize: 10.5 }}
                  >
                    <option value="top">顶对齐</option>
                    <option value="middle">垂直居中</option>
                    <option value="bottom">底对齐</option>
                  </select>
                  <select
                    title="数据格式"
                    value={col.format ?? 'text'}
                    onChange={(e) => {
                      const next = [...element.columns];
                      next[idx] = { ...col, format: e.target.value as any };
                      updateElement({ columns: next } as any);
                    }}
                    style={{ fontSize: 10.5 }}
                  >
                    <option value="text">文本</option>
                    <option value="number">千分位数字</option>
                    <option value="currency">货币 ({'\u00A5'})</option>
                    <option value="percent">百分比 (%)</option>
                  </select>
                  <select
                    title="汇总统计"
                    value={col.summaryType ?? 'none'}
                    onChange={(e) => {
                      const next = [...element.columns];
                      next[idx] = { ...col, summaryType: e.target.value as any };
                      updateElement({ columns: next } as any);
                    }}
                    style={{ fontSize: 10.5 }}
                  >
                    <option value="none">不汇总</option>
                    <option value="sum">求和 (Sum)</option>
                    <option value="avg">均值 (Avg)</option>
                    <option value="count">计数 (Count)</option>
                  </select>
                </div>
              </div>
            ))}
          </div>
        );
      })()}
    </div>
  );
};
