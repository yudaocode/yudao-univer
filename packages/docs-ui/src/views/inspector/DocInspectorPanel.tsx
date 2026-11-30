import {
  type DocumentDataModel,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { CreateHeaderFooterCommand, HeaderFooterType, RichTextEditingMutation } from '@univerjs/docs';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  DeleteDocSdtCommand,
  type DocSdtControlKind,
  type DocSdtLockPolicy,
  EvaluateDocTableFormulasCommand,
  type IDocAiRiskFinding,
  IDocAiCopilotService,
  IDocSdtService,
  listDocSdtControls,
  RecordDocRevisionCommand,
  ResolveDocRevisionCommand,
  RestoreDocVersionCommand,
  SaveDocVersionCommand,
  SetDocTrackChangesCommand,
  UpdateDocSdtPropertiesCommand,
  UpdateDocSdtValueCommand,
  validateDocForm,
} from '@yudao/univer-docs';
import React, { useEffect, useState } from 'react';
import { OpenDocModalOperation } from '../../operations/docs-ui.operation';
import { IDocsUIFeatureService } from '../../services/docs-ui-feature.service';

export const DocInspectorPanel: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const sdtService = useDependency(IDocSdtService);
  const aiService = useDependency(IDocAiCopilotService);
  const featureService = useDependency(IDocsUIFeatureService);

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
  const versionsTick = useObservable(sdtService.versionsChange$, '');

  useEffect(() => {
    const disp = commandService.onCommandExecuted((info) => {
      if (info.id === RichTextEditingMutation.id || info.id.startsWith('yudao-docs')) {
        setRev((v) => v + 1);
      }
    });
    return () => disp.dispose();
  }, [commandService]);

  if (!unit) return null;
  void rev;
  void metaVersion;
  void versionsTick;

  const snapshot = unit.getSnapshot();
  const controls = listDocSdtControls(snapshot);
  const activeCtrl = controls.find((c) => c.id === activeControlId) ?? null;
  const metadata = sdtService.getTemplateMetadata(unit.getUnitId());
  const allDatasetFields = (metadata.datasets ?? []).flatMap((g) => g.fields);
  const versions = sdtService.listVersionSnapshots(unit.getUnitId());

  if (!activeCtrl) {
    const validation = validateDocForm(snapshot);
    return (
      <div className="yudao-doc-inspector">
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">
            <span>📄 文档与结构化概览</span>
          </div>
          <div style={{ fontSize: 12, color: '#475569', lineHeight: 1.6 }}>
            <div>
              文档标题：<strong>{snapshot.title || '未命名文档'}</strong>
            </div>
            <div>
              结构化控件总数：<strong>{controls.length} 个</strong>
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
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() =>
                commandService.syncExecuteCommand(EvaluateDocTableFormulasCommand.id, {
                  unitId: unit.getUnitId(),
                })
              }
            >
              ∑ 计算表内公式 (SUM/CNMONEY)
            </button>
          </div>
        </div>

        {(validation.riskAlerts?.length ?? 0) > 0 && (
          <div className="yudao-doc-section" style={{ background: '#fef2f2', borderColor: '#fecaca' }}>
            <div className="yudao-doc-section-title" style={{ color: '#991b1b' }}>
              <span>🚨 合同/病历风控高亮告警 ({validation.riskAlerts.length})</span>
            </div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
              {validation.riskAlerts.map((alert) => (
                <div
                  key={`${alert.controlId}_${alert.keyword}`}
                  style={{
                    fontSize: 11.5,
                    color: '#991b1b',
                    background: '#fee2e2',
                    padding: '4px 8px',
                    borderRadius: 5,
                    cursor: 'pointer',
                  }}
                  onClick={() => sdtService.setActiveControlId(alert.controlId)}
                >
                  ⚠ {alert.message}
                </div>
              ))}
            </div>
          </div>
        )}

        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">
            <span>✍️ 修订留痕 (Track Changes)</span>
            <span
              style={{
                fontSize: 10.5,
                padding: '1px 6px',
                borderRadius: 999,
                background: metadata.trackChangesEnabled ? '#dcfce7' : '#f1f5f9',
                color: metadata.trackChangesEnabled ? '#15803d' : '#64748b',
              }}
            >
              {metadata.trackChangesEnabled ? '● 留痕开启' : '未开启'}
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
              style={{ flex: 1, fontSize: 11.5, padding: '3px 6px', border: '1px solid #cbd5e1', borderRadius: 4 }}
            />
          </div>

          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              placeholder="输入修订补充文本（绿色留痕插入）"
              value={trackInsertInput}
              onChange={(e) => setTrackInsertInput(e.target.value)}
              style={{ flex: 1, fontSize: 11.5, padding: '4px 6px', border: '1px solid #cbd5e1', borderRadius: 4 }}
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

          {(() => {
            const pendingRevisions = (metadata.revisions ?? []).filter((r) => r.status === 'pending');
            if (pendingRevisions.length === 0) {
              return (
                <div style={{ fontSize: 11, color: '#94a3b8' }}>
                  当前无待审阅修订记录（兼容 Word <code>&lt;w:ins&gt;</code> / <code>&lt;w:del&gt;</code> 双向读写）。
                </div>
              );
            }
            return (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span style={{ fontSize: 11, color: '#475569', fontWeight: 600 }}>
                    待审阅修订 ({pendingRevisions.length})
                  </span>
                  <div style={{ display: 'flex', gap: 4 }}>
                    <button
                      type="button"
                      className="yudao-doc-mini-btn"
                      style={{ fontSize: 10.5, padding: '2px 6px', color: '#15803d' }}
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
                      borderRadius: 5,
                      background: item.type === 'insert' ? '#f0fdf4' : '#fff1f2',
                      border: `1px solid ${item.type === 'insert' ? '#bbf7d0' : '#fecdd3'}`,
                      fontSize: 11,
                    }}
                  >
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={{ fontWeight: 700, color: item.type === 'insert' ? '#15803d' : '#dc2626' }}>
                        {item.type === 'insert' ? '＋插入' : '－删除'} · {item.author}
                      </div>
                      <div
                        style={{
                          overflow: 'hidden',
                          textOverflow: 'ellipsis',
                          whiteSpace: 'nowrap',
                          color: '#0f172a',
                        }}
                      >
                        {item.text}
                      </div>
                    </div>
                    <div style={{ display: 'flex', gap: 3 }}>
                      <button
                        type="button"
                        className="yudao-doc-mini-btn"
                        style={{ padding: '2px 5px', fontSize: 10.5, color: '#15803d' }}
                        onClick={() =>
                          commandService.syncExecuteCommand(ResolveDocRevisionCommand.id, {
                            unitId: unit.getUnitId(),
                            revisionId: item.id,
                            action: 'accept',
                          })
                        }
                      >
                        ✔接受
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
                        ✕拒绝
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            );
          })()}
        </div>

        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">
            <span>🤖 AI 合同风控审查 & 起草</span>
            <button
              type="button"
              className="yudao-doc-mini-btn is-primary"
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
              {aiAuditing ? '审查中...' : '🔍 一键审查'}
            </button>
          </div>

          {aiFindings && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
              {aiFindings.length === 0 ? (
                <div style={{ fontSize: 11.5, color: '#15803d', background: '#f0fdf4', padding: '5px 8px', borderRadius: 5 }}>
                  ✓ 未发现高危失衡条款或漏填必填项！
                </div>
              ) : (
                aiFindings.map((f, idx) => (
                  <div
                    key={f.id || idx}
                    style={{
                      padding: '6px 8px',
                      borderRadius: 5,
                      background: f.severity === 'high' ? '#fef2f2' : '#fffbeb',
                      border: `1px solid ${f.severity === 'high' ? '#fecaca' : '#fde68a'}`,
                      fontSize: 11,
                      lineHeight: 1.45,
                    }}
                  >
                    <div style={{ fontWeight: 700, color: f.severity === 'high' ? '#b91c1c' : '#b45309' }}>
                      [{f.severity === 'high' ? '高危' : f.severity === 'medium' ? '中危' : '提示'}] {f.clauseTitle}
                    </div>
                    <div style={{ color: '#475569', marginTop: 2 }}>原文：{f.excerpt}</div>
                    <div style={{ color: '#0f172a', marginTop: 2 }}>建议：{f.suggestion}</div>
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
              style={{ flex: 1, fontSize: 11.5, padding: '4px 6px', border: '1px solid #cbd5e1', borderRadius: 4 }}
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
              ✨ 起草
            </button>
          </div>

          {aiDraftedClause && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
              <textarea
                rows={3}
                value={aiDraftedClause}
                onChange={(e) => setAiDraftedClause(e.target.value)}
                style={{ fontSize: 11, padding: 6, border: '1px solid #cbd5e1', borderRadius: 4 }}
              />
              <button
                type="button"
                className="yudao-doc-mini-btn is-primary"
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

        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">
            <span>🕒 历史版本时光机 ({versions.length})</span>
          </div>
          <div style={{ display: 'flex', gap: 4 }}>
            <input
              type="text"
              placeholder="版本备注（如：法务初审版）"
              value={versionLabelInput}
              onChange={(e) => setVersionLabelInput(e.target.value)}
              style={{ flex: 1, fontSize: 11.5, padding: '4px 6px', border: '1px solid #cbd5e1', borderRadius: 4 }}
            />
            <button
              type="button"
              className="yudao-doc-mini-btn is-primary"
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
                background: '#f8fafc',
                borderRadius: 4,
              }}
            >
              <div>
                <div style={{ fontWeight: 600 }}>{ver.label}</div>
                <div style={{ color: '#64748b', fontSize: 10 }}>{ver.summary}</div>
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

        {features.sdtControls && (
          <div className="yudao-doc-section">
            <div className="yudao-doc-section-title">
              <span>📋 表单必填项实时校验</span>
              <span
                style={{
                  fontSize: 11,
                  padding: '2px 6px',
                  borderRadius: 999,
                  background: validation.valid ? '#dcfce7' : '#fee2e2',
                  color: validation.valid ? '#166534' : '#991b1b',
                }}
              >
                {validation.valid ? '✓ 全部合规' : `${validation.issues.length} 项待填`}
              </span>
            </div>
            {!validation.valid && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                {validation.issues.map((issue) => (
                  <div
                    key={issue.controlId}
                    style={{
                      fontSize: 11.5,
                      color: '#b91c1c',
                      background: '#fef2f2',
                      padding: '4px 8px',
                      borderRadius: 5,
                      cursor: 'pointer',
                    }}
                    onClick={() => sdtService.setActiveControlId(issue.controlId)}
                  >
                    • {issue.message}
                  </div>
                ))}
              </div>
            )}
            <div style={{ fontSize: 11, color: '#64748b' }}>实时结构化表单值 (getFormValues)：</div>
            <pre
              style={{
                margin: 0,
                maxHeight: 220,
                overflow: 'auto',
                background: '#0f172a',
                color: '#e2e8f0',
                padding: '8px 10px',
                borderRadius: 6,
                fontSize: 11,
              }}
            >
              {JSON.stringify(validation.values, null, 2)}
            </pre>
            <button
              type="button"
              className="yudao-doc-mini-btn is-primary"
              onClick={() =>
                commandService.syncExecuteCommand(OpenDocModalOperation.id, { tab: 'preview' })
              }
            >
              打开套打预览与 Word (.docx) 导出
            </button>
          </div>
        )}
      </div>
    );
  }

  const updateProps = (patch: Record<string, any>) => {
    commandService.syncExecuteCommand(UpdateDocSdtPropertiesCommand.id, {
      unitId: unit.getUnitId(),
      controlId: activeCtrl.id,
      patch,
    });
  };

  return (
    <div className="yudao-doc-inspector">
      <div className="yudao-doc-section">
        <div className="yudao-doc-section-title">
          <span>🧩 控件基础配置</span>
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
            <option value="text">单行/多行文本域 (Text)</option>
            <option value="number">数值校验域 (Number)</option>
            <option value="date">日期日历选择 (Date)</option>
            <option value="dropDownList">下拉字典单选 (Dropdown)</option>
            <option value="radio">行内平铺单选组 (Radio ◉/○)</option>
            <option value="multiSelect">多选标签组 (MultiSelect ☑)</option>
            <option value="checkbox">复选框开关 (Checkbox)</option>
          </select>
        </label>

        <label className="yudao-doc-field-row">
          <span>当前控件值</span>
          {activeCtrl.kind === 'checkbox' ? (
            <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={Boolean(activeCtrl.checked)}
                onChange={(e) =>
                  commandService.syncExecuteCommand(UpdateDocSdtValueCommand.id, {
                    unitId: unit.getUnitId(),
                    controlId: activeCtrl.id,
                    value: e.target.checked,
                    force: true,
                  })
                }
              />
              <span>{activeCtrl.checked ? '已勾选 (☑)' : '未勾选 (☐)'}</span>
            </label>
          ) : (
            <input
              type={activeCtrl.kind === 'date' ? 'date' : 'text'}
              value={typeof activeCtrl.value === 'string' ? activeCtrl.value : ''}
              placeholder={activeCtrl.placeholder}
              onChange={(e) =>
                commandService.syncExecuteCommand(UpdateDocSdtValueCommand.id, {
                  unitId: unit.getUnitId(),
                  controlId: activeCtrl.id,
                  value: e.target.value,
                  force: true,
                })
              }
            />
          )}
        </label>
      </div>

      <div className="yudao-doc-section">
        <div className="yudao-doc-section-title">🛡 局部保护与防删校验规则</div>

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

        <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
          <input
            type="checkbox"
            checked={Boolean(activeCtrl.required)}
            onChange={(e) => updateProps({ required: e.target.checked })}
          />
          <span>设为表单必填项（未填时校验拦截）</span>
        </label>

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
      </div>

      {activeCtrl.kind === 'date' && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">📅 日期格式</div>
          <select
            value={activeCtrl.dateFormat || 'YYYY-MM-DD'}
            onChange={(e) => updateProps({ dateFormat: e.target.value })}
          >
            <option value="YYYY-MM-DD">2026-11-30 (YYYY-MM-DD)</option>
            <option value="YYYY年MM月DD日">2026年11月30日 (中文公文格式)</option>
            <option value="YYYY/MM/DD">2026/11/30 (YYYY/MM/DD)</option>
          </select>
        </div>
      )}

      {(activeCtrl.kind === 'dropDownList' ||
        activeCtrl.kind === 'comboBox' ||
        activeCtrl.kind === 'radio' ||
        activeCtrl.kind === 'multiSelect') && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">▾ 候选选项字典配置</div>
          {(activeCtrl.listItems ?? []).map((item, idx) => (
            <div key={idx} style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
              <input
                type="text"
                style={{ flex: 1, fontSize: 11.5, padding: '4px 6px', border: '1px solid #cbd5e1', borderRadius: 4 }}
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
                ✕
              </button>
            </div>
          ))}
          <div style={{ display: 'flex', gap: 4, marginTop: 4 }}>
            <input
              type="text"
              placeholder="显示名称"
              value={newItemLabel}
              onChange={(e) => setNewItemLabel(e.target.value)}
              style={{ flex: 1, fontSize: 11.5, padding: '4px 6px', border: '1px solid #cbd5e1', borderRadius: 4 }}
            />
            <input
              type="text"
              placeholder="编码值"
              value={newItemValue}
              onChange={(e) => setNewItemValue(e.target.value)}
              style={{ width: 72, fontSize: 11.5, padding: '4px 6px', border: '1px solid #cbd5e1', borderRadius: 4 }}
            />
            <button
              type="button"
              className="yudao-doc-mini-btn is-primary"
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
        </div>
      )}

      {activeCtrl.kind === 'number' && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">＃ 数值上下限校验</div>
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
        </div>
      )}

      <div className="yudao-doc-section">
        <div className="yudao-doc-section-title">🚨 合同/病历风控敏感词标红与条件显隐</div>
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
        <div style={{ fontSize: 11, color: '#64748b' }}>命中以下关键词时控件自动标红预警：</div>
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}>
          {(activeCtrl.highlightRules ?? []).map((rule, idx) => (
            <span
              key={`${rule.keyword}_${idx}`}
              style={{
                fontSize: 11,
                background: '#fee2e2',
                color: '#b91c1c',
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
                style={{ border: 'none', background: 'transparent', color: '#991b1b', cursor: 'pointer', padding: 0 }}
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
            style={{ flex: 1, fontSize: 11.5, padding: '4px 6px', border: '1px solid #cbd5e1', borderRadius: 4 }}
          />
          <button
            type="button"
            className="yudao-doc-mini-btn is-danger"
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

      {features.datasetBinding && (
        <div className="yudao-doc-section">
          <div className="yudao-doc-section-title">⚡ 业务数据集绑定</div>
          <label className="yudao-doc-field-row">
            <span>绑定数据路径 (bindingPath)</span>
            <select
              value={activeCtrl.bindingPath || ''}
              onChange={(e) => updateProps({ bindingPath: e.target.value || undefined })}
            >
              <option value="">-- 未绑定（人工填写） --</option>
              {allDatasetFields.map((f) => (
                <option key={f.key} value={f.key}>
                  {f.label} ({f.key})
                </option>
              ))}
            </select>
          </label>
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
