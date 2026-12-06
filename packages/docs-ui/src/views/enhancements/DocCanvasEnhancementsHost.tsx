import {
  type DocumentDataModel,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { DocSelectionManagerService, RichTextEditingMutation } from '@univerjs/docs';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  ApplyDocMarkdownShortcutCommand,
  applyDocMarkdownShortcut,
  DeleteDocNoteCommand,
  DOC_SUPPORTED_CODE_LANGUAGES,
  type DocCalloutPreset,
  formatMiniSheetCellDisplay,
  getDocLineNumberingFromSnapshot,
  IDocSdtService,
  InsertDocEndnoteCommand,
  InsertDocFootnoteCommand,
  listDocCallouts,
  listDocCodeBlocks,
  listDocMiniSheets,
  listDocNotesFromSnapshot,
  listDocQuotes,
  listLiveDocCharts,
  listLiveSmartArts,
  miniSheetCellKey,
  normalizeDocCodeLanguageLabel,
  RemoveDocCalloutCommand,
  RemoveDocChartCommand,
  RemoveDocCodeBlockCommand,
  RemoveDocMiniSheetCommand,
  RemoveDocQuoteCommand,
  RemoveDocSmartArtCommand,
  renderDocChartSvg,
  renderSmartArtSvg,
  tokenizeCodeLineForHighlight,
  UpdateDocCalloutCommand,
  UpdateDocCodeBlockCommand,
  UpdateDocNoteCommand,
  UpdateDocQuoteCommand,
} from '@yudaocode/univer-docs';
import React, { useEffect, useState } from 'react';
import { IDocsUIFeatureService } from '../../services/docs-ui-feature.service';
import { DocChartEditorModal } from './DocChartEditorModal';
import { DocMiniSheetModal } from './DocMiniSheetModal';
import { DocSlashMenu } from './DocSlashMenu';
import { DocSmartArtEditorModal } from './DocSmartArtEditorModal';

const CALLOUT_VISUAL_THEMES: Record<
  DocCalloutPreset,
  { bg: string; border: string; badgeBg: string; badgeFg: string; label: string }
> = {
  info: {
    bg: '#EFF6FF',
    border: '#2563EB',
    badgeBg: '#DBEAFE',
    badgeFg: '#1D4ED8',
    label: '信息',
  },
  warning: {
    bg: '#FFFBEB',
    border: '#D97706',
    badgeBg: '#FEF3C7',
    badgeFg: '#B45309',
    label: '警告',
  },
  success: {
    bg: '#ECFDF5',
    border: '#059669',
    badgeBg: '#D1FAE5',
    badgeFg: '#047857',
    label: '成功',
  },
  danger: {
    bg: '#FEF2F2',
    border: '#DC2626',
    badgeBg: '#FEE2E2',
    badgeFg: '#B91C1C',
    label: '危险',
  },
  neutral: {
    bg: '#F8FAFC',
    border: '#64748B',
    badgeBg: '#E2E8F0',
    badgeFg: '#334155',
    label: '说明',
  },
};

const CALLOUT_SWITCH_PRESETS: ReadonlyArray<{ preset: DocCalloutPreset; label: string }> = [
  { preset: 'info', label: '信息' },
  { preset: 'warning', label: '警告' },
  { preset: 'success', label: '成功' },
  { preset: 'danger', label: '危险' },
];

const SUPERSCRIPT_DIGITS = ['\u2070', '\u00B9', '\u00B2', '\u00B3', '\u2074', '\u2075', '\u2076', '\u2077', '\u2078', '\u2079'];

function formatSuperscriptNumber(num: number): string {
  const digits = String(Math.max(1, Math.floor(num)));
  let out = '';
  for (let i = 0; i < digits.length; i++) {
    const d = Number(digits[i]);
    out += Number.isFinite(d) && SUPERSCRIPT_DIGITS[d] ? SUPERSCRIPT_DIGITS[d] : digits[i];
  }
  return out;
}

function toLowerRomanTag(num: number): string {
  const map: Array<[number, string]> = [
    [10, 'x'],
    [9, 'ix'],
    [5, 'v'],
    [4, 'iv'],
    [1, 'i'],
  ];
  let rem = Math.max(1, Math.floor(num));
  let res = '';
  for (const [v, s] of map) {
    while (rem >= v) {
      res += s;
      rem -= v;
    }
  }
  return res;
}

function renderCalloutSvgIcon(preset: DocCalloutPreset, stroke: string): React.ReactNode {
  if (preset === 'warning') {
    return (
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <path d="M8 2L14.5 13.5H1.5L8 2Z" stroke={stroke} strokeWidth="1.5" strokeLinejoin="round" />
        <path d="M8 6.2V9.4" stroke={stroke} strokeWidth="1.5" strokeLinecap="round" />
        <circle cx="8" cy="11.5" r="0.8" fill={stroke} />
      </svg>
    );
  }
  if (preset === 'success') {
    return (
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <circle cx="8" cy="8" r="6" stroke={stroke} strokeWidth="1.5" />
        <path d="M5.3 8.2L7.1 10L10.8 6.2" stroke={stroke} strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
      </svg>
    );
  }
  if (preset === 'danger') {
    return (
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <circle cx="8" cy="8" r="6" stroke={stroke} strokeWidth="1.5" />
        <path d="M5.8 5.8L10.2 10.2M10.2 5.8L5.8 10.2" stroke={stroke} strokeWidth="1.5" strokeLinecap="round" />
      </svg>
    );
  }
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <circle cx="8" cy="8" r="6" stroke={stroke} strokeWidth="1.5" />
      <path d="M8 7.2V11" stroke={stroke} strokeWidth="1.5" strokeLinecap="round" />
      <circle cx="8" cy="5" r="0.8" fill={stroke} />
    </svg>
  );
}

export const DocCanvasEnhancementsHost: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionManagerService = useDependency(DocSelectionManagerService);
  const sdtService = useDependency(IDocSdtService);
  const featureService = useDependency(IDocsUIFeatureService);

  const slashMenuOpen = useObservable(
    featureService.slashMenuOpen$,
    featureService.isSlashMenuOpen()
  );
  const metaTick = useObservable(sdtService.metadataChange$, '');
  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    false,
    [instanceService]
  );

  const [rev, setRev] = useState(0);
  const [slashAnchor, setSlashAnchor] = useState<{ x: number; y: number } | null>(null);
  const [stripSlashOnExec, setStripSlashOnExec] = useState(false);
  const [dockCollapsed, setDockCollapsed] = useState(false);
  const [footnoteExpanded, setFootnoteExpanded] = useState(true);
  const [editingCodeId, setEditingCodeId] = useState<string | null>(null);
  const [copiedCodeId, setCopiedCodeId] = useState<string | null>(null);

  useEffect(() => {
    const disp = commandService.onCommandExecuted((info) => {
      if (info.id === RichTextEditingMutation.id || info.id.startsWith('yudao-docs')) {
        setRev((v) => v + 1);
      }
    });
    return () => disp.dispose();
  }, [commandService]);

  // Listen for `/` quick-insert trigger, `Ctrl+/` shortcut, and Markdown auto-shortcuts on document keystrokes
  useEffect(() => {
    if (!unit || typeof window === 'undefined') return undefined;

    const isFormInputTarget = (el: EventTarget | null): boolean => {
      if (!(el instanceof HTMLElement)) return false;
      const tag = el.tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') {
        // Allow Univer's hidden canvas IME input if inside univer-editor container
        if (el.closest('.yudao-doc-inspector, .yudao-doc-modal-card, .yudao-doc-slash-menu, .yudao-doc-companion-dock, .yudao-doc-footnote-strip')) {
          return true;
        }
        if (el.getAttribute('data-testid')?.startsWith('yudao-')) {
          return true;
        }
      }
      return Boolean(
        el.closest(
          '.yudao-doc-inspector, .yudao-doc-modal-card, .yudao-doc-slash-menu, .yudao-doc-companion-dock, .yudao-doc-footnote-strip'
        )
      );
    };

    const handleKeyUp = (e: KeyboardEvent) => {
      if (!unit) return;
      const unitId = unit.getUnitId();
      if (sdtService.getDocMode(unitId) === 'view') return;

      if ((e.ctrlKey || e.metaKey) && e.key === '/') {
        e.preventDefault();
        setStripSlashOnExec(false);
        setSlashAnchor({ x: 280, y: 140 });
        featureService.openSlashMenu();
        return;
      }

      if (isFormInputTarget(e.target)) return;

      const snap = unit.getSnapshot();
      const body = snap.body;
      if (!body?.paragraphs?.length) return;

      let curOff = Math.max(0, body.dataStream.length - 2);
      try {
        const rng = selectionManagerService.getActiveTextRange();
        if (rng && typeof rng.startOffset === 'number') {
          curOff = rng.startOffset;
        }
      } catch {
        // Ignore selection read error
      }

      const sortedParas = [...body.paragraphs].sort((a, b) => a.startIndex - b.startIndex);
      let pIdx = sortedParas.findIndex((p) => p.startIndex >= curOff);
      if (pIdx < 0) pIdx = sortedParas.length - 1;
      const pStart = pIdx === 0 ? 0 : sortedParas[pIdx - 1].startIndex + 1;
      const pEnd = sortedParas[pIdx].startIndex;
      const paraText = body.dataStream.slice(pStart, pEnd);

      if (e.key === '/' && (paraText === '/' || paraText === '')) {
        setStripSlashOnExec(paraText === '/');
        setSlashAnchor({ x: 300, y: 160 });
        featureService.openSlashMenu();
        return;
      }

      if (e.key === ' ' || e.key === 'Enter') {
        const candidateLine =
          e.key === 'Enter' && pIdx > 0 && paraText === ''
            ? body.dataStream.slice(
                pIdx - 1 === 0 ? 0 : sortedParas[pIdx - 2].startIndex + 1,
                sortedParas[pIdx - 1].startIndex
              )
            : paraText;
        const targetOffset =
          e.key === 'Enter' && pIdx > 0 && paraText === ''
            ? sortedParas[pIdx - 1].startIndex
            : pStart;
        if (applyDocMarkdownShortcut(candidateLine)) {
          commandService.syncExecuteCommand(ApplyDocMarkdownShortcutCommand.id, {
            unitId,
            offset: targetOffset,
          });
        }
      }
    };

    window.addEventListener('keyup', handleKeyUp);
    return () => window.removeEventListener('keyup', handleKeyUp);
  }, [unit, commandService, selectionManagerService, sdtService, featureService]);

  if (!unit) return null;
  void rev;
  void metaTick;

  const unitId = unit.getUnitId();
  const isReadonly = sdtService.getDocMode(unitId) === 'view';
  const snapshot = unit.getSnapshot();

  const callouts = listDocCallouts(snapshot);
  const quotes = listDocQuotes(snapshot);
  const codeBlocks = listDocCodeBlocks(snapshot);
  const charts = listLiveDocCharts(snapshot);
  const smartArts = listLiveSmartArts(snapshot);
  const miniSheets = listDocMiniSheets(snapshot);
  const lineNumbering = getDocLineNumberingFromSnapshot(snapshot);
  const docNotes = listDocNotesFromSnapshot(snapshot);
  const footnotes = docNotes.filter((n) => n.noteType !== 'endnote');
  const endnotes = docNotes.filter((n) => n.noteType === 'endnote');

  const totalRichBlocks =
    callouts.length +
    quotes.length +
    codeBlocks.length +
    charts.length +
    smartArts.length +
    miniSheets.length;

  const jumpToDocOffset = (offset?: number) => {
    if (typeof offset !== 'number') return;
    try {
      selectionManagerService.replaceDocRanges(
        [{ startOffset: offset, endOffset: offset, collapsed: true }],
        { unitId, subUnitId: unitId }
      );
    } catch {
      // Headless fallback
    }
  };

  const handleCopyCode = async (id: string, code: string) => {
    try {
      if (typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(code);
      }
    } catch {
      // Ignore clipboard permission error in test env
    }
    setCopiedCodeId(id);
    setTimeout(() => {
      setCopiedCodeId((prev) => (prev === id ? null : prev));
    }, 1500);
  };

  return (
    <>
      {/* Floating Quick-Insert Slash Trigger */}
      {!isReadonly && (
        <button
          type="button"
          data-testid="yudao-slash-quick-trigger"
          className="yudao-doc-slash-trigger-btn"
          title="输入 / 或按 Ctrl+/ 快速插入标题、提示块、代码块、图表、计算表"
          onClick={(e) => {
            const rect = e.currentTarget.getBoundingClientRect();
            setStripSlashOnExec(false);
            setSlashAnchor({ x: Math.max(24, rect.left - 220), y: rect.bottom + 8 });
            featureService.openSlashMenu();
          }}
        >
          + 插入块 (/)
        </button>
      )}

      <DocSlashMenu
        open={slashMenuOpen}
        anchorPos={slashAnchor}
        stripLeadingSlashOnExecute={stripSlashOnExec}
        onClose={() => featureService.closeSlashMenu()}
      />

      <DocChartEditorModal />
      <DocMiniSheetModal />
      <DocSmartArtEditorModal />

      {/* Live Left-Margin Line-Number Ruler Strip (`<w:lnNumType>`) */}
      {lineNumbering.enabled && (
        <div
          className="yudao-doc-linenum-ruler"
          data-testid="yudao-line-number-ruler"
          title={`行号已启用 · 起始 ${lineNumbering.start ?? 1} · 步长 ${lineNumbering.countBy ?? 1} · ${
            lineNumbering.restart === 'continuous'
              ? '连续编号'
              : lineNumbering.restart === 'newSection'
                ? '每节重编'
                : '每页重编'
          }`}
        >
          {(() => {
            const bodyParas = snapshot.body?.paragraphs ?? [];
            const sortedParas = [...bodyParas].sort((a, b) => a.startIndex - b.startIndex);
            const estimatedLines = Math.max(
              6,
              Math.min(
                48,
                sortedParas.reduce((acc, p, idx) => {
                  const st = idx === 0 ? 0 : sortedParas[idx - 1]!.startIndex + 1;
                  const len = Math.max(1, p.startIndex - st);
                  return acc + Math.max(1, Math.ceil(len / 38));
                }, 0)
              )
            );
            const startNum = Math.max(1, lineNumbering.start ?? 1);
            const step = Math.max(1, lineNumbering.countBy ?? 1);
            const linesPerPage = 32;
            return Array.from({ length: estimatedLines }, (_, idx) => {
              const offsetInSeq =
                lineNumbering.restart === 'continuous' ? idx : idx % linesPerPage;
              const num = startNum + offsetInSeq;
              const visible = step <= 1 ? true : num % step === 0;
              return (
                <div
                  key={idx}
                  className="yudao-doc-linenum-tick"
                  data-line={num}
                >
                  {visible ? num : ''}
                </div>
              );
            });
          })()}
        </div>
      )}

      {/* Non-intrusive Live Rich Block Cards Companion Layer */}
      {totalRichBlocks > 0 && (
        <div
          className="yudao-doc-companion-dock"
          data-testid="yudao-doc-companion-dock"
        >
          <div className="yudao-doc-companion-header">
            <span style={{ fontWeight: 600, fontSize: 11.5, color: '#1b1c1f' }}>
              富文本块与图表交互层 ({totalRichBlocks})
            </span>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              style={{ padding: '1px 6px', fontSize: 10.5 }}
              onClick={() => setDockCollapsed((v) => !v)}
            >
              {dockCollapsed ? '展开' : '收起'}
            </button>
          </div>

          {!dockCollapsed && (
            <div className="yudao-doc-companion-body">
              {/* 1. Callout Blocks */}
              {callouts.map((c) => {
                const theme = CALLOUT_VISUAL_THEMES[c.preset] ?? CALLOUT_VISUAL_THEMES.info;
                return (
                  <div
                    key={c.id}
                    data-testid={`yudao-callout-card-${c.id}`}
                    style={{
                      background: theme.bg,
                      border: `1px solid ${theme.border}33`,
                      borderLeft: `4px solid ${theme.border}`,
                      borderRadius: 6,
                      padding: '8px 10px',
                      display: 'flex',
                      flexDirection: 'column',
                      gap: 6,
                    }}
                  >
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
                      <div
                        style={{ display: 'flex', alignItems: 'center', gap: 5, cursor: 'pointer' }}
                        onClick={() => jumpToDocOffset(c.startIndex)}
                      >
                        {renderCalloutSvgIcon(c.preset, theme.border)}
                        <span
                          style={{
                            fontSize: 11,
                            fontWeight: 700,
                            padding: '1px 5px',
                            borderRadius: 4,
                            background: theme.badgeBg,
                            color: theme.badgeFg,
                          }}
                        >
                          {c.title || `[${theme.label}]`}
                        </span>
                      </div>
                      {!isReadonly && (
                        <div style={{ display: 'flex', gap: 3, alignItems: 'center' }}>
                          {CALLOUT_SWITCH_PRESETS.map((sw) => (
                            <button
                              key={sw.preset}
                              type="button"
                              data-testid={`yudao-callout-variant-${c.id}-${sw.preset}`}
                              onClick={() =>
                                commandService.syncExecuteCommand(UpdateDocCalloutCommand.id, {
                                  unitId,
                                  id: c.id,
                                  patch: { preset: sw.preset, title: `[${sw.label}]` },
                                })
                              }
                              style={{
                                border: c.preset === sw.preset ? `1px solid ${theme.border}` : '1px solid #cbd5e1',
                                background: c.preset === sw.preset ? '#ffffff' : 'transparent',
                                borderRadius: 4,
                                fontSize: 10,
                                padding: '1px 4px',
                                cursor: 'pointer',
                                color: '#334155',
                              }}
                            >
                              {sw.label}
                            </button>
                          ))}
                          <button
                            type="button"
                            className="yudao-doc-mini-btn is-danger"
                            style={{ padding: '1px 5px', fontSize: 10 }}
                            onClick={() =>
                              commandService.syncExecuteCommand(RemoveDocCalloutCommand.id, {
                                unitId,
                                id: c.id,
                              })
                            }
                          >
                            删除
                          </button>
                        </div>
                      )}
                    </div>
                    <input
                      type="text"
                      readOnly={isReadonly}
                      value={c.text}
                      onChange={(e) =>
                        commandService.syncExecuteCommand(UpdateDocCalloutCommand.id, {
                          unitId,
                          id: c.id,
                          patch: { text: e.target.value },
                        })
                      }
                      style={{
                        border: '1px solid rgba(148,163,184,0.35)',
                        borderRadius: 4,
                        background: 'rgba(255,255,255,0.8)',
                        padding: '3px 6px',
                        fontSize: 11.5,
                        color: '#1b1c1f',
                      }}
                    />
                  </div>
                );
              })}

              {/* 2. Blockquote Indicators */}
              {quotes.map((q) => (
                <div
                  key={q.id}
                  data-testid={`yudao-quote-card-${q.id}`}
                  style={{
                    background: '#f8fafc',
                    border: '1px solid #e2e8f0',
                    borderLeft: `3.5px solid ${q.lineColor || '#2C53F1'}`,
                    borderRadius: 6,
                    padding: '7px 10px',
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 5,
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span
                      style={{ fontSize: 11, fontWeight: 600, color: '#475569', cursor: 'pointer' }}
                      onClick={() => jumpToDocOffset(q.startIndex)}
                    >
                      引用块 (Blockquote)
                    </span>
                    {!isReadonly && (
                      <button
                        type="button"
                        className="yudao-doc-mini-btn is-danger"
                        style={{ padding: '1px 5px', fontSize: 10 }}
                        onClick={() =>
                          commandService.syncExecuteCommand(RemoveDocQuoteCommand.id, {
                            unitId,
                            id: q.id,
                          })
                        }
                      >
                        删除
                      </button>
                    )}
                  </div>
                  <div style={{ fontSize: 11.5, color: '#334155', fontStyle: 'italic' }}>
                    {q.text}
                  </div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
                    <span style={{ fontSize: 10.5, color: '#64748b' }}>出处标签：</span>
                    <input
                      type="text"
                      readOnly={isReadonly}
                      placeholder="填写引用来源"
                      value={q.citation || ''}
                      onChange={(e) =>
                        commandService.syncExecuteCommand(UpdateDocQuoteCommand.id, {
                          unitId,
                          id: q.id,
                          patch: { citation: e.target.value },
                        })
                      }
                      style={{
                        flex: 1,
                        fontSize: 11,
                        padding: '2px 5px',
                        border: '1px solid #e2e8f0',
                        borderRadius: 4,
                        background: '#ffffff',
                      }}
                    />
                  </div>
                </div>
              ))}

              {/* 3. Syntax-Highlighted Code Blocks */}
              {codeBlocks.map((cb) => {
                const canonicalLang = normalizeDocCodeLanguageLabel(cb.language);
                const lines = (cb.code || '').split('\n');
                const isEditing = editingCodeId === cb.id;
                return (
                  <div
                    key={cb.id}
                    data-testid={`yudao-code-card-${cb.id}`}
                    style={{
                      border: '1px solid #cbd5e1',
                      borderRadius: 6,
                      background: '#f8fafc',
                      overflow: 'hidden',
                    }}
                  >
                    <div
                      style={{
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        padding: '4px 8px',
                        background: '#e2e8f0',
                        borderBottom: '1px solid #cbd5e1',
                        gap: 6,
                      }}
                    >
                      <select
                        data-testid={`yudao-code-lang-${cb.id}`}
                        disabled={isReadonly}
                        value={canonicalLang}
                        onChange={(e) =>
                          commandService.syncExecuteCommand(UpdateDocCodeBlockCommand.id, {
                            unitId,
                            id: cb.id,
                            language: e.target.value,
                          })
                        }
                        style={{
                          fontSize: 11,
                          padding: '1px 5px',
                          borderRadius: 4,
                          border: '1px solid #cbd5e1',
                          background: '#ffffff',
                          color: '#0f172a',
                          fontWeight: 600,
                        }}
                      >
                        {DOC_SUPPORTED_CODE_LANGUAGES.map((lang) => (
                          <option key={lang.value} value={lang.value}>
                            {lang.label}
                          </option>
                        ))}
                      </select>

                      <div style={{ display: 'flex', gap: 4 }}>
                        <button
                          type="button"
                          data-testid={`yudao-code-copy-${cb.id}`}
                          className="yudao-doc-mini-btn"
                          style={{ padding: '1px 6px', fontSize: 10.5 }}
                          onClick={() => handleCopyCode(cb.id, cb.code)}
                        >
                          {copiedCodeId === cb.id ? '已复制' : '复制代码'}
                        </button>
                        {!isReadonly && (
                          <>
                            <button
                              type="button"
                              className="yudao-doc-mini-btn"
                              style={{ padding: '1px 6px', fontSize: 10.5 }}
                              onClick={() => setEditingCodeId(isEditing ? null : cb.id)}
                            >
                              {isEditing ? '预览' : '编辑'}
                            </button>
                            <button
                              type="button"
                              className="yudao-doc-mini-btn is-danger"
                              style={{ padding: '1px 5px', fontSize: 10.5 }}
                              onClick={() =>
                                commandService.syncExecuteCommand(RemoveDocCodeBlockCommand.id, {
                                  unitId,
                                  id: cb.id,
                                })
                              }
                            >
                              删除
                            </button>
                          </>
                        )}
                      </div>
                    </div>

                    {isEditing ? (
                      <textarea
                        rows={Math.min(10, Math.max(3, lines.length + 1))}
                        value={cb.code}
                        onChange={(e) =>
                          commandService.syncExecuteCommand(UpdateDocCodeBlockCommand.id, {
                            unitId,
                            id: cb.id,
                            code: e.target.value,
                          })
                        }
                        style={{
                          width: '100%',
                          boxSizing: 'border-box',
                          border: 'none',
                          outline: 'none',
                          padding: '6px 8px',
                          fontFamily: 'ui-monospace, SFMono-Regular, Menlo, Consolas, monospace',
                          fontSize: 11.5,
                          lineHeight: 1.5,
                          background: '#ffffff',
                          color: '#0f172a',
                        }}
                      />
                    ) : (
                      <div
                        style={{
                          padding: '6px 8px',
                          fontFamily: 'ui-monospace, SFMono-Regular, Menlo, Consolas, monospace',
                          fontSize: 11.5,
                          lineHeight: 1.55,
                          overflowX: 'auto',
                        }}
                        onClick={() => jumpToDocOffset(cb.startIndex)}
                      >
                        {lines.map((ln, lIdx) => {
                          const tokens = tokenizeCodeLineForHighlight(ln, canonicalLang);
                          return (
                            <div key={lIdx} style={{ display: 'flex', whiteSpace: 'pre' }}>
                              <span
                                style={{
                                  width: 24,
                                  flexShrink: 0,
                                  color: '#94a3b8',
                                  userSelect: 'none',
                                  textAlign: 'right',
                                  paddingRight: 8,
                                }}
                              >
                                {lIdx + 1}
                              </span>
                              <span>
                                {tokens.length === 0
                                  ? ' '
                                  : tokens.map((tok, tIdx) => (
                                      <span
                                        key={tIdx}
                                        style={{
                                          color: tok.color,
                                          fontWeight: tok.bold ? 600 : 400,
                                          fontStyle: tok.italic ? 'italic' : 'normal',
                                        }}
                                      >
                                        {tok.text}
                                      </span>
                                    ))}
                              </span>
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </div>
                );
              })}

              {/* 4. Embedded Charts (Double-Click to Open Chart Data Editor Modal) */}
              {charts.map((ch) => (
                <div
                  key={ch.id}
                  data-testid={`yudao-chart-card-${ch.id}`}
                  onDoubleClick={() => {
                    if (!isReadonly) featureService.openChartEditor(ch.id);
                  }}
                  style={{
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    background: '#ffffff',
                    padding: 8,
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 6,
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span style={{ fontSize: 11.5, fontWeight: 600, color: '#1b1c1f' }}>
                      {ch.title || '内嵌图表'} ({ch.chartType})
                    </span>
                    {!isReadonly && (
                      <div style={{ display: 'flex', gap: 4 }}>
                        <button
                          type="button"
                          className="yudao-doc-mini-btn is-soft-primary"
                          style={{ padding: '1px 6px', fontSize: 10.5 }}
                          onClick={() => featureService.openChartEditor(ch.id)}
                        >
                          编辑图表数据
                        </button>
                        <button
                          type="button"
                          className="yudao-doc-mini-btn is-danger"
                          style={{ padding: '1px 5px', fontSize: 10.5 }}
                          onClick={() =>
                            commandService.syncExecuteCommand(RemoveDocChartCommand.id, {
                              unitId,
                              id: ch.id,
                            })
                          }
                        >
                          删除
                        </button>
                      </div>
                    )}
                  </div>
                  <div
                    title="双击打开图表数据编辑器"
                    style={{
                      cursor: isReadonly ? 'default' : 'pointer',
                      overflow: 'hidden',
                      borderRadius: 4,
                      maxHeight: 150,
                      display: 'flex',
                      justifyContent: 'center',
                    }}
                    dangerouslySetInnerHTML={{
                      __html: renderDocChartSvg({ ...ch, width: 260, height: 140 }),
                    }}
                  />
                </div>
              ))}

              {/* 4b. Interactive SmartArt Node-Tree Diagrams */}
              {smartArts.map((sa) => (
                <div
                  key={sa.id}
                  data-testid={`yudao-smartart-card-${sa.id}`}
                  onDoubleClick={() => {
                    if (!isReadonly) featureService.openSmartArtEditor(sa.id);
                  }}
                  style={{
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    background: '#ffffff',
                    padding: 8,
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 6,
                    cursor: isReadonly ? 'default' : 'pointer',
                  }}
                  title={isReadonly ? sa.title || '智能结构图示' : '双击编辑图示节点与布局'}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span style={{ fontSize: 11.5, fontWeight: 600, color: '#1b1c1f' }}>
                      {sa.title || '智能结构图示'} ({sa.layout})
                    </span>
                    {!isReadonly && (
                      <div style={{ display: 'flex', gap: 4 }}>
                        <button
                          type="button"
                          data-testid={`yudao-smartart-edit-${sa.id}`}
                          className="yudao-doc-mini-btn is-soft-primary"
                          style={{ padding: '1px 6px', fontSize: 10.5 }}
                          onClick={() => featureService.openSmartArtEditor(sa.id)}
                        >
                          编辑图示节点
                        </button>
                        <button
                          type="button"
                          className="yudao-doc-mini-btn is-danger"
                          style={{ padding: '1px 5px', fontSize: 10.5 }}
                          onClick={() =>
                            commandService.syncExecuteCommand(RemoveDocSmartArtCommand.id, {
                              unitId,
                              id: sa.id,
                            })
                          }
                        >
                          删除
                        </button>
                      </div>
                    )}
                  </div>
                  <div
                    style={{
                      overflow: 'hidden',
                      borderRadius: 4,
                      background: '#f8fafc',
                      maxHeight: 150,
                      display: 'flex',
                      justifyContent: 'center',
                    }}
                    dangerouslySetInnerHTML={{
                      __html: renderSmartArtSvg({ ...sa, width: 260, height: 140 }),
                    }}
                  />
                </div>
              ))}

              {/* 5. Embedded Calculable Mini-Spreadsheets */}
              {miniSheets.map((ms) => (
                <div
                  key={ms.id}
                  data-testid={`yudao-minisheet-card-${ms.id}`}
                  onDoubleClick={() => {
                    if (!isReadonly) featureService.openMiniSheetEditor(ms.id);
                  }}
                  style={{
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    background: '#ffffff',
                    padding: 8,
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 6,
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span style={{ fontSize: 11.5, fontWeight: 600, color: '#1b1c1f' }}>
                      {ms.title || '内嵌计算表'} ({ms.rows}x{ms.cols})
                    </span>
                    {!isReadonly && (
                      <div style={{ display: 'flex', gap: 4 }}>
                        <button
                          type="button"
                          className="yudao-doc-mini-btn is-soft-primary"
                          style={{ padding: '1px 6px', fontSize: 10.5 }}
                          onClick={() => featureService.openMiniSheetEditor(ms.id)}
                        >
                          编辑计算表
                        </button>
                        <button
                          type="button"
                          className="yudao-doc-mini-btn is-danger"
                          style={{ padding: '1px 5px', fontSize: 10.5 }}
                          onClick={() =>
                            commandService.syncExecuteCommand(RemoveDocMiniSheetCommand.id, {
                              unitId,
                              id: ms.id,
                            })
                          }
                        >
                          删除
                        </button>
                      </div>
                    )}
                  </div>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 10.5 }}>
                    <tbody>
                      {Array.from({ length: Math.min(4, ms.rows) }, (_, r) => (
                        <tr key={r}>
                          {Array.from({ length: Math.min(4, ms.cols) }, (_, c) => {
                            const cell = ms.cells[miniSheetCellKey(r, c)];
                            return (
                              <td
                                key={c}
                                style={{
                                  border: '1px solid #e2e8f0',
                                  padding: '2px 5px',
                                  background: cell?.bg || (r === 0 ? '#f8fafc' : '#ffffff'),
                                  fontWeight: cell?.bold || r === 0 ? 600 : 400,
                                }}
                              >
                                {formatMiniSheetCellDisplay(cell)}
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              ))}
            </div>
          )}
        </div>
      )}

      {/* Live Page-Bottom Footnote & Endnote Strip */}
      {(docNotes.length > 0 || !isReadonly) && (
        <div
          className="yudao-doc-footnote-strip"
          data-testid="yudao-doc-footnote-strip"
        >
          <div className="yudao-doc-footnote-header">
            <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <button
                type="button"
                className="yudao-doc-mini-btn"
                style={{ padding: '1px 6px', fontSize: 10.5 }}
                onClick={() => setFootnoteExpanded((v) => !v)}
              >
                {footnoteExpanded && docNotes.length > 0 ? '收起注释栏' : `页脚注释栏 (${docNotes.length})`}
              </button>
              <span style={{ fontSize: 11, color: '#64748b' }}>
                脚注 {footnotes.length} · 尾注 {endnotes.length}
              </span>
            </div>
            {!isReadonly && (
              <div style={{ display: 'flex', gap: 5 }}>
                <button
                  type="button"
                  data-testid="yudao-strip-add-footnote"
                  className="yudao-doc-mini-btn is-soft-primary"
                  style={{ padding: '2px 7px', fontSize: 10.5 }}
                  onClick={() => {
                    commandService.syncExecuteCommand(InsertDocFootnoteCommand.id, {
                      unitId,
                      text: '参见条款补充注释。',
                    });
                    setFootnoteExpanded(true);
                  }}
                >
                  + 新增脚注
                </button>
                <button
                  type="button"
                  data-testid="yudao-strip-add-endnote"
                  className="yudao-doc-mini-btn"
                  style={{ padding: '2px 7px', fontSize: 10.5 }}
                  onClick={() => {
                    commandService.syncExecuteCommand(InsertDocEndnoteCommand.id, {
                      unitId,
                      text: '参见文末附录说明。',
                    });
                    setFootnoteExpanded(true);
                  }}
                >
                  + 新增尾注
                </button>
              </div>
            )}
          </div>

          {footnoteExpanded && docNotes.length > 0 && (
            <div className="yudao-doc-footnote-items">
              {footnotes.map((fn) => (
                <div key={fn.id} className="yudao-doc-footnote-item">
                  <button
                    type="button"
                    title="点击跳转到正文上标位置"
                    onClick={() => jumpToDocOffset(fn.startIndex)}
                    style={{
                      border: 'none',
                      background: '#eff6ff',
                      color: '#2563eb',
                      fontWeight: 700,
                      borderRadius: 4,
                      padding: '1px 5px',
                      cursor: 'pointer',
                      fontSize: 12,
                    }}
                  >
                    {formatSuperscriptNumber(fn.number)}
                  </button>
                  <input
                    type="text"
                    readOnly={isReadonly}
                    value={fn.text}
                    onChange={(e) =>
                      commandService.syncExecuteCommand(UpdateDocNoteCommand.id, {
                        unitId,
                        noteId: fn.id,
                        text: e.target.value,
                      })
                    }
                    style={{
                      flex: 1,
                      border: '1px solid #e2e8f0',
                      borderRadius: 4,
                      padding: '2px 6px',
                      fontSize: 11.5,
                      color: '#1e293b',
                    }}
                  />
                  {!isReadonly && (
                    <button
                      type="button"
                      className="yudao-doc-mini-btn is-danger"
                      style={{ padding: '1px 5px', fontSize: 10 }}
                      onClick={() =>
                        commandService.syncExecuteCommand(DeleteDocNoteCommand.id, {
                          unitId,
                          noteId: fn.id,
                        })
                      }
                    >
                      x
                    </button>
                  )}
                </div>
              ))}
              {endnotes.map((en) => (
                <div key={en.id} className="yudao-doc-footnote-item">
                  <button
                    type="button"
                    title="点击跳转到正文尾注锚点"
                    onClick={() => jumpToDocOffset(en.startIndex)}
                    style={{
                      border: 'none',
                      background: '#f1f5f9',
                      color: '#334155',
                      fontWeight: 700,
                      borderRadius: 4,
                      padding: '1px 5px',
                      cursor: 'pointer',
                      fontSize: 11,
                    }}
                  >
                    [{toLowerRomanTag(en.number)}]
                  </button>
                  <input
                    type="text"
                    readOnly={isReadonly}
                    value={en.text}
                    onChange={(e) =>
                      commandService.syncExecuteCommand(UpdateDocNoteCommand.id, {
                        unitId,
                        noteId: en.id,
                        text: e.target.value,
                      })
                    }
                    style={{
                      flex: 1,
                      border: '1px solid #e2e8f0',
                      borderRadius: 4,
                      padding: '2px 6px',
                      fontSize: 11.5,
                      color: '#1e293b',
                    }}
                  />
                  {!isReadonly && (
                    <button
                      type="button"
                      className="yudao-doc-mini-btn is-danger"
                      style={{ padding: '1px 5px', fontSize: 10 }}
                      onClick={() =>
                        commandService.syncExecuteCommand(DeleteDocNoteCommand.id, {
                          unitId,
                          noteId: en.id,
                        })
                      }
                    >
                      x
                    </button>
                  )}
                </div>
              ))}
            </div>
          )}
        </div>
      )}
    </>
  );
};
