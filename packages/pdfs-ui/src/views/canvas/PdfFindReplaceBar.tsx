import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  FindAndReplacePdfTextCommand,
  type IPdfRichTextSpan,
  IPdfSelectionService,
  type IPdfUnitData,
  PdfElementType,
  type PdfUnitModel,
  ReplacePdfNativeTextCommand,
  UpdatePdfElementsCommand,
} from '@yudaocode/univer-pdfs';
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { of } from 'rxjs';
import { UiSearchReplaceIcon } from '../../icons/pdf-icons';
import {
  SelectActivePdfPageOperation,
  TogglePdfFindReplaceOperation,
} from '../../operations/pdf-ui.operation';
import { IPdfsUIFeatureService } from '../../services/pdfs-ui-feature.service';

export interface IPdfFindMatchItem {
  key: string;
  kind: 'element' | 'nativeSpan';
  pageId: string;
  pageIndex: number;
  id: string;
  occurrenceIndex: number;
  matchedText: string;
  left: number;
  top: number;
  width: number;
  height: number;
  replaceable: boolean;
}

function escapeRegExpLiteral(raw: string): string {
  return raw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function replaceNthMatch(
  source: string,
  query: string,
  matchCase: boolean,
  nthIndex: number,
  replacement: string
): string {
  if (!query) return source;
  const re = new RegExp(escapeRegExpLiteral(query), matchCase ? 'g' : 'gi');
  let seen = 0;
  return source.replace(re, (matched) => {
    if (seen === nthIndex) {
      seen++;
      return replacement;
    }
    seen++;
    return matched;
  });
}

export function collectPdfFindMatches(
  snapshot: IPdfUnitData | null | undefined,
  query: string,
  matchCase: boolean
): IPdfFindMatchItem[] {
  if (!snapshot || !query) return [];

  const flags = matchCase ? 'g' : 'gi';
  const re = new RegExp(escapeRegExpLiteral(query), flags);
  const layers = snapshot.layers ?? [];
  const hiddenLayerIds = new Set(layers.filter((l) => l.visible === false).map((l) => l.id));
  const lockedLayerIds = new Set(layers.filter((l) => l.locked).map((l) => l.id));
  const suppressedIds = new Set(snapshot.editState.suppressedSourceIds ?? []);
  const nativeMap =
    snapshot.metadata?.nativeTextSpansByPage ?? snapshot.editState.nativeTextSpansByPage ?? {};

  const results: IPdfFindMatchItem[] = [];

  snapshot.document.pageOrder.forEach((pageId, pageIndex) => {
    const pageEls = snapshot.editState.elementsByPage[pageId] ?? {};
    const order = snapshot.editState.elementOrderByPage[pageId] ?? Object.keys(pageEls);

    for (const elId of order) {
      const el = pageEls[elId];
      if (!el || el.hidden || (el.layerId && hiddenLayerIds.has(el.layerId))) continue;
      const isLocked = Boolean(el.locked || (el.layerId && lockedLayerIds.has(el.layerId)));

      let searchableText = '';
      let canReplaceElement = false;
      if (el.type === PdfElementType.TEXT) {
        searchableText = el.content ?? '';
        canReplaceElement = !isLocked;
      } else if (el.type === PdfElementType.LIST) {
        searchableText = (el.items ?? []).join('\n');
      } else if (el.type === PdfElementType.CHECKBOX) {
        searchableText = el.label ?? '';
      } else if (el.type === PdfElementType.STAMP) {
        searchableText = `${el.primaryText ?? ''} ${el.secondaryText ?? ''}`;
      } else if (el.type === PdfElementType.TABLE) {
        const headers = (el.columns ?? []).map((c) => c.header).join(' ');
        const cells = (el.rows ?? []).map((r) => r.join(' ')).join(' ');
        searchableText = `${headers} ${cells}`;
      }

      if (!searchableText) continue;
      re.lastIndex = 0;
      let m: RegExpExecArray | null;
      let occIdx = 0;
      while ((m = re.exec(searchableText)) !== null) {
        results.push({
          key: `el:${pageId}:${el.id}:${occIdx}`,
          kind: 'element',
          pageId,
          pageIndex,
          id: el.id,
          occurrenceIndex: occIdx,
          matchedText: m[0],
          left: el.transform.left,
          top: el.transform.top,
          width: el.transform.width,
          height: el.transform.height,
          replaceable: canReplaceElement,
        });
        occIdx++;
        if (m[0].length === 0) break;
      }
    }

    const pageSpans = nativeMap[pageId] ?? [];
    for (const span of pageSpans) {
      if (span.suppressed || suppressedIds.has(span.id) || !span.text) continue;
      re.lastIndex = 0;
      let m: RegExpExecArray | null;
      let occIdx = 0;
      while ((m = re.exec(span.text)) !== null) {
        results.push({
          key: `span:${pageId}:${span.id}:${occIdx}`,
          kind: 'nativeSpan',
          pageId,
          pageIndex,
          id: span.id,
          occurrenceIndex: occIdx,
          matchedText: m[0],
          left: span.left,
          top: span.top,
          width: span.width,
          height: span.height,
          replaceable: true,
        });
        occIdx++;
        if (m[0].length === 0) break;
      }
    }
  });

  return results;
}

export interface IPdfFindReplaceBarProps {
  defaultExpandReplace?: boolean;
}

export const PdfFindReplaceBar: React.FC<IPdfFindReplaceBarProps> = ({
  defaultExpandReplace = false,
}) => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IPdfSelectionService);
  const featureService = useDependency(IPdfsUIFeatureService);

  const features = useObservable(featureService.features$, featureService.getFeatures());
  const editorEnabled = useObservable(featureService.editorEnabled$, featureService.isEditorEnabled());
  const open = useObservable(selectionService.findReplaceOpen$, selectionService.getFindReplaceOpen());
  const selState = useObservable(selectionService.state$, selectionService.getState());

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

  const [query, setQuery] = useState('');
  const [replacement, setReplacement] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  const [showReplace, setShowReplace] = useState(defaultExpandReplace);
  const [activeIndex, setActiveIndex] = useState(0);
  const [statusFeedback, setStatusFeedback] = useState('');
  const searchInputRef = useRef<HTMLInputElement | null>(null);

  const currentSnapshot = snapshot ?? unit?.getSnapshot() ?? null;

  useEffect(() => {
    if (open) {
      searchInputRef.current?.focus();
    }
  }, [open]);

  const matches = useMemo(
    () => collectPdfFindMatches(currentSnapshot, query, matchCase),
    [currentSnapshot, currentSnapshot?.rev, query, matchCase]
  );

  const clampedIndex = matches.length > 0 ? Math.min(activeIndex, matches.length - 1) : 0;
  const currentMatch = matches[clampedIndex] ?? null;

  const focusMatchOnCanvas = useCallback(
    (target: IPdfFindMatchItem | null, navigatePage: boolean) => {
      if (!target) {
        selectionService.setSearchHighlight(null);
        return;
      }
      if (navigatePage) {
        const curPageId = selState.activePageId ?? currentSnapshot?.document.pageOrder[0];
        if (curPageId !== target.pageId) {
          void commandService.executeCommand(SelectActivePdfPageOperation.id, {
            pageId: target.pageId,
            topPt: Math.max(0, target.top - 48),
          });
        } else {
          selectionService.requestScrollToTopPt(Math.max(0, target.top - 48), target.pageId);
        }
        if (target.kind === 'element' && editorEnabled) {
          selectionService.selectElements([target.id]);
        }
      }
      selectionService.setSearchHighlight({
        pageId: target.pageId,
        left: target.left,
        top: target.top,
        width: target.width,
        height: target.height,
        elementId: target.kind === 'element' ? target.id : undefined,
        spanId: target.kind === 'nativeSpan' ? target.id : undefined,
        query,
      });
    },
    [commandService, currentSnapshot, editorEnabled, query, selState.activePageId, selectionService]
  );

  useEffect(() => {
    if (!open || !query || matches.length === 0) {
      selectionService.setSearchHighlight(null);
      return;
    }
    const match = matches[Math.min(activeIndex, matches.length - 1)] ?? null;
    focusMatchOnCanvas(match, false);
  }, [open, query, matches, activeIndex, focusMatchOnCanvas, selectionService]);

  if (!open || !features.findReplace || !currentSnapshot || !unit) {
    return null;
  }

  const handleStepMatch = (delta: -1 | 1) => {
    if (matches.length === 0) return;
    const nextIdx = (clampedIndex + delta + matches.length) % matches.length;
    setActiveIndex(nextIdx);
    setStatusFeedback('');
    focusMatchOnCanvas(matches[nextIdx], true);
  };

  const handleReplaceCurrent = () => {
    if (!editorEnabled || !currentMatch || !query) return;

    if (currentMatch.kind === 'element') {
      const el = unit.getElement(currentMatch.pageId, currentMatch.id);
      if (!el || el.type !== PdfElementType.TEXT || unit.isElementLocked(el)) {
        setStatusFeedback('当前匹配项处于锁定或只读状态，无法单个替换');
        return;
      }
      const nextContent = replaceNthMatch(
        el.content,
        query,
        matchCase,
        currentMatch.occurrenceIndex,
        replacement
      );
      let nextRichSpans: IPdfRichTextSpan[] | undefined;
      if (el.richSpans?.length) {
        let remaining = currentMatch.occurrenceIndex;
        const re = new RegExp(escapeRegExpLiteral(query), matchCase ? 'g' : 'gi');
        nextRichSpans = el.richSpans.map((sp) => {
          const hits = sp.text.match(re) ?? [];
          if (remaining >= 0 && remaining < hits.length) {
            const targetInSpan = remaining;
            remaining = -1;
            return {
              ...sp,
              text: replaceNthMatch(sp.text, query, matchCase, targetInSpan, replacement),
            };
          }
          if (remaining >= 0) {
            remaining -= hits.length;
          }
          return sp;
        });
      }

      commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
        unitId: unit.getUnitId(),
        pageId: currentMatch.pageId,
        updates: [
          {
            id: el.id,
            patch: {
              content: nextContent,
              ...(nextRichSpans ? { richSpans: nextRichSpans } : {}),
            } as any,
          },
        ],
      });
      setStatusFeedback('已替换当前匹配处');
    } else if (currentMatch.kind === 'nativeSpan') {
      const spansMap =
        currentSnapshot.metadata?.nativeTextSpansByPage ??
        currentSnapshot.editState.nativeTextSpansByPage ??
        {};
      const targetSpan = (spansMap[currentMatch.pageId] ?? []).find((s) => s.id === currentMatch.id);
      if (!targetSpan) return;
      const updatedText = replaceNthMatch(
        targetSpan.text,
        query,
        matchCase,
        currentMatch.occurrenceIndex,
        replacement
      );
      commandService.syncExecuteCommand(ReplacePdfNativeTextCommand.id, {
        unitId: unit.getUnitId(),
        spanId: targetSpan.id,
        newText: updatedText,
      });
      setStatusFeedback('已替换当前底稿原生文本（可撤销）');
    }
  };

  const handleReplaceAll = () => {
    if (!editorEnabled || !query) return;
    let replacedCount = 0;
    commandService.syncExecuteCommand(FindAndReplacePdfTextCommand.id, {
      unitId: unit.getUnitId(),
      query,
      replacement,
      matchCase,
      includeNativeText: true,
      onResult: (count: number) => {
        replacedCount = count;
      },
    });
    setActiveIndex(0);
    setStatusFeedback(
      replacedCount > 0 ? `已全部替换 ${replacedCount} 处` : '未找到可替换内容'
    );
  };

  const counterText = !query
    ? '输入词条检索'
    : matches.length > 0
      ? `第 ${clampedIndex + 1} / ${matches.length} 处`
      : '第 0 / 0 处';

  return (
    <div
      className="univer-pdf-find-replace-bar"
      data-testid="pdf-find-replace-bar"
      onPointerDown={(e) => e.stopPropagation()}
    >
      <div className="univer-pdf-find-row">
        {editorEnabled && (
          <button
            type="button"
            data-testid="pdf-find-toggle-replace-row"
            className="univer-pdf-find-icon-btn"
            title={showReplace ? '收起替换栏' : '展开替换栏'}
            onClick={() => setShowReplace((v) => !v)}
          >
            {showReplace ? '▾' : '▸'}
          </button>
        )}
        <UiSearchReplaceIcon style={{ color: '#4E5565' }} />
        <input
          ref={searchInputRef}
          type="text"
          data-testid="pdf-find-input"
          className="univer-pdf-find-input"
          placeholder="查找文本 (Ctrl+F)..."
          value={query}
          onChange={(e) => {
            setQuery(e.target.value);
            setActiveIndex(0);
            setStatusFeedback('');
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              handleStepMatch(e.shiftKey ? -1 : 1);
            } else if (e.key === 'Escape') {
              e.preventDefault();
              void commandService.executeCommand(TogglePdfFindReplaceOperation.id, { open: false });
            }
          }}
        />
        <button
          type="button"
          data-testid="pdf-find-case-toggle"
          aria-pressed={matchCase}
          className={`univer-pdf-find-icon-btn ${matchCase ? 'is-active' : ''}`}
          title="区分大小写 (Aa)"
          onClick={() => {
            setMatchCase((v) => !v);
            setActiveIndex(0);
          }}
        >
          Aa
        </button>
        <span className="univer-pdf-find-counter" data-testid="pdf-find-counter">
          {counterText}
        </span>
        <button
          type="button"
          data-testid="pdf-find-prev"
          className="univer-pdf-find-icon-btn"
          disabled={matches.length === 0}
          title="上一处 (Shift+Enter)"
          onClick={() => handleStepMatch(-1)}
        >
          ↑
        </button>
        <button
          type="button"
          data-testid="pdf-find-next"
          className="univer-pdf-find-icon-btn"
          disabled={matches.length === 0}
          title="下一处 (Enter)"
          onClick={() => handleStepMatch(1)}
        >
          ↓
        </button>
        <button
          type="button"
          data-testid="pdf-find-close"
          className="univer-pdf-find-icon-btn"
          title="关闭查找栏 (Esc)"
          onClick={() =>
            void commandService.executeCommand(TogglePdfFindReplaceOperation.id, { open: false })
          }
        >
          ×
        </button>
      </div>

      {editorEnabled && showReplace && (
        <div className="univer-pdf-replace-row" data-testid="pdf-replace-row">
          <input
            type="text"
            data-testid="pdf-replace-input"
            className="univer-pdf-find-input"
            placeholder="替换为..."
            value={replacement}
            onChange={(e) => setReplacement(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                handleReplaceCurrent();
              } else if (e.key === 'Escape') {
                e.preventDefault();
                void commandService.executeCommand(TogglePdfFindReplaceOperation.id, { open: false });
              }
            }}
          />
          <button
            type="button"
            data-testid="pdf-replace-one"
            className="univer-pdf-mini-btn"
            disabled={!query || !currentMatch || !currentMatch.replaceable}
            onClick={handleReplaceCurrent}
          >
            替换
          </button>
          <button
            type="button"
            data-testid="pdf-replace-all"
            className="univer-pdf-mini-btn is-soft-primary"
            disabled={!query || matches.length === 0}
            onClick={handleReplaceAll}
          >
            全部替换
          </button>
        </div>
      )}

      {statusFeedback && (
        <div className="univer-pdf-find-feedback" data-testid="pdf-find-feedback">
          {statusFeedback}
        </div>
      )}
    </div>
  );
};
