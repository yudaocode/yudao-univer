import { ICommandService } from '@univerjs/core';
import { useDependency } from '@univerjs/ui';
import {
  FindAndReplaceSlideTextCommand,
  findSlideDeckText,
  type ISlideFindMatch,
  ISlideSelectionService,
  type ISlideUnitData,
  SetActiveSlidePageCommand,
} from '@yudaocode/univer-slides';
import React, { useState } from 'react';
import { useActiveSlideUnit } from '../hooks/useActiveSlideUnit';

export interface ISlidesFindReplaceBarProps {
  unitId?: string;
  snapshot?: ISlideUnitData;
  initialQuery?: string;
  onClose?: () => void;
}

const TARGET_LABELS: Record<ISlideFindMatch['target'], string> = {
  element: '元素文本',
  tableCell: '表格单元格',
  smartArt: '智能图示',
  notes: '演讲者备注',
};

export const SlidesFindReplaceBar: React.FC<ISlidesFindReplaceBarProps> = (props) => {
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(ISlideSelectionService);
  const activeCtx = useActiveSlideUnit();

  const snapshot = props.snapshot ?? activeCtx.snapshot;
  const unitId = props.unitId ?? activeCtx.unit?.getUnitId() ?? snapshot?.id ?? '';

  const [findQuery, setFindQuery] = useState(props.initialQuery ?? '');
  const [replaceQuery, setReplaceQuery] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  const [wholeWord, setWholeWord] = useState(false);
  const [includeNotes, setIncludeNotes] = useState(true);
  const [activeMatchIdx, setActiveMatchIdx] = useState(0);

  if (!snapshot) return null;

  const matches: ISlideFindMatch[] = findQuery
    ? findSlideDeckText(snapshot, findQuery, {
        matchCase,
        wholeWord,
        includeNotes,
      })
    : [];

  const totalCount = matches.reduce((sum, item) => sum + item.count, 0);
  const safeMatchIdx = matches.length > 0 ? Math.min(activeMatchIdx, matches.length - 1) : 0;
  const currentMatch = matches[safeMatchIdx] ?? null;

  const focusMatchOnStage = (match: ISlideFindMatch | undefined) => {
    if (!match || !unitId) return;
    commandService.syncExecuteCommand(SetActiveSlidePageCommand.id, {
      unitId,
      slideId: match.slideId,
    });
    if (match.target === 'notes') {
      selectionService.selectElements([]);
      selectionService.setShowSpeakerNotes(true);
    } else if (match.groupId || match.elementId) {
      selectionService.selectElements([match.groupId ?? match.elementId!]);
    }
  };

  const handleJumpMatch = (delta: number) => {
    if (matches.length === 0) return;
    const nextIdx = (safeMatchIdx + delta + matches.length) % matches.length;
    setActiveMatchIdx(nextIdx);
    focusMatchOnStage(matches[nextIdx]);
  };

  const handleReplaceSingle = () => {
    if (!findQuery || !currentMatch || !unitId) return;
    focusMatchOnStage(currentMatch);
    commandService.syncExecuteCommand(FindAndReplaceSlideTextCommand.id, {
      unitId,
      findText: findQuery,
      replaceText: replaceQuery,
      matchCase,
      wholeWord,
      includeNotes,
      slideId: currentMatch.slideId,
      targetElementId: currentMatch.elementId,
      targetNotesOnly: currentMatch.target === 'notes',
      maxReplacements: 1,
    });
  };

  const handleReplaceAll = () => {
    if (!findQuery || totalCount === 0 || !unitId) return;
    commandService.syncExecuteCommand(FindAndReplaceSlideTextCommand.id, {
      unitId,
      findText: findQuery,
      replaceText: replaceQuery,
      matchCase,
      wholeWord,
      includeNotes,
    });
    setActiveMatchIdx(0);
  };

  const handleClose = () => {
    if (props.onClose) {
      props.onClose();
    } else {
      selectionService.setFindReplaceOpen(false);
    }
  };

  return (
    <div
      className="univer-slides-find-bar"
      role="search"
      aria-label="幻灯片查找与替换"
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.stopPropagation();
          handleClose();
        } else if (e.key === 'Enter' && !e.shiftKey) {
          e.preventDefault();
          handleJumpMatch(1);
        } else if (e.key === 'Enter' && e.shiftKey) {
          e.preventDefault();
          handleJumpMatch(-1);
        }
      }}
    >
      <div className="univer-slides-find-inputs">
        <div className="univer-slides-find-input-wrap">
          <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
            <circle cx="7" cy="7" r="4.5" strokeWidth="1.4" />
            <path d="M10.5 10.5L14 14" strokeWidth="1.4" strokeLinecap="round" />
          </svg>
          <input
            className="univer-slides-input"
            placeholder="查找幻灯片、表格、图示与备注..."
            value={findQuery}
            onChange={(e) => {
              setFindQuery(e.target.value);
              setActiveMatchIdx(0);
            }}
          />
        </div>

        <input
          className="univer-slides-input"
          placeholder="替换为..."
          value={replaceQuery}
          onChange={(e) => setReplaceQuery(e.target.value)}
        />
      </div>

      <div className="univer-slides-find-options">
        <label className="univer-slides-checkbox-label">
          <input
            type="checkbox"
            checked={matchCase}
            onChange={(e) => {
              setMatchCase(e.target.checked);
              setActiveMatchIdx(0);
            }}
          />
          <span>区分大小写</span>
        </label>

        <label className="univer-slides-checkbox-label">
          <input
            type="checkbox"
            checked={wholeWord}
            onChange={(e) => {
              setWholeWord(e.target.checked);
              setActiveMatchIdx(0);
            }}
          />
          <span>全字匹配</span>
        </label>

        <label className="univer-slides-checkbox-label">
          <input
            type="checkbox"
            checked={includeNotes}
            onChange={(e) => {
              setIncludeNotes(e.target.checked);
              setActiveMatchIdx(0);
            }}
          />
          <span>含备注</span>
        </label>
      </div>

      <div className="univer-slides-find-status">
        <span className="univer-slides-find-count">
          {matches.length > 0
            ? `第 ${safeMatchIdx + 1}/${matches.length} 项 (共 ${totalCount} 处)`
            : `匹配 ${totalCount} 处`}
        </span>
        {currentMatch && (
          <span className="univer-slides-badge is-accent" title={currentMatch.snippet}>
            第 {currentMatch.slideIndex + 1} 页 · {TARGET_LABELS[currentMatch.target]}
          </span>
        )}
      </div>

      <div className="univer-slides-find-actions">
        <button
          type="button"
          className="univer-slides-icon-btn"
          title="上一匹配项 (Shift+Enter)"
          disabled={matches.length === 0}
          onClick={() => handleJumpMatch(-1)}
        >
          <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
            <path d="M4 10L8 6L12 10" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
          </svg>
        </button>
        <button
          type="button"
          className="univer-slides-icon-btn"
          title="下一匹配项 (Enter)"
          disabled={matches.length === 0}
          onClick={() => handleJumpMatch(1)}
        >
          <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
            <path d="M4 6L8 10L12 6" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
          </svg>
        </button>

        <button
          type="button"
          className="univer-slides-mini-btn"
          disabled={!findQuery || !currentMatch}
          onClick={handleReplaceSingle}
        >
          替换
        </button>

        <button
          type="button"
          className="univer-slides-primary-btn"
          disabled={!findQuery || totalCount === 0}
          onClick={handleReplaceAll}
        >
          全部替换
        </button>

        <button
          type="button"
          className="univer-slides-icon-btn"
          title="关闭查找栏 (Esc)"
          onClick={handleClose}
        >
          <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
            <path d="M4 4L12 12M12 4L4 12" strokeWidth="1.5" strokeLinecap="round" />
          </svg>
        </button>
      </div>
    </div>
  );
};
