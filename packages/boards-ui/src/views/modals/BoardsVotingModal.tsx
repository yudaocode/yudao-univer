import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  type BoardUnitModel,
  CastBoardSessionVoteCommand,
  computeBoardVotingLeaderboard,
  EndBoardVotingSessionCommand,
  IBoardSelectionService,
  type IBoardStickyElement,
  isStickyMaskedForViewer,
  resolveStickyPalette,
  SetBoardViewportCommand,
  StartBoardVotingSessionCommand,
} from '@yudaocode/univer-boards';
import React, { useMemo, useState } from 'react';
import { of } from 'rxjs';
import { BoardTrophyRankIcon, BoardVoteThumbIcon } from '../../icons/board-icons';

export interface IBoardsVotingModalProps {
  forceOpen?: boolean;
}

const QUOTA_PRESETS = [3, 5, 10] as const;

export const BoardsVotingModal: React.FC<IBoardsVotingModalProps> = ({ forceOpen }) => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IBoardSelectionService);

  const isOpen = useObservable(
    selectionService.votingModalOpen$,
    selectionService.isVotingModalOpen()
  );
  const currentUserId = useObservable(
    selectionService.currentUserId$,
    selectionService.getCurrentUserId()
  );

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD),
    instanceService.getCurrentUnitOfType<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD),
    false,
    [instanceService]
  );

  const snapshot = useObservable(
    () => (unit ? unit.snapshotChanged$ : of(null)),
    unit ? unit.getSnapshot() : null,
    false,
    [unit]
  );

  const [sessionTitle, setSessionTitle] = useState('团队方案优先级投票');
  const [quota, setQuota] = useState<number>(5);
  const [targetFrameId, setTargetFrameId] = useState<string>('');
  const [allowMultiplePerSticky, setAllowMultiplePerSticky] = useState<boolean>(true);

  const currentSnap = snapshot ?? unit?.getSnapshot() ?? null;

  const leaderboard = useMemo(() => {
    if (!currentSnap) return [];
    const activeTargetFrame =
      currentSnap.votingSession?.targetFrameId || targetFrameId || undefined;
    return computeBoardVotingLeaderboard(currentSnap, {
      targetFrameId: activeTargetFrame,
    });
  }, [currentSnap, targetFrameId]);

  if ((!isOpen && !forceOpen) || !currentSnap || !unit) {
    return null;
  }

  const unitId = unit.getUnitId();
  const frames = unit.getFramesOrdered();
  const session = currentSnap.votingSession;
  const isActive = Boolean(session?.active);
  const myVotedIds = session?.votesByUser[currentUserId] ?? [];
  const remainingVotes = session
    ? Math.max(0, session.maxVotesPerUser - myVotedIds.length)
    : quota;
  const maxVoteCount = Math.max(1, ...leaderboard.map((item) => item.voteCount));
  const totalVotesCast = leaderboard.reduce((acc, item) => acc + item.voteCount, 0);

  const handleClose = () => {
    selectionService.setVotingModalOpen(false);
  };

  const handleStartSession = () => {
    commandService.syncExecuteCommand(StartBoardVotingSessionCommand.id, {
      unitId,
      title: sessionTitle.trim() || '团队方案优先级投票',
      maxVotesPerUser: quota,
      allowMultiplePerSticky,
      ...(targetFrameId ? { targetFrameId } : {}),
    });
  };

  const handleEndSession = () => {
    commandService.syncExecuteCommand(EndBoardVotingSessionCommand.id, { unitId });
  };

  const handleCastVote = (elementId: string, unvote = false) => {
    commandService.syncExecuteCommand(CastBoardSessionVoteCommand.id, {
      unitId,
      elementId,
      voterId: currentUserId,
      unvote,
    });
  };

  const handlePanToSticky = (elementId: string) => {
    const el = currentSnap.elements[elementId];
    if (!el) return;
    const stageW = 1080;
    const stageH = 680;
    const zoom = 1.05;
    const centerX = el.x + el.width / 2;
    const centerY = el.y + el.height / 2;
    const panX = Math.round(stageW / 2 - centerX * zoom);
    const panY = Math.round(stageH / 2 - centerY * zoom);

    commandService.syncExecuteCommand(SetBoardViewportCommand.id, {
      unitId,
      viewport: { panX, panY, zoom },
    });
    selectionService.selectElements([elementId]);
    selectionService.setVotingModalOpen(false);
  };

  return (
    <div
      className="yudao-boards-modal-backdrop"
      data-testid="boards-voting-modal"
      onClick={handleClose}
    >
      <div
        className="yudao-boards-voting-dialog"
        onClick={(e) => e.stopPropagation()}
      >
        <header className="yudao-boards-mermaid-header">
          <div className="yudao-boards-mermaid-title">
            <BoardTrophyRankIcon />
            <span>会议限额投票与得票排行榜汇总面板</span>
          </div>
          <button
            type="button"
            className="yudao-boards-btn-ghost"
            onClick={handleClose}
          >
            关闭
          </button>
        </header>

        <div className="yudao-boards-voting-config-bar">
          {!isActive ? (
            <div className="yudao-boards-voting-setup-row">
              <label className="yudao-boards-voting-field">
                <span>议题名称</span>
                <input
                  type="text"
                  value={sessionTitle}
                  onChange={(e) => setSessionTitle(e.target.value)}
                  placeholder="输入本轮投票主题"
                />
              </label>

              <div className="yudao-boards-voting-field">
                <span>每人票数上限</span>
                <div className="yudao-boards-quota-pills">
                  {QUOTA_PRESETS.map((n) => (
                    <button
                      key={n}
                      type="button"
                      data-testid={`voting-quota-${n}`}
                      className={`yudao-boards-preset-pill ${quota === n ? 'is-selected' : ''}`}
                      onClick={() => setQuota(n)}
                    >
                      {n} 票
                    </button>
                  ))}
                </div>
              </div>

              <label className="yudao-boards-voting-field">
                <span>限定画框</span>
                <select
                  value={targetFrameId}
                  onChange={(e) => setTargetFrameId(e.target.value)}
                  data-testid="voting-target-frame"
                >
                  <option value="">全部画布便签</option>
                  {frames.map((f) => (
                    <option key={f.id} value={f.id}>
                      {f.title}
                    </option>
                  ))}
                </select>
              </label>

              <label className="yudao-boards-checkbox-label">
                <input
                  type="checkbox"
                  checked={allowMultiplePerSticky}
                  onChange={(e) => setAllowMultiplePerSticky(e.target.checked)}
                />
                <span>单张可投多票</span>
              </label>

              <button
                type="button"
                className="yudao-boards-btn-primary"
                data-testid="voting-start-btn"
                onClick={handleStartSession}
              >
                开启限额投票 ({quota} 票/人)
              </button>
            </div>
          ) : (
            <div className="yudao-boards-voting-active-banner" data-testid="voting-active-banner">
              <div className="yudao-boards-voting-active-info">
                <BoardVoteThumbIcon />
                <strong>{session?.title}</strong>
                <span className="yudao-boards-quota-badge" data-testid="voting-remaining-badge">
                  剩余可投 {remainingVotes} / {session?.maxVotesPerUser} 票
                </span>
                {session?.targetFrameId && currentSnap.elements[session.targetFrameId] && (
                  <span className="yudao-boards-tag">
                    限定画框：
                    {(currentSnap.elements[session.targetFrameId] as { title?: string }).title}
                  </span>
                )}
              </div>
              <button
                type="button"
                className="yudao-boards-btn-ghost is-danger-outline"
                data-testid="voting-end-btn"
                onClick={handleEndSession}
              >
                结束本轮投票并定榜
              </button>
            </div>
          )}
        </div>

        <div className="yudao-boards-voting-leaderboard" data-testid="boards-voting-leaderboard">
          <div className="yudao-boards-pane-toolbar">
            <span>得票排行榜汇总面板（共 {leaderboard.length} 张候选便签）</span>
            <span>累计总票数：{totalVotesCast} 票</span>
          </div>

          {leaderboard.length === 0 ? (
            <div className="yudao-boards-hint-box" style={{ margin: 16 }}>
              当前范围内暂无便签，请先在画布中创建讨论便签。
            </div>
          ) : (
            <div className="yudao-boards-rank-list">
              {leaderboard.map((entry) => {
                const pal = resolveStickyPalette(entry.color);
                const rawSticky = currentSnap.elements[entry.elementId] as
                  | IBoardStickyElement
                  | undefined;
                const masked = rawSticky
                  ? isStickyMaskedForViewer(rawSticky, currentSnap.brainstorm, currentUserId)
                  : false;
                const displayText = masked ? '思考输入中 · 待揭示' : entry.text;
                const barWidthPct =
                  entry.voteCount > 0
                    ? Math.max(6, Math.round((entry.voteCount / maxVoteCount) * 100))
                    : 0;
                const myCountOnSticky = myVotedIds.filter((id) => id === entry.elementId).length;

                return (
                  <div
                    key={entry.elementId}
                    className={`yudao-boards-rank-row ${entry.rank <= 3 && entry.voteCount > 0 ? 'is-top-rank' : ''}`}
                    data-testid={`voting-rank-row-${entry.elementId}`}
                  >
                    <div className={`yudao-boards-rank-num is-rank-${Math.min(4, entry.rank)}`}>
                      #{entry.rank}
                    </div>
                    <span
                      className="yudao-boards-rank-swatch"
                      style={{ backgroundColor: pal.fill, borderColor: pal.border }}
                    />
                    <div className="yudao-boards-rank-main">
                      <div className="yudao-boards-rank-title-line">
                        <span className="yudao-boards-rank-text">{displayText}</span>
                        {entry.frameTitle && (
                          <span className="yudao-boards-rank-frame-tag">{entry.frameTitle}</span>
                        )}
                      </div>
                      <div className="yudao-boards-rank-bar-track">
                        <div
                          className="yudao-boards-rank-bar-fill"
                          style={{ width: `${barWidthPct}%` }}
                        />
                      </div>
                    </div>

                    <div className="yudao-boards-rank-score">
                      <strong>{entry.voteCount}</strong>
                      <span>票</span>
                    </div>

                    <div className="yudao-boards-rank-actions">
                      {isActive && (
                        <>
                          <button
                            type="button"
                            className="yudao-boards-mini-btn is-primary"
                            disabled={remainingVotes <= 0}
                            data-testid={`voting-cast-${entry.elementId}`}
                            onClick={() => handleCastVote(entry.elementId, false)}
                          >
                            +1 投票
                          </button>
                          {myCountOnSticky > 0 && (
                            <button
                              type="button"
                              className="yudao-boards-mini-btn"
                              data-testid={`voting-unvote-${entry.elementId}`}
                              onClick={() => handleCastVote(entry.elementId, true)}
                            >
                              撤回 ({myCountOnSticky})
                            </button>
                          )}
                        </>
                      )}
                      <button
                        type="button"
                        className="yudao-boards-mini-btn"
                        data-testid={`voting-pan-${entry.elementId}`}
                        onClick={() => handlePanToSticky(entry.elementId)}
                      >
                        定位便签
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
