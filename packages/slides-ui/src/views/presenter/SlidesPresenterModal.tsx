import { useDependency } from '@univerjs/ui';
import {
  type ISlidePage,
  ISlideSelectionService,
  type ISlideUnitData,
  renderSlidePageToSvg,
  type SlidePresenterMode,
} from '@yudaocode/univer-slides';
import React, { useCallback, useEffect, useRef, useState } from 'react';
import { useActiveSlideUnit } from '../hooks/useActiveSlideUnit';

export interface ISlidesPresenterViewProps {
  snapshot?: ISlideUnitData;
  initialMode?: SlidePresenterMode;
  initialIndex?: number;
  onExit?: () => void;
}

interface IInkStroke {
  color: string;
  points: Array<{ x: number; y: number }>;
}

function formatElapsed(seconds: number): string {
  const hrs = Math.floor(seconds / 3600);
  const mins = Math.floor((seconds % 3600) / 60);
  const secs = seconds % 60;
  return [hrs, mins, secs].map((n) => String(n).padStart(2, '0')).join(':');
}

export const SlidesPresenterModal: React.FC<ISlidesPresenterViewProps> = (props) => {
  const selectionService = useDependency(ISlideSelectionService);
  const ctx = useActiveSlideUnit();

  const snapshot = props.snapshot ?? ctx.snapshot;
  const isOpen = Boolean(props.snapshot || ctx.selection.presenterOpen);
  const mode = props.initialMode ?? ctx.selection.presenterMode;

  const [slideIdx, setSlideIdx] = useState<number>(
    props.initialIndex ?? ctx.selection.presenterSlideIndex ?? 0
  );
  const [animStep, setAnimStep] = useState<number>(999);
  const [notesFontSize, setNotesFontSize] = useState<number>(16);
  const [elapsedSec, setElapsedSec] = useState<number>(0);
  const [timerPaused, setTimerPaused] = useState<boolean>(false);
  const [toolMode, setToolMode] = useState<'pointer' | 'laser' | 'pen'>('pointer');
  const [penColor, setPenColor] = useState<string>('#ef4444');
  const [laserTrail, setLaserTrail] = useState<Array<{ x: number; y: number }>>([]);
  const [inkBySlide, setInkBySlide] = useState<Record<string, IInkStroke[]>>({});
  const [jumpGridOpen, setJumpGridOpen] = useState<boolean>(false);

  const drawingStrokeRef = useRef<IInkStroke | null>(null);
  const stageBoxRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    setSlideIdx(props.initialIndex ?? ctx.selection.presenterSlideIndex ?? 0);
  }, [props.initialIndex, ctx.selection.presenterSlideIndex]);

  const visibleSlides: ISlidePage[] = snapshot
    ? snapshot.slideOrder
        .map((id) => snapshot.slides[id])
        .filter((s): s is ISlidePage => Boolean(s && !s.hidden))
    : [];
  const effectiveSlides =
    visibleSlides.length > 0
      ? visibleSlides
      : snapshot && snapshot.slideOrder[0] && snapshot.slides[snapshot.slideOrder[0]]
        ? [snapshot.slides[snapshot.slideOrder[0]]]
        : [];

  const clampedIdx = Math.max(0, Math.min(effectiveSlides.length - 1, slideIdx));
  const currentSlide = effectiveSlides[clampedIdx] ?? null;
  const nextSlide = effectiveSlides[clampedIdx + 1] ?? null;
  const clickAnimations = (currentSlide?.animations ?? []).filter((a) => a.trigger === 'onClick');

  const handleClose = useCallback(() => {
    if (props.onExit) props.onExit();
    else selectionService.closePresenter();
  }, [props, selectionService]);

  const goNext = useCallback(() => {
    if (animStep < clickAnimations.length) {
      setAnimStep((s) => s + 1);
      return;
    }
    if (clampedIdx < effectiveSlides.length - 1) {
      const nextIndex = clampedIdx + 1;
      const nextTarget = effectiveSlides[nextIndex];
      const nextClickCount = (nextTarget?.animations ?? []).filter(
        (a) => a.trigger === 'onClick'
      ).length;
      setSlideIdx(nextIndex);
      selectionService.setPresenterSlideIndex(nextIndex);
      setAnimStep(nextClickCount > 0 ? 0 : 999);
    }
  }, [animStep, clickAnimations.length, clampedIdx, effectiveSlides, selectionService]);

  const goPrev = useCallback(() => {
    if (clampedIdx > 0) {
      const prevIndex = clampedIdx - 1;
      setSlideIdx(prevIndex);
      selectionService.setPresenterSlideIndex(prevIndex);
      setAnimStep(999);
    }
  }, [clampedIdx, selectionService]);

  // Live Elapsed Timer
  useEffect(() => {
    if (!isOpen || timerPaused) return;
    const timer = setInterval(() => {
      setElapsedSec((s) => s + 1);
    }, 1000);
    return () => clearInterval(timer);
  }, [isOpen, timerPaused]);

  // Auto-advance slide when `transition.advanceAfterMs` is set
  useEffect(() => {
    const advMs = currentSlide?.transition?.advanceAfterMs;
    if (!isOpen || timerPaused || !advMs || advMs <= 0) return;
    const t = setTimeout(() => {
      goNext();
    }, advMs);
    return () => clearTimeout(t);
  }, [isOpen, timerPaused, currentSlide?.id, currentSlide?.transition?.advanceAfterMs, goNext]);

  // Keyboard shortcuts (`ArrowRight`, `Space`, `ArrowLeft`, `Escape`)
  useEffect(() => {
    if (!isOpen || typeof window === 'undefined') return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        handleClose();
      } else if (e.key === 'ArrowRight' || e.key === 'ArrowDown' || e.key === ' ' || e.key === 'PageDown') {
        e.preventDefault();
        goNext();
      } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp' || e.key === 'PageUp') {
        e.preventDefault();
        goPrev();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isOpen, handleClose, goNext, goPrev]);

  if (!isOpen || !snapshot || !currentSlide) return null;

  // Build visible slide preview respecting step-by-step entrance animations
  const hiddenByAnimIds = new Set(
    clickAnimations
      .slice(animStep)
      .filter((a) => a.category === 'entrance')
      .map((a) => a.elementId)
  );
  const filteredSlide: ISlidePage =
    hiddenByAnimIds.size > 0
      ? {
          ...currentSlide,
          elementOrder: currentSlide.elementOrder.filter((id) => !hiddenByAnimIds.has(id)),
        }
      : currentSlide;

  const currentSvg = renderSlidePageToSvg(filteredSlide, snapshot, clampedIdx + 1);
  const nextSvg = nextSlide ? renderSlidePageToSvg(nextSlide, snapshot, clampedIdx + 2) : null;
  const transitionType = currentSlide.transition?.type ?? 'fade';
  const currentStrokes = inkBySlide[currentSlide.id] ?? [];

  const getNormalizedCoords = (e: React.MouseEvent): { x: number; y: number } | null => {
    if (!stageBoxRef.current) return null;
    const r = stageBoxRef.current.getBoundingClientRect();
    if (r.width <= 0 || r.height <= 0) return null;
    return {
      x: ((e.clientX - r.left) / r.width) * 1000,
      y: ((e.clientY - r.top) / r.height) * 562.5,
    };
  };

  const handleStageMouseMove = (e: React.MouseEvent) => {
    const pt = getNormalizedCoords(e);
    if (!pt) return;
    if (toolMode === 'laser') {
      setLaserTrail((prev) => [...prev.slice(-10), pt]);
    } else if (toolMode === 'pen' && drawingStrokeRef.current) {
      drawingStrokeRef.current.points.push(pt);
      setInkBySlide((prev) => ({
        ...prev,
        [currentSlide.id]: [...(prev[currentSlide.id] ?? []).slice(0, -1), { ...drawingStrokeRef.current! }],
      }));
    }
  };

  const handleStageMouseDown = (e: React.MouseEvent) => {
    if (toolMode === 'pen') {
      const pt = getNormalizedCoords(e);
      if (!pt) return;
      const stroke: IInkStroke = { color: penColor, points: [pt] };
      drawingStrokeRef.current = stroke;
      setInkBySlide((prev) => ({
        ...prev,
        [currentSlide.id]: [...(prev[currentSlide.id] ?? []), stroke],
      }));
    } else if (toolMode === 'pointer') {
      goNext();
    }
  };

  const handleStageMouseUp = () => {
    drawingStrokeRef.current = null;
  };

  return (
    <div className="univer-slides-presenter-overlay" role="dialog" aria-label="幻灯片演示视图">
      {/* Top Presenter Control Bar */}
      <div className="univer-slides-presenter-topbar">
        <div className="univer-slides-presenter-left">
          <span className="univer-slides-presenter-title">{snapshot.name}</span>
          <span className="univer-slides-presenter-counter">
            第 {clampedIdx + 1} / {effectiveSlides.length} 页
          </span>

          {/* Elapsed Timer */}
          <div className="univer-slides-timer-pill">
            <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor">
              <circle cx="8" cy="8.5" r="5.5" strokeWidth="1.35" />
              <path d="M8 5.5V8.5L10 10M6 1.8H10" strokeWidth="1.35" strokeLinecap="round" />
            </svg>
            <span className="univer-slides-timer-digits">{formatElapsed(elapsedSec)}</span>
            <button
              type="button"
              className="univer-slides-presenter-btn"
              onClick={() => setTimerPaused((p) => !p)}
            >
              {timerPaused ? '继续' : '暂停'}
            </button>
            <button
              type="button"
              className="univer-slides-presenter-btn"
              onClick={() => setElapsedSec(0)}
            >
              重置
            </button>
          </div>
        </div>

        <div className="univer-slides-presenter-tools">
          <button
            type="button"
            className={`univer-slides-presenter-btn${mode === 'presenter' ? ' is-active' : ''}`}
            onClick={() =>
              selectionService.openPresenter(
                mode === 'presenter' ? 'fullscreen' : 'presenter',
                clampedIdx
              )
            }
          >
            {mode === 'presenter' ? '切换纯全屏放映' : '切换演讲者双屏视图'}
          </button>

          <button
            type="button"
            className={`univer-slides-presenter-btn${toolMode === 'laser' ? ' is-laser' : ''}`}
            onClick={() => {
              setToolMode(toolMode === 'laser' ? 'pointer' : 'laser');
              setLaserTrail([]);
            }}
          >
            <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
              <circle cx="8" cy="8" r="2.5" fill="#ef4444" stroke="none" />
              <circle cx="8" cy="8" r="5.5" stroke="#ef4444" strokeWidth="1.2" strokeDasharray="2 2" />
            </svg>
            <span>激光笔</span>
          </button>

          <button
            type="button"
            className={`univer-slides-presenter-btn${toolMode === 'pen' ? ' is-active' : ''}`}
            onClick={() => setToolMode(toolMode === 'pen' ? 'pointer' : 'pen')}
          >
            <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
              <path d="M11 2.5L13.5 5L5.5 13L2.5 13.8L3.3 10.8L11 2.5Z" strokeWidth="1.3" />
            </svg>
            <span>画笔批注</span>
          </button>

          {toolMode === 'pen' && (
            <div className="univer-slides-pen-colors">
              {['#ef4444', '#facc15', '#38bdf8', '#34d399'].map((c) => (
                <button
                  key={c}
                  type="button"
                  className={`univer-slides-color-dot${penColor === c ? ' is-active' : ''}`}
                  style={{ backgroundColor: c }}
                  onClick={() => setPenColor(c)}
                />
              ))}
              <button
                type="button"
                className="univer-slides-presenter-btn"
                onClick={() =>
                  setInkBySlide((prev) => ({
                    ...prev,
                    [currentSlide.id]: [],
                  }))
                }
              >
                清屏
              </button>
            </div>
          )}

          <button
            type="button"
            className="univer-slides-presenter-btn"
            onClick={() => setJumpGridOpen((v) => !v)}
          >
            页面总览
          </button>

          <button type="button" className="univer-slides-presenter-exit" onClick={handleClose}>
            结束放映 (Esc)
          </button>
        </div>
      </div>

      {/* Main Presenter Body */}
      <div className={`univer-slides-presenter-main is-${mode}`}>
        <div className="univer-slides-presenter-stage-col">
          <div
            ref={stageBoxRef}
            key={`${currentSlide.id}-${transitionType}`}
            className={`univer-slides-presenter-stage anim-transition-${transitionType}`}
            style={{
              aspectRatio: `${snapshot.slideSize.widthPt} / ${snapshot.slideSize.heightPt}`,
              cursor: toolMode === 'laser' ? 'none' : toolMode === 'pen' ? 'crosshair' : 'pointer',
            }}
            onMouseMove={handleStageMouseMove}
            onMouseDown={handleStageMouseDown}
            onMouseUp={handleStageMouseUp}
            onMouseLeave={() => {
              setLaserTrail([]);
              handleStageMouseUp();
            }}
          >
            <div
              className="univer-slides-presenter-svg-wrap"
              dangerouslySetInnerHTML={{ __html: currentSvg }}
            />

            {/* Live Ink & Laser Pointer SVG Overlay */}
            <svg
              className="univer-slides-ink-overlay"
              viewBox="0 0 1000 562.5"
              preserveAspectRatio="none"
            >
              {currentStrokes.map((st, idx) => (
                <polyline
                  key={idx}
                  fill="none"
                  stroke={st.color}
                  strokeWidth={4}
                  strokeLinecap="round"
                  strokeLinejoin="round"
                  points={st.points.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ')}
                />
              ))}

              {toolMode === 'laser' && laserTrail.length > 0 && (
                <>
                  {laserTrail.length > 1 && (
                    <polyline
                      fill="none"
                      stroke="rgba(239, 68, 68, 0.55)"
                      strokeWidth={3.5}
                      strokeLinecap="round"
                      points={laserTrail.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ')}
                    />
                  )}
                  <circle
                    cx={laserTrail[laserTrail.length - 1].x}
                    cy={laserTrail[laserTrail.length - 1].y}
                    r={9}
                    fill="rgba(239, 68, 68, 0.32)"
                  />
                  <circle
                    cx={laserTrail[laserTrail.length - 1].x}
                    cy={laserTrail[laserTrail.length - 1].y}
                    r={4.5}
                    fill="#ef4444"
                  />
                </>
              )}
            </svg>
          </div>

          <div className="univer-slides-presenter-nav">
            <button
              type="button"
              className="univer-slides-presenter-btn"
              disabled={clampedIdx <= 0}
              onClick={goPrev}
            >
              上一页
            </button>
            <span className="univer-slides-presenter-progress">
              {currentSlide.title}
              {clickAnimations.length > 0 && animStep < clickAnimations.length
                ? ` · 待触发动画 (${animStep}/${clickAnimations.length})`
                : ''}
            </span>
            <button
              type="button"
              className="univer-slides-presenter-btn"
              disabled={clampedIdx >= effectiveSlides.length - 1 && animStep >= clickAnimations.length}
              onClick={goNext}
            >
              下一页
            </button>
          </div>
        </div>

        {/* Dual-Pane Presenter Side Column: Next Slide Preview + Teleprompter Notes */}
        {mode === 'presenter' && (
          <div className="univer-slides-presenter-side-col">
            <div className="univer-slides-next-card">
              <div className="univer-slides-next-label">
                下一页预览 {nextSlide ? `— ${nextSlide.title}` : '（已是最后一页）'}
              </div>
              {nextSvg ? (
                <div
                  className="univer-slides-next-preview"
                  dangerouslySetInnerHTML={{ __html: nextSvg }}
                />
              ) : (
                <div className="univer-slides-next-end">演示文稿放映即将结束</div>
              )}
            </div>

            <div className="univer-slides-teleprompter-card">
              <div className="univer-slides-teleprompter-header">
                <span>演讲者备注提词器</span>
                <div className="univer-slides-font-btns">
                  <button
                    type="button"
                    className="univer-slides-presenter-btn"
                    onClick={() => setNotesFontSize((s) => Math.max(12, s - 2))}
                  >
                    A-
                  </button>
                  <button
                    type="button"
                    className="univer-slides-presenter-btn"
                    onClick={() => setNotesFontSize((s) => Math.min(28, s + 2))}
                  >
                    A+
                  </button>
                </div>
              </div>
              <div
                className="univer-slides-teleprompter-body"
                style={{ fontSize: `${notesFontSize}px` }}
              >
                {currentSlide.speakerNotes?.trim() || '（本页暂无演讲者备注）'}
              </div>
            </div>
          </div>
        )}
      </div>

      {/* Slide Jump Overview Grid */}
      {jumpGridOpen && (
        <div className="univer-slides-jump-modal" onClick={() => setJumpGridOpen(false)}>
          <div className="univer-slides-jump-grid" onClick={(e) => e.stopPropagation()}>
            {effectiveSlides.map((s, idx) => (
              <button
                key={s.id}
                type="button"
                className={`univer-slides-jump-item${idx === clampedIdx ? ' is-active' : ''}`}
                onClick={() => {
                  setSlideIdx(idx);
                  selectionService.setPresenterSlideIndex(idx);
                  setAnimStep(999);
                  setJumpGridOpen(false);
                }}
              >
                <div
                  className="univer-slides-jump-thumb"
                  dangerouslySetInnerHTML={{
                    __html: renderSlidePageToSvg(s, snapshot, idx + 1),
                  }}
                />
                <span>
                  {idx + 1}. {s.title}
                </span>
              </button>
            ))}
          </div>
        </div>
      )}
    </div>
  );
};

export const SlidesPresenterAndModalsHost: React.FC = () => {
  return <SlidesPresenterModal />;
};
