import { ICommandService } from '@univerjs/core';
import { useDependency } from '@univerjs/ui';
import {
  computeMorphInterpolatedSlide,
  type ISlideElementAction,
  type ISlideMediaElement,
  type ISlidePage,
  ISlideSelectionService,
  type ISlideUnitData,
  renderSlidePageToSvg,
  type SlidePresenterMode,
  UpdateSlideShowSettingsCommand,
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
  const commandService = useDependency(ICommandService);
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
  const [morphFrameSlide, setMorphFrameSlide] = useState<ISlidePage | null>(null);
  const [autoAdvanceEnabled, setAutoAdvanceEnabled] = useState<boolean>(() =>
    Boolean((snapshot?.slideshowSettings?.autoAdvanceDefaultMs ?? 0) > 0)
  );
  const [loopContinuously, setLoopContinuously] = useState<boolean>(() =>
    Boolean(snapshot?.slideshowSettings?.loopContinuously)
  );

  const drawingStrokeRef = useRef<IInkStroke | null>(null);
  const stageBoxRef = useRef<HTMLDivElement | null>(null);
  const morphRafRef = useRef<number | null>(null);

  useEffect(() => {
    setSlideIdx(props.initialIndex ?? ctx.selection.presenterSlideIndex ?? 0);
  }, [props.initialIndex, ctx.selection.presenterSlideIndex]);

  useEffect(() => {
    setAutoAdvanceEnabled(Boolean((snapshot?.slideshowSettings?.autoAdvanceDefaultMs ?? 0) > 0));
    setLoopContinuously(Boolean(snapshot?.slideshowSettings?.loopContinuously));
  }, [
    snapshot?.slideshowSettings?.autoAdvanceDefaultMs,
    snapshot?.slideshowSettings?.loopContinuously,
  ]);

  useEffect(() => {
    return () => {
      if (morphRafRef.current !== null && typeof cancelAnimationFrame === 'function') {
        cancelAnimationFrame(morphRafRef.current);
      }
    };
  }, []);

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
  const nextSlide =
    effectiveSlides[clampedIdx + 1] ??
    (loopContinuously && effectiveSlides.length > 1 ? effectiveSlides[0] : null);
  const clickAnimations = (currentSlide?.animations ?? []).filter((a) => a.trigger === 'onClick');

  const handleClose = useCallback(() => {
    if (morphRafRef.current !== null && typeof cancelAnimationFrame === 'function') {
      cancelAnimationFrame(morphRafRef.current);
      morphRafRef.current = null;
    }
    setMorphFrameSlide(null);
    if (props.onExit) props.onExit();
    else selectionService.closePresenter();
  }, [props, selectionService]);

  const navigateToSlideIndex = useCallback(
    (targetIdx: number, resetAnimations = true) => {
      if (effectiveSlides.length === 0) return;
      const bounded = Math.max(0, Math.min(effectiveSlides.length - 1, targetIdx));
      const fromSlide = effectiveSlides[clampedIdx] ?? null;
      const targetSlide = effectiveSlides[bounded] ?? null;

      if (morphRafRef.current !== null && typeof cancelAnimationFrame === 'function') {
        cancelAnimationFrame(morphRafRef.current);
        morphRafRef.current = null;
      }

      const nextClickCount = (targetSlide?.animations ?? []).filter(
        (a) => a.trigger === 'onClick'
      ).length;
      setSlideIdx(bounded);
      selectionService.setPresenterSlideIndex(bounded);
      setAnimStep(resetAnimations && nextClickCount > 0 ? 0 : 999);

      if (
        fromSlide &&
        targetSlide &&
        fromSlide.id !== targetSlide.id &&
        targetSlide.transition?.type === 'morph' &&
        typeof requestAnimationFrame === 'function' &&
        typeof performance !== 'undefined'
      ) {
        const durationMs = Math.max(120, targetSlide.transition.durationMs ?? 650);
        const startTs = performance.now();
        setMorphFrameSlide(computeMorphInterpolatedSlide(fromSlide, targetSlide, 0));

        const stepFrame = (now: number) => {
          const progress = Math.min(1, Math.max(0, (now - startTs) / durationMs));
          if (progress < 1) {
            setMorphFrameSlide(computeMorphInterpolatedSlide(fromSlide, targetSlide, progress));
            morphRafRef.current = requestAnimationFrame(stepFrame);
          } else {
            setMorphFrameSlide(null);
            morphRafRef.current = null;
          }
        };
        morphRafRef.current = requestAnimationFrame(stepFrame);
      } else {
        setMorphFrameSlide(null);
      }
    },
    [clampedIdx, effectiveSlides, selectionService]
  );

  const goNext = useCallback(() => {
    if (animStep < clickAnimations.length) {
      setAnimStep((s) => s + 1);
      return;
    }
    if (clampedIdx < effectiveSlides.length - 1) {
      navigateToSlideIndex(clampedIdx + 1, true);
    } else if (loopContinuously && effectiveSlides.length > 0) {
      navigateToSlideIndex(0, true);
    }
  }, [
    animStep,
    clickAnimations.length,
    clampedIdx,
    effectiveSlides.length,
    loopContinuously,
    navigateToSlideIndex,
  ]);

  const goPrev = useCallback(() => {
    if (clampedIdx > 0) {
      navigateToSlideIndex(clampedIdx - 1, false);
    } else if (loopContinuously && effectiveSlides.length > 1) {
      navigateToSlideIndex(effectiveSlides.length - 1, false);
    }
  }, [clampedIdx, effectiveSlides.length, loopContinuously, navigateToSlideIndex]);

  const executeElementAction = useCallback(
    (action: ISlideElementAction) => {
      if (!action || action.type === 'none') return;
      switch (action.type) {
        case 'nextSlide':
          goNext();
          break;
        case 'prevSlide':
          goPrev();
          break;
        case 'firstSlide':
          navigateToSlideIndex(0, false);
          break;
        case 'lastSlide':
          navigateToSlideIndex(effectiveSlides.length - 1, false);
          break;
        case 'slide': {
          if (action.targetSlideId) {
            const targetPos = effectiveSlides.findIndex((s) => s.id === action.targetSlideId);
            if (targetPos >= 0) {
              navigateToSlideIndex(targetPos, false);
            }
          }
          break;
        }
        case 'endShow':
          handleClose();
          break;
        case 'url': {
          const safeUrl = (action.url ?? '').trim();
          if (/^(https?:\/\/|mailto:)/i.test(safeUrl) && typeof window !== 'undefined') {
            window.open(safeUrl, '_blank', 'noopener,noreferrer');
          }
          break;
        }
      }
    },
    [effectiveSlides, goNext, goPrev, handleClose, navigateToSlideIndex]
  );

  // Live Elapsed Timer
  useEffect(() => {
    if (!isOpen || timerPaused) return;
    const timer = setInterval(() => {
      setElapsedSec((s) => s + 1);
    }, 1000);
    return () => clearInterval(timer);
  }, [isOpen, timerPaused]);

  // Auto-advance slide honoring per-slide `transition.advanceAfterMs` or deck `slideshowSettings.autoAdvanceDefaultMs`
  useEffect(() => {
    const perSlideMs = currentSlide?.transition?.advanceAfterMs;
    const deckDefaultMs =
      snapshot?.slideshowSettings?.autoAdvanceDefaultMs &&
      snapshot.slideshowSettings.autoAdvanceDefaultMs > 0
        ? snapshot.slideshowSettings.autoAdvanceDefaultMs
        : 4000;
    const advMs =
      perSlideMs && perSlideMs > 0 ? perSlideMs : autoAdvanceEnabled ? deckDefaultMs : 0;
    if (!isOpen || timerPaused || !advMs || advMs <= 0) return;
    const t = setTimeout(() => {
      goNext();
    }, advMs);
    return () => clearTimeout(t);
  }, [
    isOpen,
    timerPaused,
    currentSlide?.id,
    currentSlide?.transition?.advanceAfterMs,
    autoAdvanceEnabled,
    snapshot?.slideshowSettings?.autoAdvanceDefaultMs,
    goNext,
  ]);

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

  const renderedSlide = morphFrameSlide ?? filteredSlide;
  const currentSvg = renderSlidePageToSvg(renderedSlide, snapshot, clampedIdx + 1);
  const nextSvg = nextSlide ? renderSlidePageToSvg(nextSlide, snapshot, clampedIdx + 2) : null;
  const transitionType = morphFrameSlide
    ? 'none'
    : (currentSlide.transition?.type ?? 'fade') === 'morph'
      ? 'none'
      : (currentSlide.transition?.type ?? 'fade');
  const currentStrokes = inkBySlide[currentSlide.id] ?? [];
  const slideW = snapshot.slideSize.widthPt || 960;
  const slideH = snapshot.slideSize.heightPt || 540;
  const showMediaControls = snapshot.slideshowSettings?.showMediaControls !== false;

  const toggleAutoAdvance = () => {
    const nextVal = !autoAdvanceEnabled;
    setAutoAdvanceEnabled(nextVal);
    if (ctx.unit) {
      commandService.syncExecuteCommand(UpdateSlideShowSettingsCommand.id, {
        unitId: ctx.unit.getUnitId(),
        patch: {
          autoAdvanceDefaultMs: nextVal
            ? snapshot.slideshowSettings?.autoAdvanceDefaultMs &&
              snapshot.slideshowSettings.autoAdvanceDefaultMs > 0
              ? snapshot.slideshowSettings.autoAdvanceDefaultMs
              : 4000
            : 0,
        },
      });
    }
  };

  const toggleLoopPlayback = () => {
    const nextLoop = !loopContinuously;
    setLoopContinuously(nextLoop);
    if (ctx.unit) {
      commandService.syncExecuteCommand(UpdateSlideShowSettingsCommand.id, {
        unitId: ctx.unit.getUnitId(),
        patch: { loopContinuously: nextLoop },
      });
    }
  };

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
            className={`univer-slides-presenter-btn${autoAdvanceEnabled ? ' is-active' : ''}`}
            onClick={toggleAutoAdvance}
          >
            <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
              <circle cx="8" cy="8" r="5.5" strokeWidth="1.3" />
              <path d="M6.6 5.5L10.4 8L6.6 10.5V5.5Z" fill="currentColor" stroke="none" />
            </svg>
            <span>自动轮播</span>
          </button>

          <button
            type="button"
            className={`univer-slides-presenter-btn${loopContinuously ? ' is-active' : ''}`}
            onClick={toggleLoopPlayback}
          >
            <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor">
              <path d="M3 6.2C3.6 4.4 5.4 3.2 7.8 3.2H12.5M12.5 3.2L10.4 1.5M12.5 3.2L10.4 5" strokeWidth="1.35" strokeLinecap="round" strokeLinejoin="round" />
              <path d="M13 9.8C12.4 11.6 10.6 12.8 8.2 12.8H3.5M3.5 12.8L5.6 14.5M3.5 12.8L5.6 11" strokeWidth="1.35" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
            <span>循环放映</span>
          </button>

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

            {/* Interactive Action Hotspots & Live HTML5 Video/Audio Media Overlay */}
            {!morphFrameSlide && (
              <div className="univer-slides-presenter-interactive-layer">
                {filteredSlide.elementOrder.map((elId) => {
                  const el = filteredSlide.elements[elId];
                  if (!el || el.hidden) return null;
                  const isMedia = el.type === 'video' || el.type === 'audio';
                  const hasAction = Boolean(el.action && el.action.type !== 'none');
                  if (!isMedia && !hasAction) return null;

                  const posStyle: React.CSSProperties = {
                    position: 'absolute',
                    left: `${(el.x / slideW) * 100}%`,
                    top: `${(el.y / slideH) * 100}%`,
                    width: `${(el.width / slideW) * 100}%`,
                    height: `${(el.height / slideH) * 100}%`,
                    transform: el.rotation ? `rotate(${el.rotation}deg)` : undefined,
                  };

                  if (isMedia) {
                    const mediaEl = el as ISlideMediaElement;
                    const mediaSrc =
                      mediaEl.src &&
                      (mediaEl.startTimeSec !== undefined || mediaEl.endTimeSec !== undefined)
                        ? `${mediaEl.src}#t=${mediaEl.startTimeSec ?? 0}${mediaEl.endTimeSec !== undefined ? `,${mediaEl.endTimeSec}` : ''}`
                        : mediaEl.src;

                    return (
                      <div
                        key={`media-${el.id}`}
                        className="univer-slides-presenter-media-slot"
                        style={posStyle}
                        onMouseDown={(ev) => ev.stopPropagation()}
                        onClick={(ev) => ev.stopPropagation()}
                      >
                        {mediaEl.type === 'video' ? (
                          <video
                            controls={showMediaControls}
                            autoPlay={mediaEl.autoPlay}
                            loop={mediaEl.loop}
                            muted={mediaEl.muted}
                            poster={mediaEl.poster}
                            src={mediaSrc || undefined}
                            style={{ width: '100%', height: '100%', objectFit: 'contain', backgroundColor: '#0f172a' }}
                          />
                        ) : (
                          <div className="univer-slides-presenter-audio-wrap">
                            <audio
                              controls={showMediaControls}
                              autoPlay={mediaEl.autoPlay}
                              loop={mediaEl.loop}
                              muted={mediaEl.muted}
                              src={mediaSrc || undefined}
                              style={{ width: '100%' }}
                            />
                          </div>
                        )}
                      </div>
                    );
                  }

                  if (hasAction && toolMode === 'pointer') {
                    return (
                      <div
                        key={`act-${el.id}`}
                        role="button"
                        tabIndex={0}
                        className="univer-slides-presenter-action-hotspot"
                        title={el.action?.tooltip || ''}
                        style={posStyle}
                        onMouseDown={(ev) => ev.stopPropagation()}
                        onClick={(ev) => {
                          ev.stopPropagation();
                          if (el.action) executeElementAction(el.action);
                        }}
                        onMouseEnter={() => {
                          if (el.action?.trigger === 'hover') {
                            executeElementAction(el.action);
                          }
                        }}
                      />
                    );
                  }

                  return null;
                })}
              </div>
            )}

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
              disabled={clampedIdx <= 0 && !loopContinuously}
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
              disabled={
                !loopContinuously &&
                clampedIdx >= effectiveSlides.length - 1 &&
                animStep >= clickAnimations.length
              }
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
                  navigateToSlideIndex(idx, false);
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
