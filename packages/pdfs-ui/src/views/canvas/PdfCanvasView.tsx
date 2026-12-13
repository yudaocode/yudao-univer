import { generateRandomId, ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { ISidebarService, useDependency, useObservable } from '@univerjs/ui';
import {
  AddPdfElementCommand,
  computeAutoFitFontSize,
  computeDynamicFontSize,
  computeExpandedTextHeightPt,
  computePasteCascadeOffset,
  computeSmartSnapWithEqualGap,
  DeleteSelectedPdfElementsCommand,
  DuplicateSelectedPdfElementsCommand,
  extractPdfTableThemeFromElement,
  formatPdfDateTimeValue,
  formatPdfListItemRows,
  type IPdfAnnotationElement,
  type IPdfBarcodeElement,
  type IPdfCheckboxElement,
  type IPdfCircleMarkElement,
  type IPdfDateTimeElement,
  type IPdfElementTransform,
  type IPdfEllipseElement,
  type IPdfInkElement,
  type IPdfInkPoint,
  type IPdfLineElement,
  type IPdfListElement,
  type IPdfPageElement,
  type IPdfPolygonElement,
  type IPdfRadioGroupElement,
  type IPdfRedactionElement,
  type IPdfSelectElement,
  IPdfSelectionService,
  type IPdfSignatureElement,
  type IPdfStampElement,
  type IPdfSvgElement,
  type IPdfTableCellStyle,
  type IPdfTableElement,
  type IPdfTextElement,
  isAspectRatioLockedBarcodeType,
  isCircleMarkChecked,
  type ISnapGuideLine,
  mayBeJson,
  mmToPt,
  normalizeImageCrop,
  paginatePdfTableRows,
  PdfElementType,
  type PdfUnitModel,
  PT_PER_MM,
  ptToMm,
  renderBarcodeDataUrl,
  renderQrCodeDataUrl,
  resolveMultiVariableText,
  resolvePdfCropBoxPt,
  resolvePdfTableThemeStyle,
  resolvePolygonNormalizedPoints,
  SetPdfPageCropBoxCommand,
  smoothSignatureStrokeQuadratic,
  toggleCircleMarkState,
  toHtmlDateTimeInputValue,
  UpdatePdfElementsCommand,
} from '@yudaocode/univer-pdfs';
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { of } from 'rxjs';
import {
  UiCropIcon,
  UiFormIcon,
  UiLinkIcon,
  UiPenIcon,
  UiRotateIcon,
  UiSettingsIcon,
  UiStickyNoteIcon,
} from '../../icons/pdf-icons';
import {
  openPdfInspectorSidebar,
  SetPdfInkColorOperation,
  SetPdfInteractionModeOperation,
  SwitchPdfDisplayUnitOperation,
  TogglePdfFindReplaceOperation,
} from '../../operations/pdf-ui.operation';
import { IPdfsUIFeatureService } from '../../services/pdfs-ui-feature.service';
import { renderSourcePdfPageToCanvas } from './pdf-bg-renderer';
import { PdfFindReplaceBar } from './PdfFindReplaceBar';

type ResizeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

interface IMarqueeBox {
  left: number;
  top: number;
  width: number;
  height: number;
}

const HANDLE_LIST: Array<{ dir: ResizeHandle; style: React.CSSProperties; cursor: string }> = [
  { dir: 'nw', style: { top: -4, left: -4 }, cursor: 'nwse-resize' },
  { dir: 'n', style: { top: -4, left: 'calc(50% - 4px)' }, cursor: 'ns-resize' },
  { dir: 'ne', style: { top: -4, right: -4 }, cursor: 'nesw-resize' },
  { dir: 'e', style: { top: 'calc(50% - 4px)', right: -4 }, cursor: 'ew-resize' },
  { dir: 'se', style: { bottom: -4, right: -4 }, cursor: 'nwse-resize' },
  { dir: 's', style: { bottom: -4, left: 'calc(50% - 4px)' }, cursor: 'ns-resize' },
  { dir: 'sw', style: { bottom: -4, left: -4 }, cursor: 'nesw-resize' },
  { dir: 'w', style: { top: 'calc(50% - 4px)', left: -4 }, cursor: 'ew-resize' },
];

const QrPreview: React.FC<{ content: string; fg?: string; bg?: string }> = ({ content, fg, bg }) => {
  const [src, setSrc] = useState<string>('');
  useEffect(() => {
    let cancelled = false;
    renderQrCodeDataUrl(content, fg, bg)
      .then((url) => {
        if (!cancelled) setSrc(url);
      })
      .catch(() => {});
    return () => {
      cancelled = true;
    };
  }, [content, fg, bg]);
  if (!src) return <div className="univer-pdf-placeholder">QR</div>;
  return <img src={src} alt="QR" draggable={false} style={{ width: '100%', height: '100%', objectFit: 'contain' }} />;
};

const BarcodePreview: React.FC<{ element: IPdfBarcodeElement }> = ({ element }) => {
  const src = useMemo(
    () => renderBarcodeDataUrl(element),
    [
      element.content,
      element.barcodeFormat,
      element.displayValue,
      element.foregroundColor,
      element.barColor,
      element.textColor,
      element.backgroundColor,
      element.transform.height,
    ]
  );
  if (!src) return <div className="univer-pdf-placeholder">{element.content}</div>;
  const isLockedAspect = isAspectRatioLockedBarcodeType(element.barcodeFormat);
  return (
    <img
      src={src}
      alt={element.barcodeFormat || 'Barcode'}
      draggable={false}
      style={{
        width: '100%',
        height: '100%',
        objectFit: isLockedAspect ? 'contain' : 'fill',
      }}
    />
  );
};

export const PdfCanvasView: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IPdfSelectionService);
  const sidebarService = useDependency(ISidebarService);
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
  const zoom = useObservable(selectionService.zoom$, selectionService.getZoom());
  const displayUnit = useObservable(selectionService.displayUnit$, selectionService.getDisplayUnit());
  const showRuler = useObservable(selectionService.showRuler$, selectionService.getShowRuler());
  const showGrid = useObservable(selectionService.showGrid$, selectionService.getShowGrid());
  const showCalibrationGrid = useObservable(
    selectionService.showCalibrationGrid$,
    selectionService.getShowCalibrationGrid()
  );
  const showMargins = useObservable(selectionService.showMargins$, selectionService.getShowMargins());
  const snapEnabled = useObservable(selectionService.snapEnabled$, selectionService.getSnapEnabled());
  const interactionMode = useObservable(selectionService.interactionMode$, selectionService.getInteractionMode());
  const inkColor = useObservable(selectionService.inkColor$, selectionService.getInkColor());
  const searchHighlight = useObservable(
    selectionService.searchHighlight$,
    selectionService.getSearchHighlight()
  );
  const scrollTarget = useObservable(selectionService.scrollTarget$, null);

  const currentSnapshot = snapshot ?? unit?.getSnapshot() ?? null;
  const activePageId = selState.activePageId ?? currentSnapshot?.document.pageOrder[0] ?? null;
  const activePage = activePageId && currentSnapshot ? currentSnapshot.document.pages[activePageId] : undefined;
  const pageSize =
    activePage?.pageSize ?? currentSnapshot?.document.pageSize ?? { width: 595.28, height: 841.89 };

  const elements = useMemo(() => {
    if (!unit || !activePageId) return [];
    return unit.getPageElementsOrdered(activePageId);
  }, [unit, activePageId, currentSnapshot, currentSnapshot?.rev]);

  const layersById = useMemo(() => {
    const map = new Map<string, { visible: boolean; locked?: boolean }>();
    for (const layer of currentSnapshot?.layers ?? []) {
      map.set(layer.id, layer);
    }
    return map;
  }, [currentSnapshot?.layers]);

  const isHiddenByLayer = useCallback(
    (el: IPdfPageElement): boolean => {
      if (el.hidden) return true;
      if (el.layerId) {
        const layer = layersById.get(el.layerId);
        if (layer && layer.visible === false) return true;
      }
      return false;
    },
    [layersById]
  );

  const isLockedByLayer = useCallback(
    (el: IPdfPageElement): boolean => {
      if (!editorEnabled) return true;
      if (el.locked) return true;
      if (el.layerId) {
        const layer = layersById.get(el.layerId);
        if (layer?.locked) return true;
      }
      return false;
    },
    [editorEnabled, layersById]
  );

  const [draftTransforms, setDraftTransforms] = useState<Record<string, IPdfElementTransform>>({});
  const [snapGuides, setSnapGuides] = useState<ISnapGuideLine[]>([]);
  const [marqueeBox, setMarqueeBox] = useState<IMarqueeBox | null>(null);
  const [liveInkPoints, setLiveInkPoints] = useState<IPdfInkPoint[] | null>(null);
  const [isPanning, setIsPanning] = useState(false);
  const [signaturePadElementId, setSignaturePadElementId] = useState<string | null>(null);
  const [cropDraft, setCropDraft] = useState<{
    left: number;
    top: number;
    width: number;
    height: number;
  } | null>(null);

  const resolvedActiveCrop = useMemo(
    () => resolvePdfCropBoxPt(activePage?.cropBox),
    [activePage?.cropBox]
  );

  const defaultCropRect = useMemo(
    () => ({
      left: Math.round(pageSize.width * 0.06),
      top: Math.round(pageSize.height * 0.06),
      width: Math.max(24, Math.round(pageSize.width * 0.88)),
      height: Math.max(24, Math.round(pageSize.height * 0.88)),
    }),
    [pageSize.width, pageSize.height]
  );

  useEffect(() => {
    setCropDraft(null);
  }, [activePageId, interactionMode]);

  const effectiveCropRect = cropDraft ?? resolvedActiveCrop ?? defaultCropRect;

  const commitActiveCropBox = useCallback(() => {
    if (!activePageId) return;
    commandService.syncExecuteCommand(SetPdfPageCropBoxCommand.id, {
      pageId: activePageId,
      cropBox: {
        left: effectiveCropRect.left,
        top: effectiveCropRect.top,
        width: effectiveCropRect.width,
        height: effectiveCropRect.height,
        leftPt: effectiveCropRect.left,
        topPt: effectiveCropRect.top,
        widthPt: effectiveCropRect.width,
        heightPt: effectiveCropRect.height,
      },
    });
    setCropDraft(null);
    void commandService.executeCommand(SetPdfInteractionModeOperation.id, { mode: 'select' });
  }, [activePageId, commandService, effectiveCropRect]);

  const resetActiveCropBox = useCallback(() => {
    if (!activePageId) return;
    commandService.syncExecuteCommand(SetPdfPageCropBoxCommand.id, {
      pageId: activePageId,
      cropBox: undefined,
    });
    setCropDraft(null);
    void commandService.executeCommand(SetPdfInteractionModeOperation.id, { mode: 'select' });
  }, [activePageId, commandService]);

  const startPanCropRect = (e: React.PointerEvent) => {
    e.stopPropagation();
    e.preventDefault();
    const orig = { ...effectiveCropRect };
    const startX = e.clientX;
    const startY = e.clientY;
    const onMove = (ev: PointerEvent) => {
      const dx = (ev.clientX - startX) / zoom;
      const dy = (ev.clientY - startY) / zoom;
      const nextLeft = Math.round(Math.max(0, Math.min(pageSize.width - orig.width, orig.left + dx)) * 100) / 100;
      const nextTop = Math.round(Math.max(0, Math.min(pageSize.height - orig.height, orig.top + dy)) * 100) / 100;
      setCropDraft({ ...orig, left: nextLeft, top: nextTop });
    };
    const onUp = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  };

  const startResizeCropRect = (e: React.PointerEvent, dir: ResizeHandle) => {
    e.stopPropagation();
    e.preventDefault();
    const orig = { ...effectiveCropRect };
    const startX = e.clientX;
    const startY = e.clientY;
    const minDim = 24;

    const onMove = (ev: PointerEvent) => {
      const dx = (ev.clientX - startX) / zoom;
      const dy = (ev.clientY - startY) / zoom;
      let { left, top, width, height } = orig;

      if (dir.includes('e')) {
        width = Math.max(minDim, Math.min(pageSize.width - orig.left, orig.width + dx));
      }
      if (dir.includes('s')) {
        height = Math.max(minDim, Math.min(pageSize.height - orig.top, orig.height + dy));
      }
      if (dir.includes('w')) {
        const clampedLeft = Math.max(0, Math.min(orig.left + orig.width - minDim, orig.left + dx));
        width = orig.left + orig.width - clampedLeft;
        left = clampedLeft;
      }
      if (dir.includes('n')) {
        const clampedTop = Math.max(0, Math.min(orig.top + orig.height - minDim, orig.top + dy));
        height = orig.top + orig.height - clampedTop;
        top = clampedTop;
      }

      setCropDraft({
        left: Math.round(left * 100) / 100,
        top: Math.round(top * 100) / 100,
        width: Math.round(width * 100) / 100,
        height: Math.round(height * 100) / 100,
      });
    };

    const onUp = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };

    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  };

  const triggerDirectImageUpload = useCallback(
    (elementId: string) => {
      if (typeof document === 'undefined') return;
      const input = document.createElement('input');
      input.type = 'file';
      input.accept = 'image/*';
      input.onchange = () => {
        const file = input.files?.[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = () => {
          const dataUri = typeof reader.result === 'string' ? reader.result : '';
          if (!dataUri) return;
          commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
            updates: [{ id: elementId, patch: { src: dataUri } as any }],
          });
        };
        reader.readAsDataURL(file);
      };
      input.click();
    },
    [commandService]
  );

  const bgCanvasRef = useRef<HTMLCanvasElement | null>(null);
  const pageSurfaceRef = useRef<HTMLDivElement | null>(null);
  const scrollRef = useRef<HTMLDivElement | null>(null);

  const sourceDataUri = currentSnapshot?.sourceDocumentRef?.dataUri;
  const sourcePageNum = activePage?.sourcePageNumber ?? 1;

  // Sync scroll viewport ratio to PdfSelectionService so Left Sidebar shows Pro-style blue viewport box
  const syncViewportRatio = useCallback(() => {
    const scroller = scrollRef.current;
    const surface = pageSurfaceRef.current;
    if (!scroller || !surface) return;
    const scrollerRect = scroller.getBoundingClientRect();
    const surfaceRect = surface.getBoundingClientRect();
    if (surfaceRect.width <= 0 || surfaceRect.height <= 0) return;

    const visLeft = Math.max(0, (scrollerRect.left - surfaceRect.left) / surfaceRect.width);
    const visTop = Math.max(0, (scrollerRect.top - surfaceRect.top) / surfaceRect.height);
    const visRight = Math.min(1, (scrollerRect.right - surfaceRect.left) / surfaceRect.width);
    const visBottom = Math.min(1, (scrollerRect.bottom - surfaceRect.top) / surfaceRect.height);

    selectionService.setViewportRatio({
      left: Math.min(0.95, visLeft),
      top: Math.min(0.95, visTop),
      width: Math.max(0.08, Math.min(1, visRight - visLeft)),
      height: Math.max(0.08, Math.min(1, visBottom - visTop)),
    });
  }, [selectionService]);

  useEffect(() => {
    syncViewportRatio();
  }, [zoom, activePageId, syncViewportRatio]);

  useEffect(() => {
    if (!scrollTarget || !scrollRef.current) return;
    if (scrollTarget.pageId && activePageId && scrollTarget.pageId !== activePageId) return;
    const topPadPx = 28 + (showRuler ? 22 : 0);
    scrollRef.current.scrollTop = Math.max(0, Math.round(topPadPx + scrollTarget.topPt * zoom));
    syncViewportRatio();
  }, [scrollTarget, activePageId, showRuler, zoom, syncViewportRatio]);

  // Render imported PDF background page via pdfjs-dist
  useEffect(() => {
    const canvas = bgCanvasRef.current;
    if (!canvas || !sourceDataUri) return;
    renderSourcePdfPageToCanvas(
      canvas,
      sourceDataUri,
      sourcePageNum,
      pageSize.width * zoom,
      pageSize.height * zoom
    ).catch(() => {});
  }, [sourceDataUri, sourcePageNum, pageSize.width, pageSize.height, zoom]);

  // Keyboard shortcuts
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'f' && features.findReplace) {
        e.preventDefault();
        void commandService.executeCommand(TogglePdfFindReplaceOperation.id, { open: true });
        return;
      }

      const target = e.target as HTMLElement | null;
      if (
        target &&
        (target.tagName === 'INPUT' ||
          target.tagName === 'TEXTAREA' ||
          target.tagName === 'SELECT' ||
          target.isContentEditable)
      ) {
        if (e.key === 'Escape') {
          selectionService.setEditingElement(null);
          target.blur();
        }
        return;
      }

      const selectedIds = selectionService.getSelectedElementIds();
      if (e.key === 'Escape') {
        if (selectionService.getFindReplaceOpen()) {
          void commandService.executeCommand(TogglePdfFindReplaceOperation.id, { open: false });
        } else if (selectionService.getInteractionMode() !== 'select') {
          void commandService.executeCommand(SetPdfInteractionModeOperation.id, { mode: 'select' });
        } else {
          selectionService.clearSelection();
        }
        return;
      }

      if (!editorEnabled) {
        return;
      }

      if ((e.key === 'Delete' || e.key === 'Backspace') && selectedIds.length > 0) {
        e.preventDefault();
        commandService.syncExecuteCommand(DeleteSelectedPdfElementsCommand.id);
        return;
      }

      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'd' && selectedIds.length > 0) {
        e.preventDefault();
        commandService.syncExecuteCommand(DuplicateSelectedPdfElementsCommand.id);
        return;
      }

      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'c' && selectedIds.length > 0) {
        e.preventDefault();
        selectionService.setClipboard(selectionService.getSelectedElements());
        return;
      }

      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'v') {
        const clip = selectionService.getClipboard();
        if (clip.length > 0) {
          e.preventDefault();
          const pasteStep = selectionService.nextPasteStep();
          const cascade = computePasteCascadeOffset(pasteStep, 14);
          const pastedIds: string[] = [];
          for (const item of clip) {
            const newId = `el-${generateRandomId(6)}`;
            pastedIds.push(newId);
            commandService.syncExecuteCommand(AddPdfElementCommand.id, {
              elementType: item.type,
              element: {
                ...item,
                id: newId,
                transform: {
                  ...item.transform,
                  left: item.transform.left + cascade.dx,
                  top: item.transform.top + cascade.dy,
                },
              },
            });
          }
          if (pastedIds.length > 0) {
            selectionService.selectElements(pastedIds);
          }
        }
        return;
      }

      if (
        selectedIds.length > 0 &&
        ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(e.key)
      ) {
        e.preventDefault();
        const step = e.shiftKey ? 10 : 1;
        const dx = e.key === 'ArrowLeft' ? -step : e.key === 'ArrowRight' ? step : 0;
        const dy = e.key === 'ArrowUp' ? -step : e.key === 'ArrowDown' ? step : 0;
        const selectedEls = selectionService.getSelectedElements().filter((el) => !isLockedByLayer(el));
        if (selectedEls.length > 0) {
          commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
            updates: selectedEls.map((el) => ({
              id: el.id,
              patch: {
                transform: {
                  ...el.transform,
                  left: Math.max(0, Math.round((el.transform.left + dx) * 100) / 100),
                  top: Math.max(0, Math.round((el.transform.top + dy) * 100) / 100),
                },
              },
            })),
          });
        }
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [commandService, editorEnabled, features.findReplace, isLockedByLayer, selectionService]);

  const computeSnap = useCallback(
    (
      movingIds: Set<string>,
      candidateLeft: number,
      candidateTop: number,
      width: number,
      height: number
    ): { left: number; top: number; guides: ISnapGuideLine[] } => {
      if (!snapEnabled) return { left: candidateLeft, top: candidateTop, guides: [] };
      const stationaryBoxes = elements
        .filter((other) => !movingIds.has(other.id) && !isHiddenByLayer(other))
        .map((other) => ({
          id: other.id,
          left: other.transform.left,
          top: other.transform.top,
          width: other.transform.width,
          height: other.transform.height,
        }));
      return computeSmartSnapWithEqualGap({
        stationaryBoxes,
        candidateLeft,
        candidateTop,
        width,
        height,
        pageWidth: pageSize.width,
        pageHeight: pageSize.height,
        snapEnabled,
        thresholdPt: 4,
      });
    },
    [elements, isHiddenByLayer, pageSize.height, pageSize.width, snapEnabled]
  );

  // Hand-Pan, Freehand Ink Drawing, or Blank-Area Rubber-band Marquee Selection!
  const handlePagePointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    if (unit) instanceService.focusUnit(unit.getUnitId());

    // 1. Hand Pan Mode (or Middle Mouse Button)
    if (interactionMode === 'pan' || e.button === 1) {
      e.stopPropagation();
      e.preventDefault();
      const scroller = scrollRef.current;
      if (!scroller) return;
      setIsPanning(true);
      const startX = e.clientX;
      const startY = e.clientY;
      const startScrollLeft = scroller.scrollLeft;
      const startScrollTop = scroller.scrollTop;

      const onMove = (ev: PointerEvent) => {
        scroller.scrollLeft = startScrollLeft - (ev.clientX - startX);
        scroller.scrollTop = startScrollTop - (ev.clientY - startY);
        syncViewportRatio();
      };
      const onUp = () => {
        setIsPanning(false);
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onUp);
      };
      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
      return;
    }

    // 2. Freehand Ink Annotation Drawing Mode
    if (interactionMode === 'ink' && editorEnabled && features.ink && pageSurfaceRef.current) {
      e.stopPropagation();
      e.preventDefault();
      const rect = pageSurfaceRef.current.getBoundingClientRect();
      const p0: IPdfInkPoint = {
        x: (e.clientX - rect.left) / zoom,
        y: (e.clientY - rect.top) / zoom,
      };
      const pts: IPdfInkPoint[] = [p0];
      setLiveInkPoints([p0]);

      const onMove = (ev: PointerEvent) => {
        const pt: IPdfInkPoint = {
          x: Math.max(0, Math.min(pageSize.width, (ev.clientX - rect.left) / zoom)),
          y: Math.max(0, Math.min(pageSize.height, (ev.clientY - rect.top) / zoom)),
        };
        const prev = pts[pts.length - 1];
        if (Math.hypot(pt.x - prev.x, pt.y - prev.y) > 1.2) {
          pts.push(pt);
          setLiveInkPoints([...pts]);
        }
      };

      const onUp = () => {
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onUp);
        setLiveInkPoints(null);
        if (pts.length < 2) return;

        const minX = Math.max(0, Math.min(...pts.map((p) => p.x)) - 4);
        const minY = Math.max(0, Math.min(...pts.map((p) => p.y)) - 4);
        const maxX = Math.min(pageSize.width, Math.max(...pts.map((p) => p.x)) + 4);
        const maxY = Math.min(pageSize.height, Math.max(...pts.map((p) => p.y)) + 4);
        const width = Math.max(12, Math.round((maxX - minX) * 100) / 100);
        const height = Math.max(12, Math.round((maxY - minY) * 100) / 100);

        const normalizedPath = pts.map((p) => ({
          x: Math.round((p.x - minX) * 100) / 100,
          y: Math.round((p.y - minY) * 100) / 100,
        }));

        commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.INK,
          element: {
            name: '手写签批',
            strokeColor: inkColor,
            strokeWidth: 2.2,
            paths: [normalizedPath],
            transform: {
              left: Math.round(minX * 100) / 100,
              top: Math.round(minY * 100) / 100,
              width,
              height,
            },
          } as any,
        });
      };

      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
      return;
    }

    // 3. Blank-Area Marquee Multi-Selection
    if (interactionMode === 'select' && pageSurfaceRef.current) {
      e.stopPropagation();
      selectionService.clearSelection();
      const rect = pageSurfaceRef.current.getBoundingClientRect();
      const startXPt = (e.clientX - rect.left) / zoom;
      const startYPt = (e.clientY - rect.top) / zoom;
      let latestBox: IMarqueeBox | null = null;

      const onMove = (ev: PointerEvent) => {
        const curXPt = (ev.clientX - rect.left) / zoom;
        const curYPt = (ev.clientY - rect.top) / zoom;
        const left = Math.min(startXPt, curXPt);
        const top = Math.min(startYPt, curYPt);
        const width = Math.abs(curXPt - startXPt);
        const height = Math.abs(curYPt - startYPt);
        if (width > 3 || height > 3) {
          latestBox = { left, top, width, height };
          setMarqueeBox(latestBox);
        }
      };

      const onUp = () => {
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onUp);
        setMarqueeBox(null);
        if (latestBox && (latestBox.width > 4 || latestBox.height > 4)) {
          const hitIds = elements
            .filter((el) => {
              if (isHiddenByLayer(el)) return false;
              const ex2 = el.transform.left + el.transform.width;
              const ey2 = el.transform.top + el.transform.height;
              const bx2 = latestBox!.left + latestBox!.width;
              const by2 = latestBox!.top + latestBox!.height;
              return !(ex2 < latestBox!.left || el.transform.left > bx2 || ey2 < latestBox!.top || el.transform.top > by2);
            })
            .map((el) => el.id);
          if (hitIds.length > 0) {
            selectionService.selectElements(hitIds);
          }
        }
      };

      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
    }
  };

  const startMoveElements = (e: React.PointerEvent, clickedEl: IPdfPageElement) => {
    if (interactionMode === 'pan' || interactionMode === 'ink' || interactionMode === 'crop') return;
    if (interactionMode === 'form') {
      e.stopPropagation();
      if (isLockedByLayer(clickedEl)) return;
      if (clickedEl.type === PdfElementType.CHECKBOX) {
        commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
          updates: [{ id: clickedEl.id, patch: { checked: !clickedEl.checked } as any }],
        });
      } else if (clickedEl.type === PdfElementType.CIRCLE_MARK) {
        const toggled = toggleCircleMarkState(clickedEl);
        commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
          updates: [{ id: clickedEl.id, patch: toggled as any }],
        });
      } else if (clickedEl.type === PdfElementType.SIGNATURE) {
        setSignaturePadElementId(clickedEl.id);
      } else if (clickedEl.type === PdfElementType.TEXT) {
        selectionService.selectElements([clickedEl.id], clickedEl.id);
      }
      return;
    }
    if (selState.editingElementId === clickedEl.id) return;
    e.stopPropagation();

    if (unit) {
      instanceService.focusUnit(unit.getUnitId());
    }

    let activeIds = selState.selectedElementIds;
    if (e.shiftKey) {
      selectionService.toggleSelectElement(clickedEl.id);
      return;
    }
    if (!activeIds.includes(clickedEl.id)) {
      activeIds = [clickedEl.id];
      selectionService.selectElements(activeIds);
    }

    if (isLockedByLayer(clickedEl)) return;

    const movingEls = elements.filter((item) => activeIds.includes(item.id) && !isLockedByLayer(item));
    if (movingEls.length === 0) return;
    const movingIdSet = new Set(movingEls.map((m) => m.id));
    const startMap = new Map(movingEls.map((m) => [m.id, { ...m.transform }]));

    const startClientX = e.clientX;
    const startClientY = e.clientY;
    let latestDraft: Record<string, IPdfElementTransform> = {};

    const onPointerMove = (moveEvent: PointerEvent) => {
      const dxPt = (moveEvent.clientX - startClientX) / zoom;
      const dyPt = (moveEvent.clientY - startClientY) / zoom;

      const primaryStart = startMap.get(clickedEl.id)!;
      const rawLeft = primaryStart.left + dxPt;
      const rawTop = primaryStart.top + dyPt;

      const snapped = computeSnap(movingIdSet, rawLeft, rawTop, primaryStart.width, primaryStart.height);
      const effectiveDx = snapped.left - primaryStart.left;
      const effectiveDy = snapped.top - primaryStart.top;

      const nextDraft: Record<string, IPdfElementTransform> = {};
      for (const [id, orig] of startMap.entries()) {
        nextDraft[id] = {
          ...orig,
          left: Math.round(Math.max(0, Math.min(pageSize.width - orig.width, orig.left + effectiveDx)) * 100) / 100,
          top: Math.round(Math.max(0, Math.min(pageSize.height - orig.height, orig.top + effectiveDy)) * 100) / 100,
        };
      }
      latestDraft = nextDraft;
      setDraftTransforms(nextDraft);
      setSnapGuides(snapped.guides);
    };

    const onPointerUp = () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
      setSnapGuides([]);
      setDraftTransforms({});

      const updates = Object.entries(latestDraft)
        .filter(([id, tr]) => {
          const orig = startMap.get(id);
          return orig && (Math.abs(orig.left - tr.left) > 0.05 || Math.abs(orig.top - tr.top) > 0.05);
        })
        .map(([id, tr]) => ({ id, patch: { transform: tr } }));

      if (updates.length > 0) {
        commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, { updates });
      }
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
  };

  const startResizeElement = (e: React.PointerEvent, el: IPdfPageElement, dir: ResizeHandle) => {
    e.stopPropagation();
    e.preventDefault();
    if (isLockedByLayer(el)) return;

    const orig = { ...el.transform };
    const startX = e.clientX;
    const startY = e.clientY;
    let currentTransform: IPdfElementTransform | null = null;

    const onPointerMove = (moveEvent: PointerEvent) => {
      const dx = (moveEvent.clientX - startX) / zoom;
      const dy = (moveEvent.clientY - startY) / zoom;

      let { left, top, width, height } = orig;
      const minW = 16;
      const minH = 10;

      if (dir.includes('e')) width = Math.max(minW, orig.width + dx);
      if (dir.includes('s')) height = Math.max(minH, orig.height + dy);
      if (dir.includes('w')) {
        const nextW = Math.max(minW, orig.width - dx);
        left = orig.left + (orig.width - nextW);
        width = nextW;
      }
      if (dir.includes('n')) {
        const nextH = Math.max(minH, orig.height - dy);
        top = orig.top + (orig.height - nextH);
        height = nextH;
      }

      currentTransform = {
        ...orig,
        left: Math.round(left * 100) / 100,
        top: Math.round(top * 100) / 100,
        width: Math.round(width * 100) / 100,
        height: Math.round(height * 100) / 100,
      };
      setDraftTransforms({ [el.id]: currentTransform });
    };

    const onPointerUp = () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
      setDraftTransforms({});
      if (currentTransform) {
        commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
          updates: [{ id: el.id, patch: { transform: currentTransform } }],
        });
      }
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
  };

  // 360° Rotation Handle (Shift snaps to 15° increments!)
  const startRotateElement = (e: React.PointerEvent, el: IPdfPageElement) => {
    e.stopPropagation();
    e.preventDefault();
    if (isLockedByLayer(el) || !pageSurfaceRef.current) return;

    const surfaceRect = pageSurfaceRef.current.getBoundingClientRect();
    const centerX = surfaceRect.left + (el.transform.left + el.transform.width / 2) * zoom;
    const centerY = surfaceRect.top + (el.transform.top + el.transform.height / 2) * zoom;
    let nextAngle: number | null = null;

    const onPointerMove = (moveEvent: PointerEvent) => {
      const rad = Math.atan2(moveEvent.clientY - centerY, moveEvent.clientX - centerX);
      let deg = Math.round((rad * 180) / Math.PI + 90);
      if (deg < 0) deg += 360;
      if (moveEvent.shiftKey) {
        deg = Math.round(deg / 15) * 15;
      }
      nextAngle = deg % 360;
      setDraftTransforms({ [el.id]: { ...el.transform, angle: nextAngle } });
    };

    const onPointerUp = () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
      setDraftTransforms({});
      if (nextAngle !== null) {
        commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
          updates: [{ id: el.id, patch: { transform: { ...el.transform, angle: nextAngle } } }],
        });
      }
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
  };

  const handleSurfaceDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    if (!editorEnabled || !features.datasetBinding) return;
    const rawPayload = e.dataTransfer.getData('application/x-univer-pdf-field');
    if (!rawPayload || !pageSurfaceRef.current) return;
    try {
      const fieldInfo = JSON.parse(rawPayload);
      const rect = pageSurfaceRef.current.getBoundingClientRect();
      const dropLeftPt = Math.max(0, Math.round(((e.clientX - rect.left) / zoom) * 100) / 100);
      const dropTopPt = Math.max(0, Math.round(((e.clientY - rect.top) / zoom) * 100) / 100);

      if (fieldInfo.type === 'table') {
        commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.TABLE,
          element: {
            name: fieldInfo.label,
            bindingField: fieldInfo.key,
            columns: fieldInfo.columns?.map((c: any, i: number) => ({
              id: `col-${i + 1}`,
              header: c.header,
              field: c.field,
              widthRatio: c.widthRatio ?? 1,
              align: c.align ?? 'left',
            })),
            transform: {
              left: Math.min(dropLeftPt, Math.max(0, pageSize.width - 420)),
              top: dropTopPt,
              width: Math.min(440, pageSize.width - 40),
              height: 120,
            },
          } as any,
        });
      } else if (fieldInfo.type === 'qrcode') {
        commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.QRCODE,
          element: {
            name: fieldInfo.label,
            bindingField: fieldInfo.key,
            content: `\${${fieldInfo.key}}`,
            transform: { left: dropLeftPt, top: dropTopPt, width: 80, height: 80 },
          } as any,
        });
      } else if (fieldInfo.type === 'barcode') {
        commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.BARCODE,
          element: {
            name: fieldInfo.label,
            bindingField: fieldInfo.key,
            content: String(fieldInfo.sampleValue || 'SN12345678'),
            transform: { left: dropLeftPt, top: dropTopPt, width: 160, height: 54 },
          } as any,
        });
      } else {
        commandService.syncExecuteCommand(AddPdfElementCommand.id, {
          elementType: PdfElementType.TEXT,
          element: {
            name: fieldInfo.label,
            bindingField: fieldInfo.key,
            content: `${fieldInfo.label}：\${${fieldInfo.key}}`,
            transform: { left: dropLeftPt, top: dropTopPt, width: 200, height: 26 },
          } as any,
        });
      }
    } catch {
      // Ignore invalid drag payload
    }
  };

  // Generate ruler ticks
  const rulerTicksX = useMemo(() => {
    const ticks: Array<{ posPx: number; label?: string; major: boolean }> = [];
    if (!showRuler) return ticks;
    if (displayUnit === 'mm') {
      const totalMm = Math.ceil(ptToMm(pageSize.width));
      for (let mm = 0; mm <= totalMm; mm += 5) {
        const major = mm % 20 === 0;
        ticks.push({ posPx: mm * PT_PER_MM * zoom, label: major ? String(mm) : undefined, major });
      }
    } else {
      const totalPt = Math.ceil(pageSize.width);
      for (let pt = 0; pt <= totalPt; pt += 25) {
        const major = pt % 100 === 0;
        ticks.push({ posPx: pt * zoom, label: major ? String(pt) : undefined, major });
      }
    }
    return ticks;
  }, [displayUnit, pageSize.width, showRuler, zoom]);

  const rulerTicksY = useMemo(() => {
    const ticks: Array<{ posPx: number; label?: string; major: boolean }> = [];
    if (!showRuler) return ticks;
    if (displayUnit === 'mm') {
      const totalMm = Math.ceil(ptToMm(pageSize.height));
      for (let mm = 0; mm <= totalMm; mm += 5) {
        const major = mm % 20 === 0;
        ticks.push({ posPx: mm * PT_PER_MM * zoom, label: major ? String(mm) : undefined, major });
      }
    } else {
      const totalPt = Math.ceil(pageSize.height);
      for (let pt = 0; pt <= totalPt; pt += 25) {
        const major = pt % 100 === 0;
        ticks.push({ posPx: pt * zoom, label: major ? String(pt) : undefined, major });
      }
    }
    return ticks;
  }, [displayUnit, pageSize.height, showRuler, zoom]);

  if (!currentSnapshot || !activePageId) {
    return (
      <div className="univer-pdf-empty-stage">
        <span>No active PDF document</span>
      </div>
    );
  }

  const pageWidthPx = pageSize.width * zoom;
  const pageHeightPx = pageSize.height * zoom;
  const gridStepPx = (displayUnit === 'mm' ? 10 * PT_PER_MM : 36) * zoom;
  const margins = currentSnapshot.document.margins ?? [mmToPt(10), mmToPt(10), mmToPt(10), mmToPt(10)];

  const workspaceCursor =
    interactionMode === 'pan'
      ? isPanning
        ? 'grabbing'
        : 'grab'
      : interactionMode === 'ink'
        ? 'crosshair'
        : 'default';

  return (
    <div
      className="univer-pdf-workspace"
      style={{ cursor: workspaceCursor }}
      onPointerDown={() => {
        if (unit) instanceService.focusUnit(unit.getUnitId());
        if (interactionMode === 'select') selectionService.clearSelection();
      }}
    >
      {/* Floating Top-Right Find & Replace Bar */}
      <PdfFindReplaceBar />

      {/* Floating Ink / Form Mode Banner */}
      {interactionMode === 'ink' && editorEnabled && features.ink && (
        <div className="univer-pdf-floating-mode-bar" onPointerDown={(e) => e.stopPropagation()}>
          <UiPenIcon />
          <span>自由画笔签批模式：直接在纸张上拖拽手写签名或圈阅</span>
          <input
            type="color"
            value={inkColor}
            title="画笔颜色"
            onChange={(e) =>
              void commandService.executeCommand(SetPdfInkColorOperation.id, { color: e.target.value })
            }
          />
          <button
            type="button"
            onClick={() =>
              void commandService.executeCommand(SetPdfInteractionModeOperation.id, { mode: 'select' })
            }
          >
            完成并退出画笔 (Esc)
          </button>
        </div>
      )}
      {interactionMode === 'form' && features.form && (
        <div className="univer-pdf-floating-mode-bar" onPointerDown={(e) => e.stopPropagation()}>
          <UiFormIcon />
          <span>交互式表单填写模式：直接点击复选框、单选组、下拉框或文本域填写</span>
          <button
            type="button"
            onClick={() =>
              void commandService.executeCommand(SetPdfInteractionModeOperation.id, { mode: 'select' })
            }
          >
            返回设计态 (Esc)
          </button>
        </div>
      )}
      {interactionMode === 'crop' && editorEnabled && features.cropBox && (
        <div
          className="univer-pdf-floating-mode-bar"
          data-testid="pdf-crop-mode-banner"
          onPointerDown={(e) => e.stopPropagation()}
        >
          <UiCropIcon />
          <span>页面裁切模式：拖动四角或四边控制点调整裁切区域</span>
          <button type="button" onClick={commitActiveCropBox}>
            应用裁切
          </button>
          <button type="button" onClick={resetActiveCropBox}>
            重置裁切
          </button>
          <button
            type="button"
            onClick={() =>
              void commandService.executeCommand(SetPdfInteractionModeOperation.id, { mode: 'select' })
            }
          >
            取消 (Esc)
          </button>
        </div>
      )}

      <div ref={scrollRef} className="univer-pdf-stage-scroll" onScroll={syncViewportRatio}>
        <div
          className="univer-pdf-stage-center"
          style={{
            minWidth: pageWidthPx + (showRuler ? 96 : 64),
            minHeight: pageHeightPx + (showRuler ? 96 : 64),
          }}
        >
          <div className="univer-pdf-paper-shell">
            {showRuler && (
              <>
                <div
                  className="univer-pdf-ruler-corner"
                  title="点击切换标尺单位 (mm / pt)"
                  onPointerDown={(e) => {
                    e.stopPropagation();
                    void commandService.executeCommand(SwitchPdfDisplayUnitOperation.id, {
                      unit: displayUnit === 'mm' ? 'pt' : 'mm',
                    });
                  }}
                >
                  {displayUnit}
                </div>
                <div className="univer-pdf-ruler-h" style={{ width: pageWidthPx }}>
                  {rulerTicksX.map((t, i) => (
                    <div
                      key={i}
                      className={`univer-pdf-ruler-tick-h ${t.major ? 'is-major' : ''}`}
                      style={{ left: t.posPx }}
                    >
                      {t.label && <span>{t.label}</span>}
                    </div>
                  ))}
                </div>
              </>
            )}

            <div className="univer-pdf-paper-row">
              {showRuler && (
                <div className="univer-pdf-ruler-v" style={{ height: pageHeightPx }}>
                  {rulerTicksY.map((t, i) => (
                    <div
                      key={i}
                      className={`univer-pdf-ruler-tick-v ${t.major ? 'is-major' : ''}`}
                      style={{ top: t.posPx }}
                    >
                      {t.label && <span>{t.label}</span>}
                    </div>
                  ))}
                </div>
              )}

              <div
                ref={pageSurfaceRef}
                className="univer-pdf-page-surface"
                onPointerDown={handlePagePointerDown}
                onDragOver={(e) => {
                  e.preventDefault();
                  e.dataTransfer.dropEffect = 'copy';
                }}
                onDrop={handleSurfaceDrop}
                style={{
                  width: pageWidthPx,
                  height: pageHeightPx,
                  cursor: workspaceCursor,
                  backgroundColor: activePage?.backgroundColor || '#FFFFFF',
                  backgroundImage: showGrid
                    ? `linear-gradient(to right, rgba(125,134,152,0.2) 1px, transparent 1px), linear-gradient(to bottom, rgba(125,134,152,0.2) 1px, transparent 1px)`
                    : undefined,
                  backgroundSize: showGrid ? `${gridStepPx}px ${gridStepPx}px` : undefined,
                }}
              >
                {sourceDataUri && (
                  <canvas
                    ref={bgCanvasRef}
                    className="univer-pdf-bg-canvas"
                    style={{ width: pageWidthPx, height: pageHeightPx }}
                  />
                )}

                {/* Printable Margin Safety Guides */}
                {showMargins && (
                  <div
                    className="univer-pdf-margin-guide"
                    style={{
                      top: margins[0] * zoom,
                      right: margins[1] * zoom,
                      bottom: margins[2] * zoom,
                      left: margins[3] * zoom,
                    }}
                  />
                )}

                {/* 1mm / 5mm / 10mm Millimeter Calibration Grid Overlay */}
                {showCalibrationGrid && (
                  <CalibrationGridOverlay widthPt={pageSize.width} heightPt={pageSize.height} zoom={zoom} />
                )}

                {/* Passive Page CropBox Guide Overlay (when not actively dragging crop mode) */}
                {interactionMode !== 'crop' && resolvedActiveCrop && (
                  <div
                    data-testid="pdf-passive-crop-guide"
                    style={{
                      position: 'absolute',
                      left: resolvedActiveCrop.left * zoom,
                      top: resolvedActiveCrop.top * zoom,
                      width: resolvedActiveCrop.width * zoom,
                      height: resolvedActiveCrop.height * zoom,
                      border: '1.5px dashed #2C53F1',
                      boxShadow: '0 0 0 9999px rgba(27, 28, 31, 0.08)',
                      pointerEvents: 'none',
                      zIndex: 5,
                    }}
                  />
                )}

                {/* Interactive Page Crop-Box Overlay with Shaded Outer Mask & 8 Drag Handles */}
                {interactionMode === 'crop' && editorEnabled && features.cropBox && (
                  <div
                    data-testid="pdf-canvas-crop-overlay"
                    onPointerDown={(e) => e.stopPropagation()}
                    style={{
                      position: 'absolute',
                      inset: 0,
                      zIndex: 60,
                    }}
                  >
                    {/* 4 Outer Shaded Mask Regions */}
                    <div
                      style={{
                        position: 'absolute',
                        left: 0,
                        top: 0,
                        width: pageWidthPx,
                        height: effectiveCropRect.top * zoom,
                        background: 'rgba(27, 28, 31, 0.38)',
                        pointerEvents: 'none',
                      }}
                    />
                    <div
                      style={{
                        position: 'absolute',
                        left: 0,
                        top: (effectiveCropRect.top + effectiveCropRect.height) * zoom,
                        width: pageWidthPx,
                        height: Math.max(0, pageHeightPx - (effectiveCropRect.top + effectiveCropRect.height) * zoom),
                        background: 'rgba(27, 28, 31, 0.38)',
                        pointerEvents: 'none',
                      }}
                    />
                    <div
                      style={{
                        position: 'absolute',
                        left: 0,
                        top: effectiveCropRect.top * zoom,
                        width: effectiveCropRect.left * zoom,
                        height: effectiveCropRect.height * zoom,
                        background: 'rgba(27, 28, 31, 0.38)',
                        pointerEvents: 'none',
                      }}
                    />
                    <div
                      style={{
                        position: 'absolute',
                        left: (effectiveCropRect.left + effectiveCropRect.width) * zoom,
                        top: effectiveCropRect.top * zoom,
                        width: Math.max(0, pageWidthPx - (effectiveCropRect.left + effectiveCropRect.width) * zoom),
                        height: effectiveCropRect.height * zoom,
                        background: 'rgba(27, 28, 31, 0.38)',
                        pointerEvents: 'none',
                      }}
                    />

                    {/* Dashed Crop Rectangle + 4 Corner / 4 Edge Handles + Pill */}
                    <div
                      data-testid="pdf-crop-box-rect"
                      onPointerDown={startPanCropRect}
                      style={{
                        position: 'absolute',
                        left: effectiveCropRect.left * zoom,
                        top: effectiveCropRect.top * zoom,
                        width: effectiveCropRect.width * zoom,
                        height: effectiveCropRect.height * zoom,
                        border: '2px dashed #2C53F1',
                        boxSizing: 'border-box',
                        cursor: 'move',
                      }}
                    >
                      {HANDLE_LIST.map((h) => (
                        <div
                          key={`crop-${h.dir}`}
                          data-testid={`pdf-crop-handle-${h.dir}`}
                          className="univer-pdf-resize-handle"
                          style={{
                            ...h.style,
                            width: 9,
                            height: 9,
                            background: '#2C53F1',
                            border: '1.5px solid #FFFFFF',
                            borderRadius: 2,
                            cursor: h.cursor,
                          }}
                          onPointerDown={(ev) => startResizeCropRect(ev, h.dir)}
                        />
                      ))}

                      <div
                        data-testid="pdf-crop-action-pill"
                        onPointerDown={(ev) => ev.stopPropagation()}
                        style={{
                          position: 'absolute',
                          bottom: -36,
                          right: 0,
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: 6,
                          padding: '4px 8px',
                          background: '#FFFFFF',
                          border: '1px solid #D2DAFA',
                          borderRadius: 999,
                          boxShadow: '0 4px 14px rgba(27, 28, 31, 0.16)',
                          whiteSpace: 'nowrap',
                          zIndex: 65,
                        }}
                      >
                        <span style={{ fontSize: 10.5, color: '#4E5565', fontFamily: 'monospace' }}>
                          {displayUnit === 'mm'
                            ? `${ptToMm(effectiveCropRect.width)}×${ptToMm(effectiveCropRect.height)} mm`
                            : `${Math.round(effectiveCropRect.width)}×${Math.round(effectiveCropRect.height)} pt`}
                        </span>
                        <button
                          type="button"
                          data-testid="pdf-crop-apply-btn"
                          className="univer-pdf-mini-btn is-soft-primary"
                          style={{ padding: '2px 8px', fontSize: 11 }}
                          onClick={commitActiveCropBox}
                        >
                          应用裁切
                        </button>
                        <button
                          type="button"
                          data-testid="pdf-crop-reset-btn"
                          className="univer-pdf-mini-btn is-danger"
                          style={{ padding: '2px 8px', fontSize: 11 }}
                          onClick={resetActiveCropBox}
                        >
                          重置裁切
                        </button>
                      </div>
                    </div>
                  </div>
                )}

                {elements.map((el) => {
                  if (isHiddenByLayer(el)) return null;
                  const elLocked = isLockedByLayer(el);
                  const tr = draftTransforms[el.id] ?? el.transform;
                  const isSelected = selState.selectedElementIds.includes(el.id);
                  const isEditing = selState.editingElementId === el.id;

                  const sampleData = currentSnapshot.metadata?.sampleData;
                  const effectiveHeightPt =
                    el.type === PdfElementType.TEXT && el.overflow === 'expand' && !isEditing
                      ? Math.max(
                          tr.height,
                          computeExpandedTextHeightPt(
                            { ...el, transform: tr },
                            sampleData
                              ? resolveMultiVariableText(
                                  el.content,
                                  el.bindingField && mayBeJson(sampleData[el.bindingField])
                                    ? sampleData[el.bindingField]
                                    : sampleData,
                                  sampleData
                                )
                              : el.content
                          )
                        )
                      : tr.height;

                  const flipX = Boolean(tr.flipX ?? el.flipX);
                  const flipY = Boolean(tr.flipY ?? el.flipY);
                  const transformParts = [
                    tr.angle ? `rotate(${tr.angle}deg)` : '',
                    flipX ? 'scaleX(-1)' : '',
                    flipY ? 'scaleY(-1)' : '',
                  ].filter(Boolean);

                  return (
                    <div
                      key={el.id}
                      className={`univer-pdf-element ${isSelected && editorEnabled ? 'is-selected' : ''} ${elLocked ? 'is-locked' : ''}`}
                      style={{
                        left: tr.left * zoom,
                        top: tr.top * zoom,
                        width: tr.width * zoom,
                        height: effectiveHeightPt * zoom,
                        transform: transformParts.length > 0 ? transformParts.join(' ') : undefined,
                        opacity:
                          (el.type === PdfElementType.SHAPE && el.shapeType === 'highlight') ||
                          (el.type === PdfElementType.ANNOTATION && el.annotationType === 'highlight')
                            ? 1
                            : (el.opacity ?? 1),
                        cursor: interactionMode === 'pan' ? 'grab' : interactionMode === 'ink' ? 'crosshair' : undefined,
                      }}
                      onPointerDown={(e) => {
                        if (!editorEnabled && interactionMode !== 'form') return;
                        startMoveElements(e, el);
                      }}
                      onDoubleClick={(e) => {
                        e.stopPropagation();
                        if (!editorEnabled) return;
                        if ((el.type === PdfElementType.TEXT || el.type === PdfElementType.LIST) && !elLocked) {
                          selectionService.selectElements([el.id], el.id);
                        } else if (el.type === PdfElementType.SIGNATURE && !elLocked) {
                          selectionService.selectElements([el.id]);
                          setSignaturePadElementId(el.id);
                        } else if (el.type === PdfElementType.IMAGE && !elLocked) {
                          selectionService.selectElements([el.id]);
                          triggerDirectImageUpload(el.id);
                        } else {
                          selectionService.selectElements([el.id]);
                          openPdfInspectorSidebar(sidebarService);
                        }
                      }}
                    >
                      {/* Binding Field Pill (only shown when datasetBinding feature is enabled) */}
                      {features.datasetBinding && el.bindingField && isSelected && editorEnabled && (
                        <div className="univer-pdf-binding-badge" title={`Bound dataset field: ${el.bindingField}`}>
                          {`\${${el.bindingField}}`}
                        </div>
                      )}

                      {/* Hyperlink Action Indicator Pill */}
                      {isSelected &&
                        editorEnabled &&
                        (el.linkUrl || el.linkDest || typeof el.linkPageIndex === 'number') && (
                          <div
                            style={{
                              position: 'absolute',
                              bottom: -18,
                              left: 0,
                              display: 'inline-flex',
                              alignItems: 'center',
                              gap: 3,
                              fontSize: 10,
                              padding: '1px 5px',
                              borderRadius: 3,
                              background: '#F3F5FF',
                              color: '#2C53F1',
                              border: '1px solid #D2DAFA',
                              whiteSpace: 'nowrap',
                              pointerEvents: 'none',
                              zIndex: 25,
                            }}
                          >
                            <UiLinkIcon style={{ width: 11, height: 11 }} />
                            <span>
                              {el.linkUrl
                                ? el.linkUrl
                                : el.linkDest
                                  ? `#${el.linkDest.replace(/^#/, '')}`
                                  : `跳转第 ${(el.linkPageIndex ?? 0) + 1} 页`}
                            </span>
                          </div>
                        )}

                      {/* Quick Inspector Trigger when single selected */}
                      {editorEnabled && isSelected && selState.selectedElementIds.length === 1 && !isEditing && (
                        <button
                          type="button"
                          className="univer-pdf-quick-prop-btn"
                          title="打开右侧属性与绑定面板"
                          onPointerDown={(e) => {
                            e.stopPropagation();
                            openPdfInspectorSidebar(sidebarService);
                          }}
                        >
                          <UiSettingsIcon />
                        </button>
                      )}

                      {/* 360° Rotation Handle */}
                      {editorEnabled && isSelected && selState.selectedElementIds.length === 1 && !isEditing && !elLocked && (
                        <div
                          className="univer-pdf-rotate-handle"
                          title={`拖拽旋转角度 (${tr.angle ?? 0}°，按住 Shift 15° 吸附)`}
                          onPointerDown={(e) => startRotateElement(e, el)}
                        >
                          <UiRotateIcon />
                        </div>
                      )}

                      {/* Element Content Renderer */}
                      {el.type === PdfElementType.TEXT && (
                        <TextElementView
                          element={el}
                          sampleData={sampleData}
                          zoom={zoom}
                          isEditing={isEditing}
                          onCommit={(nextContent) => {
                            selectionService.setEditingElement(null);
                            if (nextContent !== el.content) {
                              commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
                                updates: [{ id: el.id, patch: { content: nextContent } as any }],
                              });
                            }
                          }}
                        />
                      )}

                      {el.type === PdfElementType.LIST && (
                        <ListElementView
                          element={el}
                          zoom={zoom}
                          isEditing={isEditing}
                          onCommit={(nextItems) => {
                            selectionService.setEditingElement(null);
                            commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
                              updates: [{ id: el.id, patch: { items: nextItems } as any }],
                            });
                          }}
                        />
                      )}

                      {el.type === PdfElementType.IMAGE && (() => {
                        const resolvedSrc =
                          el.src ||
                          (el.resourceId && currentSnapshot.resourceBindings?.[el.resourceId]?.dataUri) ||
                          '';
                        const crop = el.crop ? normalizeImageCrop(el.crop) : null;
                        const hasCrop = Boolean(
                          crop && (crop.left > 0 || crop.top > 0 || crop.right > 0 || crop.bottom > 0)
                        );
                        const visW = crop ? Math.max(0.05, 1 - crop.left - crop.right) : 1;
                        const visH = crop ? Math.max(0.05, 1 - crop.top - crop.bottom) : 1;
                        return (
                          <div
                            className="univer-pdf-image-box"
                            style={{
                              position: 'relative',
                              overflow: 'hidden',
                              border: el.borderWidth
                                ? `${el.borderWidth * zoom}px solid ${el.borderColor || '#E3E5EA'}`
                                : undefined,
                              borderRadius: (el.borderRadius ?? 0) * zoom,
                            }}
                          >
                            {resolvedSrc ? (
                              <img
                                src={resolvedSrc}
                                alt={el.altText || el.name || 'image'}
                                draggable={false}
                                style={
                                  hasCrop && crop
                                    ? {
                                        position: 'absolute',
                                        left: `${-(crop.left / visW) * 100}%`,
                                        top: `${-(crop.top / visH) * 100}%`,
                                        width: `${(1 / visW) * 100}%`,
                                        height: `${(1 / visH) * 100}%`,
                                        maxWidth: 'none',
                                        maxHeight: 'none',
                                        objectFit: 'fill',
                                      }
                                    : {
                                        width: '100%',
                                        height: '100%',
                                        objectFit: el.fit || 'contain',
                                      }
                                }
                              />
                            ) : (
                              <div className="univer-pdf-placeholder">
                                <span>双击在右侧上传图片</span>
                              </div>
                            )}
                          </div>
                        );
                      })()}

                      {el.type === PdfElementType.QRCODE && (
                        <QrPreview content={el.content} fg={el.foregroundColor} bg={el.backgroundColor} />
                      )}

                      {el.type === PdfElementType.BARCODE && <BarcodePreview element={el} />}

                      {el.type === PdfElementType.SHAPE && <ShapeElementView element={el} zoom={zoom} />}

                      {el.type === PdfElementType.LINE && <LineElementView element={el} zoom={zoom} />}

                      {el.type === PdfElementType.ELLIPSE && <EllipseElementView element={el} zoom={zoom} />}

                      {el.type === PdfElementType.POLYGON && <PolygonElementView element={el} zoom={zoom} />}

                      {el.type === PdfElementType.STAMP && <StampElementView element={el} zoom={zoom} />}

                      {el.type === PdfElementType.INK && <InkElementView element={el} zoom={zoom} />}

                      {el.type === PdfElementType.SVG && <SvgElementView element={el} />}

                      {el.type === PdfElementType.CHECKBOX && (
                        <CheckboxElementView
                          element={el}
                          zoom={zoom}
                          interactive={interactionMode === 'form' && !elLocked}
                          onToggle={() => {
                            if (elLocked) return;
                            commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
                              updates: [{ id: el.id, patch: { checked: !el.checked } as any }],
                            });
                          }}
                        />
                      )}

                      {el.type === PdfElementType.CIRCLE_MARK && (
                        <CircleMarkElementView
                          element={el}
                          zoom={zoom}
                          interactive={interactionMode === 'form' && !elLocked}
                          onToggle={() => {
                            if (elLocked) return;
                            const toggled = toggleCircleMarkState(el);
                            commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
                              updates: [{ id: el.id, patch: toggled as any }],
                            });
                          }}
                        />
                      )}

                      {el.type === PdfElementType.DATE_TIME && (
                        <DateTimeElementView
                          element={el}
                          zoom={zoom}
                          interactive={interactionMode === 'form' && !elLocked}
                          onChangeValue={(nextVal) => {
                            if (elLocked) return;
                            commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
                              updates: [{ id: el.id, patch: { value: nextVal } as any }],
                            });
                          }}
                        />
                      )}

                      {el.type === PdfElementType.RADIO_GROUP && (
                        <RadioGroupElementView
                          element={el}
                          zoom={zoom}
                          interactive={interactionMode === 'form' && !elLocked}
                          onSelect={(val) => {
                            if (elLocked) return;
                            commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
                              updates: [{ id: el.id, patch: { value: val } as any }],
                            });
                          }}
                        />
                      )}

                      {el.type === PdfElementType.SELECT && (
                        <SelectElementView
                          element={el}
                          zoom={zoom}
                          interactive={interactionMode === 'form' && !elLocked}
                          onSelect={(val) => {
                            if (elLocked) return;
                            commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
                              updates: [{ id: el.id, patch: { value: val } as any }],
                            });
                          }}
                        />
                      )}

                      {el.type === PdfElementType.SIGNATURE && (
                        <SignatureElementView element={el} zoom={zoom} />
                      )}

                      {el.type === PdfElementType.TABLE && (
                        <TableElementView element={el} pageHeight={pageSize.height} zoom={zoom} />
                      )}

                      {el.type === PdfElementType.ANNOTATION && (
                        <AnnotationElementView element={el} zoom={zoom} isSelected={isSelected} />
                      )}

                      {el.type === PdfElementType.REDACTION && (
                        <RedactionElementView element={el} zoom={zoom} />
                      )}

                      {/* Univer Transformer 8-direction Resize Handles */}
                      {isSelected &&
                        !isEditing &&
                        !elLocked &&
                        HANDLE_LIST.map((h) => (
                          <div
                            key={h.dir}
                            className="univer-pdf-resize-handle"
                            style={{ ...h.style, cursor: h.cursor }}
                            onPointerDown={(e) => startResizeElement(e, el, h.dir)}
                          />
                        ))}
                    </div>
                  );
                })}

                {/* Active Find & Replace Match Highlight Box */}
                {searchHighlight && searchHighlight.pageId === activePageId && (
                  <div
                    className="univer-pdf-search-highlight-box"
                    data-testid="pdf-search-highlight-box"
                    style={{
                      left: searchHighlight.left * zoom - 2,
                      top: searchHighlight.top * zoom - 2,
                      width: Math.max(12, searchHighlight.width * zoom + 4),
                      height: Math.max(12, searchHighlight.height * zoom + 4),
                    }}
                  />
                )}

                {/* Live Freehand Ink Stroke Preview */}
                {liveInkPoints && liveInkPoints.length > 1 && (
                  <svg
                    style={{
                      position: 'absolute',
                      inset: 0,
                      width: pageWidthPx,
                      height: pageHeightPx,
                      pointerEvents: 'none',
                      zIndex: 45,
                    }}
                  >
                    <polyline
                      fill="none"
                      stroke={inkColor}
                      strokeWidth={2.2 * zoom}
                      strokeLinecap="round"
                      strokeLinejoin="round"
                      points={liveInkPoints.map((p) => `${p.x * zoom},${p.y * zoom}`).join(' ')}
                    />
                  </svg>
                )}

                {/* Rubber-band Marquee Selection Box */}
                {marqueeBox && (
                  <div
                    className="univer-pdf-marquee-box"
                    style={{
                      left: marqueeBox.left * zoom,
                      top: marqueeBox.top * zoom,
                      width: marqueeBox.width * zoom,
                      height: marqueeBox.height * zoom,
                    }}
                  />
                )}

                {/* Smart Magnetic Alignment & Equal-Gap Distribution Guides */}
                {snapGuides.map((g, idx) => {
                  if (g.kind === 'gap' && g.gapStartPt !== undefined && g.gapEndPt !== undefined) {
                    const startPx = Math.min(g.gapStartPt, g.gapEndPt) * zoom;
                    const endPx = Math.max(g.gapStartPt, g.gapEndPt) * zoom;
                    const spanPx = Math.max(2, endPx - startPx);
                    const crossPx = (g.crossPosPt ?? (g.axis === 'x' ? pageSize.height / 2 : pageSize.width / 2)) * zoom;
                    return g.axis === 'x' ? (
                      <div
                        key={`gapx-${idx}`}
                        style={{
                          position: 'absolute',
                          left: startPx,
                          top: crossPx - 4,
                          width: spanPx,
                          height: 8,
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'center',
                          pointerEvents: 'none',
                          zIndex: 48,
                        }}
                      >
                        <div
                          style={{
                            position: 'absolute',
                            left: 0,
                            right: 0,
                            top: 3.5,
                            borderTop: '1px dashed #2C53F1',
                          }}
                        />
                        <div style={{ position: 'absolute', left: 0, top: 0, bottom: 0, width: 1, background: '#2C53F1' }} />
                        <div style={{ position: 'absolute', right: 0, top: 0, bottom: 0, width: 1, background: '#2C53F1' }} />
                      </div>
                    ) : (
                      <div
                        key={`gapy-${idx}`}
                        style={{
                          position: 'absolute',
                          left: crossPx - 4,
                          top: startPx,
                          width: 8,
                          height: spanPx,
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'center',
                          pointerEvents: 'none',
                          zIndex: 48,
                        }}
                      >
                        <div
                          style={{
                            position: 'absolute',
                            top: 0,
                            bottom: 0,
                            left: 3.5,
                            borderLeft: '1px dashed #2C53F1',
                          }}
                        />
                        <div style={{ position: 'absolute', top: 0, left: 0, right: 0, height: 1, background: '#2C53F1' }} />
                        <div style={{ position: 'absolute', bottom: 0, left: 0, right: 0, height: 1, background: '#2C53F1' }} />
                      </div>
                    );
                  }
                  return g.axis === 'x' ? (
                    <div key={`gx-${idx}`} className="univer-pdf-snap-guide-v" style={{ left: g.posPt * zoom }} />
                  ) : (
                    <div key={`gy-${idx}`} className="univer-pdf-snap-guide-h" style={{ top: g.posPt * zoom }} />
                  );
                })}
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Handwritten Signature Pad Modal */}
      {signaturePadElementId && (() => {
        const sigTarget = elements.find(
          (item): item is IPdfSignatureElement =>
            item.id === signaturePadElementId && item.type === PdfElementType.SIGNATURE
        );
        if (!sigTarget) return null;
        return (
          <SignaturePadModal
            element={sigTarget}
            onClose={() => setSignaturePadElementId(null)}
            onConfirm={(pngDataUri, signerName) => {
              commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
                updates: [
                  {
                    id: sigTarget.id,
                    patch: {
                      signatureDataUri: pngDataUri,
                      signedAt: new Date().toISOString(),
                      ...(signerName ? { signerName } : {}),
                    } as Partial<IPdfSignatureElement>,
                  },
                ],
              });
              setSignaturePadElementId(null);
            }}
          />
        );
      })()}
    </div>
  );
};

function formatCssTextDecoration(underline?: boolean, strikethrough?: boolean): string {
  const parts: string[] = [];
  if (underline) parts.push('underline');
  if (strikethrough) parts.push('line-through');
  return parts.length > 0 ? parts.join(' ') : 'none';
}

const TextElementView: React.FC<{
  element: IPdfTextElement;
  sampleData?: Record<string, unknown>;
  zoom: number;
  isEditing: boolean;
  onCommit: (next: string) => void;
}> = ({ element, sampleData, zoom, isEditing, onCommit }) => {
  const selectionService = useDependency(IPdfSelectionService);
  const [draft, setDraft] = useState(element.content);
  const draftRef = useRef(draft);
  const onCommitRef = useRef(onCommit);
  const committedRef = useRef(false);

  draftRef.current = draft;
  onCommitRef.current = onCommit;

  useEffect(() => {
    setDraft(element.content);
    if (isEditing) {
      committedRef.current = false;
    }
  }, [element.content, isEditing]);

  useEffect(() => {
    if (!isEditing) return;
    const disposable = selectionService.registerActiveEditorCommitter(() => {
      if (!committedRef.current) {
        committedRef.current = true;
        onCommitRef.current(draftRef.current);
      }
    });
    return () => disposable.dispose();
  }, [isEditing, selectionService]);

  const resolvedDisplayContent = useMemo(() => {
    if (!sampleData) return element.content;
    const key = element.formFieldName || element.fieldKey || element.bindingField;
    const bound = key ? sampleData[key] : undefined;
    if (bound !== undefined && bound !== null) {
      if (mayBeJson(bound) || (typeof bound === 'object' && !Array.isArray(bound))) {
        return resolveMultiVariableText(element.content, bound, sampleData);
      }
    }
    return resolveMultiVariableText(element.content, sampleData);
  }, [element.bindingField, element.content, element.fieldKey, element.formFieldName, sampleData]);

  const st = element.style;
  const hasDynFont = Boolean(
    element.dynamicFontSize &&
      Number.isFinite(element.dynamicFontSize.min) &&
      Number.isFinite(element.dynamicFontSize.max)
  );
  const shouldShrink =
    !hasDynFont &&
    (element.overflow === 'shrink' || (element.autoFitFontSize && element.overflow !== 'expand'));
  const effectivePt = hasDynFont
    ? computeDynamicFontSize(
        resolvedDisplayContent,
        element.transform.width,
        element.transform.height,
        element.dynamicFontSize!,
        st
      )
    : shouldShrink
      ? computeAutoFitFontSize(
          resolvedDisplayContent,
          element.transform.width,
          element.transform.height,
          st?.fontSize ?? 12,
          element.minFontSize ?? 6,
          st?.padding ?? 4,
          st?.lineHeight ?? 1.4
        )
      : (st?.fontSize ?? 12);
  const fontSizePx = effectivePt * zoom;
  const paddingPx = (st?.padding ?? 4) * zoom;
  const letterSpacingPx = st?.characterSpacing ? `${st.characterSpacing * zoom}px` : undefined;
  const textDeco = formatCssTextDecoration(st?.underline, st?.strikethrough);
  const justifyContent =
    st?.verticalAlign === 'middle' ? 'center' : st?.verticalAlign === 'bottom' ? 'flex-end' : 'flex-start';

  if (isEditing) {
    return (
      <textarea
        autoFocus
        className="univer-pdf-inline-textarea"
        value={draft}
        onChange={(e) => {
          draftRef.current = e.target.value;
          setDraft(e.target.value);
        }}
        onBlur={() => {
          if (!committedRef.current) {
            committedRef.current = true;
            onCommit(draftRef.current);
          }
        }}
        onPointerDown={(e) => e.stopPropagation()}
        style={{
          fontSize: fontSizePx,
          fontFamily: st?.fontFamily || 'inherit',
          fontWeight: st?.fontWeight || 'normal',
          fontStyle: st?.italic ? 'italic' : 'normal',
          textDecoration: textDeco,
          letterSpacing: letterSpacingPx,
          color: st?.color || '#1B1C1F',
          backgroundColor: st?.backgroundColor || '#FFFFFF',
          textAlign: st?.textAlign || 'left',
          lineHeight: st?.lineHeight ?? 1.4,
          padding: paddingPx,
        }}
      />
    );
  }

  return (
    <div
      className="univer-pdf-text-box"
      style={{
        fontSize: fontSizePx,
        fontFamily: st?.fontFamily || 'inherit',
        fontWeight: st?.fontWeight || 'normal',
        fontStyle: st?.italic ? 'italic' : 'normal',
        textDecoration: textDeco,
        letterSpacing: letterSpacingPx,
        color: st?.color || '#1B1C1F',
        backgroundColor: st?.backgroundColor || 'transparent',
        border: st?.borderWidth ? `${st.borderWidth * zoom}px solid ${st.borderColor || '#E3E5EA'}` : undefined,
        borderRadius: (st?.borderRadius ?? 0) * zoom,
        textAlign: st?.textAlign || 'left',
        lineHeight: st?.lineHeight ?? 1.4,
        padding: paddingPx,
        justifyContent,
      }}
    >
      <div
        style={{
          width: '100%',
          whiteSpace: element.dynamicFontSize?.fit === 'horizontal' ? 'pre' : 'pre-wrap',
          wordBreak: element.dynamicFontSize?.fit === 'horizontal' ? 'normal' : 'break-word',
          ...(element.columns && element.columns > 1
            ? {
                columnCount: Math.min(3, Math.max(1, Math.floor(element.columns))),
                columnGap: (element.columnGapPt ?? 12) * zoom,
              }
            : {}),
        }}
      >
        {element.richSpans && element.richSpans.length > 0
          ? element.richSpans.map((span, idx) => (
              <span
                key={idx}
                style={{
                  fontWeight: span.bold ? 'bold' : st?.fontWeight || 'normal',
                  fontStyle: span.italic ? 'italic' : st?.italic ? 'italic' : 'normal',
                  textDecoration: formatCssTextDecoration(
                    span.underline ?? st?.underline,
                    span.strikethrough ?? st?.strikethrough
                  ),
                  color: span.color || st?.color || '#1B1C1F',
                  backgroundColor: span.backgroundColor,
                  fontSize: span.fontSize ? span.fontSize * zoom : fontSizePx,
                }}
              >
                {sampleData ? resolveMultiVariableText(span.text, sampleData) : span.text}
              </span>
            ))
          : resolvedDisplayContent}
      </div>
    </div>
  );
};

const ListElementView: React.FC<{
  element: IPdfListElement;
  zoom: number;
  isEditing: boolean;
  onCommit: (next: string[]) => void;
}> = ({ element, zoom, isEditing, onCommit }) => {
  const selectionService = useDependency(IPdfSelectionService);
  const [draft, setDraft] = useState(element.items.join('\n'));
  const draftRef = useRef(draft);
  const onCommitRef = useRef(onCommit);
  const committedRef = useRef(false);

  draftRef.current = draft;
  onCommitRef.current = onCommit;

  useEffect(() => {
    setDraft(element.items.join('\n'));
    if (isEditing) {
      committedRef.current = false;
    }
  }, [element.items, isEditing]);

  useEffect(() => {
    if (!isEditing) return;
    const disposable = selectionService.registerActiveEditorCommitter(() => {
      if (!committedRef.current) {
        committedRef.current = true;
        onCommitRef.current(
          draftRef.current.split('\n').filter((s) => s.trim().length > 0)
        );
      }
    });
    return () => disposable.dispose();
  }, [isEditing, selectionService]);

  const st = element.style;
  const fontSizePx = (st?.fontSize ?? 10.5) * zoom;
  const paddingPx = (st?.padding ?? 6) * zoom;
  const formattedRows = useMemo(
    () => formatPdfListItemRows(element),
    [
      element.items,
      element.listType,
      element.presetId,
      element.listPreset,
      element.startNumber,
      element.itemLevels,
      element.itemChecked,
    ]
  );

  if (isEditing) {
    return (
      <textarea
        autoFocus
        className="univer-pdf-inline-textarea"
        value={draft}
        onChange={(e) => {
          draftRef.current = e.target.value;
          setDraft(e.target.value);
        }}
        onBlur={() => {
          if (!committedRef.current) {
            committedRef.current = true;
            onCommit(draftRef.current.split('\n').filter((s) => s.trim().length > 0));
          }
        }}
        onPointerDown={(e) => e.stopPropagation()}
        style={{ fontSize: fontSizePx, padding: paddingPx }}
      />
    );
  }

  return (
    <div
      className="univer-pdf-text-box"
      data-testid={`pdf-canvas-list-${element.id}`}
      data-list-preset={element.listPreset ?? element.presetId ?? element.listType}
      style={{
        fontSize: fontSizePx,
        color: st?.color || '#31363F',
        backgroundColor: st?.backgroundColor || 'transparent',
        lineHeight: st?.lineHeight ?? 1.55,
        padding: paddingPx,
      }}
    >
      {formattedRows.map((row, idx) => (
        <div
          key={idx}
          data-testid={`pdf-canvas-list-item-${idx}`}
          data-list-marker={row.marker}
          data-list-level={row.level}
          style={{
            display: 'flex',
            alignItems: 'center',
            gap: 5 * zoom,
            paddingLeft: row.level * 14 * zoom,
          }}
        >
          <span
            className="univer-pdf-list-marker"
            style={{
              fontWeight: 600,
              color: st?.color || '#2C53F1',
              display: 'inline-flex',
              alignItems: 'center',
              flexShrink: 0,
            }}
          >
            {row.marker}
          </span>
          <span>{row.text}</span>
        </div>
      ))}
    </div>
  );
};

const StampElementView: React.FC<{ element: IPdfStampElement; zoom: number }> = ({ element, zoom }) => {
  if (element.svgContent) {
    const dataUrl = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(element.svgContent)}`;
    return (
      <img
        src={dataUrl}
        alt={element.name || element.primaryText || 'Stamp'}
        draggable={false}
        style={{ width: '100%', height: '100%', objectFit: 'contain' }}
      />
    );
  }
  const color = element.color || '#dc2626';
  const isRect = element.stampShape === 'rect';
  const isPill = element.stampShape === 'pill';
  const outerRadius = isPill ? 999 : isRect ? 4 * zoom : '50%';
  const innerRadius = isPill ? 999 : isRect ? 2 * zoom : '50%';
  const metaLine = [element.signer, element.dateText].filter(Boolean).join(' · ');
  return (
    <div
      style={{
        width: '100%',
        height: '100%',
        boxSizing: 'border-box',
        border: `${2.2 * zoom}px solid ${color}`,
        borderRadius: outerRadius,
        padding: 3 * zoom,
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        color,
      }}
    >
      <div
        style={{
          width: '100%',
          height: '100%',
          border: `${0.9 * zoom}px solid ${color}`,
          borderRadius: innerRadius,
          display: 'flex',
          flexDirection: 'column',
          alignItems: 'center',
          justifyContent: 'center',
          textAlign: 'center',
          padding: 4 * zoom,
          boxSizing: 'border-box',
        }}
      >
        <div style={{ fontSize: 10.5 * zoom, fontWeight: 700, letterSpacing: 0.5 }}>{element.primaryText}</div>
        <svg viewBox="0 0 16 16" width={12 * zoom} height={12 * zoom} fill={color} style={{ margin: '1px 0' }}>
          <polygon points="8,1.5 9.9,5.8 14.5,6.2 11,9.3 12.1,13.8 8,11.4 3.9,13.8 5,9.3 1.5,6.2 6.1,5.8" />
        </svg>
        {element.secondaryText && (
          <div style={{ fontSize: 8 * zoom, fontWeight: 600 }}>{element.secondaryText}</div>
        )}
        {metaLine && (
          <div style={{ fontSize: 7.5 * zoom, marginTop: 1 }}>{metaLine}</div>
        )}
      </div>
    </div>
  );
};

const InkElementView: React.FC<{ element: IPdfInkElement; zoom: number }> = ({ element, zoom }) => {
  return (
    <svg style={{ width: '100%', height: '100%', overflow: 'visible', pointerEvents: 'none' }}>
      {element.paths.map((pts, idx) => (
        <polyline
          key={idx}
          fill="none"
          stroke={element.strokeColor || '#ef4444'}
          strokeWidth={(element.strokeWidth ?? 2.2) * zoom}
          strokeLinecap="round"
          strokeLinejoin="round"
          points={pts.map((p) => `${p.x * zoom},${p.y * zoom}`).join(' ')}
        />
      ))}
    </svg>
  );
};

const SvgElementView: React.FC<{ element: IPdfSvgElement }> = ({ element }) => {
  const dataUrl = useMemo(
    () => `data:image/svg+xml;charset=utf-8,${encodeURIComponent(element.svgContent || '<svg/>')}`,
    [element.svgContent]
  );
  return (
    <img
      src={dataUrl}
      alt={element.name || 'SVG'}
      draggable={false}
      style={{ width: '100%', height: '100%', objectFit: 'contain' }}
    />
  );
};

const CheckboxElementView: React.FC<{
  element: IPdfCheckboxElement;
  zoom: number;
  interactive: boolean;
  onToggle: () => void;
}> = ({ element, zoom, interactive, onToggle }) => (
  <div
    onClick={(e) => {
      if (interactive) {
        e.stopPropagation();
        onToggle();
      }
    }}
    style={{
      width: '100%',
      height: '100%',
      display: 'flex',
      alignItems: 'center',
      gap: 5 * zoom,
      padding: `0 ${4 * zoom}px`,
      fontSize: (element.style?.fontSize ?? 10.5) * zoom,
      color: element.style?.color || '#1B1C1F',
      cursor: interactive ? 'pointer' : undefined,
      boxSizing: 'border-box',
    }}
  >
    <span
      style={{
        width: 12 * zoom,
        height: 12 * zoom,
        borderRadius: 2 * zoom,
        border: `1.5px solid ${element.checked ? '#2C53F1' : '#7D8698'}`,
        background: element.checked ? '#2C53F1' : '#FFFFFF',
        color: '#FFFFFF',
        display: 'inline-flex',
        alignItems: 'center',
        justifyContent: 'center',
        flexShrink: 0,
      }}
    >
      {element.checked && (
        <svg viewBox="0 0 12 12" width={9 * zoom} height={9 * zoom} fill="none" stroke="currentColor" strokeWidth="1.8">
          <path d="M2.2 6.2L4.8 8.8L9.8 3.4" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      )}
    </span>
    <span style={{ whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{element.label}</span>
  </div>
);

const RadioGroupElementView: React.FC<{
  element: IPdfRadioGroupElement;
  zoom: number;
  interactive: boolean;
  onSelect: (val: string) => void;
}> = ({ element, zoom, interactive, onSelect }) => (
  <div
    style={{
      width: '100%',
      height: '100%',
      display: 'flex',
      flexDirection: element.direction === 'vertical' ? 'column' : 'row',
      alignItems: element.direction === 'vertical' ? 'flex-start' : 'center',
      justifyContent: 'center',
      gap: 8 * zoom,
      padding: `0 ${4 * zoom}px`,
      fontSize: (element.style?.fontSize ?? 10) * zoom,
      color: element.style?.color || '#1B1C1F',
      boxSizing: 'border-box',
    }}
  >
    {(element.options ?? []).map((opt) => {
      const active = element.value === opt;
      return (
        <span
          key={opt}
          onPointerDown={(e) => {
            if (interactive) {
              e.stopPropagation();
              onSelect(opt);
            }
          }}
          style={{
            display: 'inline-flex',
            alignItems: 'center',
            gap: 3.5 * zoom,
            cursor: interactive ? 'pointer' : undefined,
            color: active ? '#2C53F1' : '#31363F',
            fontWeight: active ? 600 : 400,
          }}
        >
          <svg viewBox="0 0 14 14" width={11 * zoom} height={11 * zoom} fill="none" stroke="currentColor" strokeWidth="1.5">
            <circle cx="7" cy="7" r="5.2" />
            {active && <circle cx="7" cy="7" r="2.6" fill="currentColor" stroke="none" />}
          </svg>
          <span>{opt}</span>
        </span>
      );
    })}
  </div>
);

const SelectElementView: React.FC<{
  element: IPdfSelectElement;
  zoom: number;
  interactive: boolean;
  onSelect: (val: string) => void;
}> = ({ element, zoom, interactive, onSelect }) => {
  if (interactive) {
    return (
      <select
        value={element.value}
        onPointerDown={(e) => e.stopPropagation()}
        onChange={(e) => onSelect(e.target.value)}
        style={{
          width: '100%',
          height: '100%',
          fontSize: (element.style?.fontSize ?? 10.5) * zoom,
          border: '1px solid #2C53F1',
          borderRadius: 3 * zoom,
          padding: `0 ${4 * zoom}px`,
          color: '#1B1C1F',
          background: '#FFFFFF',
        }}
      >
        {(element.options ?? []).map((opt) => (
          <option key={opt} value={opt}>
            {opt}
          </option>
        ))}
      </select>
    );
  }
  return (
    <div
      style={{
        width: '100%',
        height: '100%',
        border: '1px solid #D5D8DF',
        borderRadius: 3 * zoom,
        padding: `0 ${6 * zoom}px`,
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'space-between',
        fontSize: (element.style?.fontSize ?? 10.5) * zoom,
        color: element.value ? '#1B1C1F' : '#7D8698',
        background: '#FFFFFF',
        boxSizing: 'border-box',
      }}
    >
      <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
        {element.value || element.placeholder || '请选择'}
      </span>
      <svg viewBox="0 0 12 12" width={10 * zoom} height={10 * zoom} fill="none" stroke="#4E5565" strokeWidth="1.6">
        <path d="M3 4.5L6 7.5L9 4.5" strokeLinecap="round" strokeLinejoin="round" />
      </svg>
    </div>
  );
};

const CalibrationGridOverlay: React.FC<{ widthPt: number; heightPt: number; zoom: number }> = ({
  widthPt,
  heightPt,
  zoom,
}) => {
  const maxXMm = Math.floor(ptToMm(widthPt));
  const maxYMm = Math.floor(ptToMm(heightPt));
  const wPx = widthPt * zoom;
  const hPx = heightPt * zoom;

  const linesX: React.ReactNode[] = [];
  for (let mm = 0; mm <= maxXMm; mm += 5) {
    const x = mmToPt(mm) * zoom;
    const major = mm % 10 === 0;
    linesX.push(
      <line
        key={`cx-${mm}`}
        x1={x}
        y1={0}
        x2={x}
        y2={hPx}
        stroke={major ? 'rgba(44, 83, 241, 0.26)' : 'rgba(125, 134, 152, 0.24)'}
        strokeWidth={major ? 0.9 : 0.6}
        strokeDasharray={major ? undefined : '3,3'}
      />
    );
    if (major && mm > 0) {
      linesX.push(
        <text key={`tx-${mm}`} x={x + 2} y={10} fontSize={8} fill="rgba(78, 85, 101, 0.78)">
          {mm}
        </text>
      );
    }
  }

  const linesY: React.ReactNode[] = [];
  for (let mm = 0; mm <= maxYMm; mm += 5) {
    const y = mmToPt(mm) * zoom;
    const major = mm % 10 === 0;
    linesY.push(
      <line
        key={`cy-${mm}`}
        x1={0}
        y1={y}
        x2={wPx}
        y2={y}
        stroke={major ? 'rgba(44, 83, 241, 0.26)' : 'rgba(125, 134, 152, 0.24)'}
        strokeWidth={major ? 0.9 : 0.6}
        strokeDasharray={major ? undefined : '3,3'}
      />
    );
    if (major && mm > 0) {
      linesY.push(
        <text key={`ty-${mm}`} x={2} y={y - 2} fontSize={8} fill="rgba(78, 85, 101, 0.78)">
          {mm}
        </text>
      );
    }
  }

  return (
    <svg
      style={{
        position: 'absolute',
        inset: 0,
        width: wPx,
        height: hPx,
        pointerEvents: 'none',
        zIndex: 4,
      }}
    >
      {linesX}
      {linesY}
    </svg>
  );
};

const LineVectorSvg: React.FC<{
  widthPx: number;
  heightPx: number;
  strokeColor?: string;
  strokeWidthPt?: number;
  dashArray?: number[];
  startArrow?: boolean;
  endArrow?: boolean;
  zoom: number;
}> = ({ widthPx, heightPx, strokeColor, strokeWidthPt, dashArray, startArrow, endArrow, zoom }) => {
  const color = strokeColor || '#2C53F1';
  const swPx = Math.max(1, (strokeWidthPt ?? 1.5) * zoom);
  const midY = heightPx / 2;
  const arrowLen = Math.min(widthPx * 0.35, Math.max(6 * zoom, swPx * 3.8));
  const arrowHalfW = arrowLen * 0.56;
  const x1 = startArrow ? arrowLen * 0.68 : 0;
  const x2 = endArrow ? Math.max(x1, widthPx - arrowLen * 0.68) : widthPx;
  const dashAttr = dashArray?.length ? dashArray.map((d) => d * zoom).join(',') : undefined;

  return (
    <svg style={{ width: '100%', height: '100%', overflow: 'visible', pointerEvents: 'none' }}>
      <line x1={x1} y1={midY} x2={x2} y2={midY} stroke={color} strokeWidth={swPx} strokeDasharray={dashAttr} />
      {startArrow && (
        <polygon
          fill={color}
          points={`0,${midY} ${arrowLen},${midY - arrowHalfW} ${arrowLen},${midY + arrowHalfW}`}
        />
      )}
      {endArrow && (
        <polygon
          fill={color}
          points={`${widthPx},${midY} ${widthPx - arrowLen},${midY - arrowHalfW} ${widthPx - arrowLen},${midY + arrowHalfW}`}
        />
      )}
    </svg>
  );
};

const LineElementView: React.FC<{ element: IPdfLineElement; zoom: number }> = ({ element, zoom }) => (
  <LineVectorSvg
    widthPx={element.transform.width * zoom}
    heightPx={element.transform.height * zoom}
    strokeColor={element.strokeColor}
    strokeWidthPt={element.strokeWidth}
    dashArray={element.dashArray}
    startArrow={element.startArrow}
    endArrow={element.endArrow}
    zoom={zoom}
  />
);

const EllipseElementView: React.FC<{ element: IPdfEllipseElement; zoom: number }> = ({ element, zoom }) => {
  const wPx = element.transform.width * zoom;
  const hPx = element.transform.height * zoom;
  const swPx = Math.max(0, (element.strokeWidth ?? 1.5) * zoom);
  const dashAttr = element.dashArray?.length ? element.dashArray.map((d) => d * zoom).join(',') : undefined;
  return (
    <svg style={{ width: '100%', height: '100%', overflow: 'visible', pointerEvents: 'none' }}>
      <ellipse
        cx={wPx / 2}
        cy={hPx / 2}
        rx={Math.max(1, (wPx - swPx) / 2)}
        ry={Math.max(1, (hPx - swPx) / 2)}
        fill={element.fillColor || 'transparent'}
        stroke={swPx > 0 ? (element.strokeColor || '#2C53F1') : 'none'}
        strokeWidth={swPx}
        strokeDasharray={dashAttr}
      />
    </svg>
  );
};

const PolygonElementView: React.FC<{ element: IPdfPolygonElement; zoom: number }> = ({ element, zoom }) => {
  const wPx = element.transform.width * zoom;
  const hPx = element.transform.height * zoom;
  const swPx = Math.max(0, (element.strokeWidth ?? 1.5) * zoom);
  const pts = useMemo(
    () => resolvePolygonNormalizedPoints(element.points, element.sides, element.innerRadiusRatio),
    [element.points, element.sides, element.innerRadiusRatio]
  );
  const pointsAttr = pts.map((p) => `${p.x * wPx},${p.y * hPx}`).join(' ');
  const dashAttr = element.dashArray?.length ? element.dashArray.map((d) => d * zoom).join(',') : undefined;

  return (
    <svg style={{ width: '100%', height: '100%', overflow: 'visible', pointerEvents: 'none' }}>
      <polygon
        points={pointsAttr}
        fill={element.fillColor || 'transparent'}
        stroke={swPx > 0 ? (element.strokeColor || '#2C53F1') : 'none'}
        strokeWidth={swPx}
        strokeDasharray={dashAttr}
        strokeLinejoin="round"
      />
    </svg>
  );
};

const ShapeElementView: React.FC<{ element: IPdfPageElement & { type: PdfElementType.SHAPE }; zoom: number }> = ({
  element,
  zoom,
}) => {
  if (element.shapeType === 'line') {
    return (
      <LineVectorSvg
        widthPx={element.transform.width * zoom}
        heightPx={element.transform.height * zoom}
        strokeColor={element.strokeColor || '#2C53F1'}
        strokeWidthPt={element.strokeWidth ?? 1}
        dashArray={element.dashArray}
        startArrow={element.startArrow}
        endArrow={element.endArrow}
        zoom={zoom}
      />
    );
  }
  if (element.shapeType === 'highlight') {
    return (
      <div
        style={{
          width: '100%',
          height: '100%',
          backgroundColor: element.fillColor || '#fde047',
          borderRadius: 2 * zoom,
        }}
      />
    );
  }
  return (
    <div
      style={{
        width: '100%',
        height: '100%',
        boxSizing: 'border-box',
        backgroundColor: element.fillColor || 'transparent',
        border: `${Math.max(1, (element.strokeWidth ?? 1) * zoom)}px solid ${element.strokeColor || '#2C53F1'}`,
        borderRadius: element.shapeType === 'ellipse' ? '50%' : (element.borderRadius ?? 0) * zoom,
      }}
    />
  );
};

const TableElementView: React.FC<{ element: IPdfTableElement; pageHeight: number; zoom: number }> = ({
  element,
  pageHeight,
  zoom,
}) => {
  const showHead = element.showHead !== false;
  const headerH = showHead ? (element.headerHeight ?? 26) * zoom : 0;
  const rowH = (element.rowHeight ?? 24) * zoom;
  const rawRows = element.rows ?? [];
  const extractedTheme = useMemo(() => extractPdfTableThemeFromElement(element), [element]);
  const resolvedTheme = useMemo(
    () =>
      extractedTheme.hasExplicitTheme
        ? resolvePdfTableThemeStyle(extractedTheme.themeId, extractedTheme.themeOptions)
        : undefined,
    [extractedTheme]
  );
  const themeOpts = extractedTheme.themeOptions;
  const stripeBg =
    (extractedTheme.hasExplicitTheme && !themeOpts.bandedRows
      ? undefined
      : (element.zebraStripeColor || element.stripedColor || resolvedTheme?.stripeBgColor)) ||
    undefined;
  const baseBorderStyle = element.borderStyle ?? 'solid';
  const baseBorderColor = element.borderColor || resolvedTheme?.borderColor || '#E3E5EA';
  const baseBorderW = Math.max(
    0,
    (element.borderWidth ?? resolvedTheme?.borderWidth ?? 0.85) * zoom
  );
  const bw =
    element.borderWidths ??
    (extractedTheme.preset?.borderWidths ? extractedTheme.preset.borderWidths : undefined);

  const chunks = useMemo(
    () => paginatePdfTableRows(element, rawRows, pageHeight),
    [element, rawRows, pageHeight]
  );
  const firstChunk = chunks[0];
  const bodyRows = firstChunk?.formattedRows ?? [];
  const colCount = element.columns.length;
  const grandTotalPreviewRow =
    element.showGrandTotal && chunks.length > 0 ? chunks[chunks.length - 1].grandTotalRow : undefined;

  const { anchorMerges, coveredCells } = useMemo(() => {
    const anchors = new Map<string, { rowSpan: number; colSpan: number }>();
    const covered = new Set<string>();
    if (!element.merges?.length || bodyRows.length === 0 || colCount === 0) {
      return { anchorMerges: anchors, coveredCells: covered };
    }
    for (const m of element.merges) {
      const r = Math.max(0, Math.floor(m.row));
      const c = Math.max(0, Math.floor(m.col));
      const rs = Math.max(1, Math.floor(m.rowSpan || 1));
      const cs = Math.max(1, Math.floor(m.colSpan || 1));
      if ((rs <= 1 && cs <= 1) || r >= bodyRows.length || c >= colCount) continue;
      const effRs = Math.min(bodyRows.length - r, rs);
      const effCs = Math.min(colCount - c, cs);
      let overlap = false;
      for (let rr = r; rr < r + effRs && !overlap; rr++) {
        for (let cc = c; cc < c + effCs; cc++) {
          const k = `${rr}:${cc}`;
          if (covered.has(k) || anchors.has(k)) {
            overlap = true;
            break;
          }
        }
      }
      if (overlap) continue;
      anchors.set(`${r}:${c}`, { rowSpan: effRs, colSpan: effCs });
      for (let rr = r; rr < r + effRs; rr++) {
        for (let cc = c; cc < c + effCs; cc++) {
          if (rr === r && cc === c) continue;
          covered.add(`${rr}:${cc}`);
        }
      }
    }
    return { anchorMerges: anchors, coveredCells: covered };
  }, [bodyRows.length, colCount, element.merges]);

  const metaVertAligns = (element.metadata?.cellVerticalAligns ?? {}) as Record<
    string,
    'top' | 'middle' | 'bottom'
  >;

  const outerBorderCss = (side: 'top' | 'right' | 'bottom' | 'left') => {
    const sideW = bw?.[side] !== undefined ? Math.max(0, bw[side] * zoom) : baseBorderW;
    return sideW > 0 ? `${Math.max(0.8, sideW)}px ${baseBorderStyle} ${element.borderColor || '#D5D8DF'}` : 'none';
  };

  const gridTemplateCols = element.columns.map((c) => `${c.widthRatio || 1}fr`).join(' ');

  return (
    <div
      className="univer-pdf-table-box"
      data-testid={`pdf-canvas-table-${element.id}`}
      data-table-theme={extractedTheme.themeId ?? ''}
      data-horizontal-lines-only={resolvedTheme?.horizontalLinesOnly ? 'true' : 'false'}
      style={{
        borderTop: outerBorderCss('top'),
        borderRight: outerBorderCss('right'),
        borderBottom: outerBorderCss('bottom'),
        borderLeft: outerBorderCss('left'),
        position: 'relative',
      }}
    >
      {chunks.length > 1 && (
        <div
          style={{
            position: 'absolute',
            top: -16 * zoom,
            right: 0,
            fontSize: Math.max(9, 9.5 * zoom),
            background: '#F3F5FF',
            color: '#2C53F1',
            border: '1px solid #D2DAFA',
            borderRadius: 3,
            padding: '1px 5px',
            pointerEvents: 'none',
          }}
        >
          自动跨页 {'\u00B7'} 共 {chunks.length} 页
        </div>
      )}

      {showHead && (() => {
        const headerEmphasis = !extractedTheme.hasExplicitTheme || themeOpts.firstRow;
        const headBg = headerEmphasis
          ? (element.headerStyle?.backgroundColor || resolvedTheme?.headBgColor || '#F9FAFB')
          : (resolvedTheme?.bodyBgColor || element.bodyStyle?.backgroundColor || '#FFFFFF');
        const headFg = headerEmphasis
          ? (element.headerStyle?.color || resolvedTheme?.headTextColor || '#1B1C1F')
          : (resolvedTheme?.bodyTextColor || element.bodyStyle?.color || '#31363F');
        const headWeight = headerEmphasis
          ? (element.headerStyle?.fontWeight || 'bold')
          : 'normal';
        return (
          <div
            className="univer-pdf-table-header"
            data-testid="pdf-canvas-table-header"
            style={{
              height: headerH,
              backgroundColor: headBg,
              color: headFg,
              fontSize: (element.headerStyle?.fontSize ?? 10) * zoom,
              fontWeight: headWeight,
              borderBottom: `${Math.max(0.8, bw?.bottom !== undefined ? bw.bottom * zoom : baseBorderW)}px ${baseBorderStyle} ${baseBorderColor}`,
            }}
          >
            {element.columns.map((col, idx) => {
              const headerColAccent =
                !headerEmphasis &&
                ((themeOpts.firstColumn && idx === 0) ||
                  (themeOpts.lastColumn && idx === colCount - 1));
              return (
                <div
                  key={col.id || idx}
                  className="univer-pdf-table-cell"
                  style={{
                    flex: `${col.widthRatio || 1} 1 0%`,
                    backgroundColor: headerColAccent
                      ? (resolvedTheme?.firstColumnBgColor ?? headBg)
                      : undefined,
                    fontWeight: headerColAccent ? 'bold' : undefined,
                    justifyContent:
                      col.align === 'center'
                        ? 'center'
                        : col.align === 'right'
                          ? 'flex-end'
                          : 'flex-start',
                    borderRight:
                      idx < colCount - 1 && (bw?.right === undefined || bw.right > 0)
                        ? `${Math.max(0.8, (bw?.right ?? (element.borderWidth ?? resolvedTheme?.borderWidth ?? 0.85)) * zoom)}px ${baseBorderStyle} ${baseBorderColor}`
                        : undefined,
                  }}
                >
                  <span>{col.header}</span>
                </div>
              );
            })}
          </div>
        );
      })()}

      {bodyRows.length > 0 && (
        <div
          style={{
            display: 'grid',
            gridTemplateColumns: gridTemplateCols,
            gridAutoRows: `${rowH}px`,
            width: '100%',
          }}
        >
          {bodyRows.map((r, rIdx) =>
            element.columns.map((col, cIdx) => {
              const key = `${rIdx}:${cIdx}`;
              if (coveredCells.has(key)) return null;
              const merge = anchorMerges.get(key);
              const spanRows = merge?.rowSpan ?? 1;
              const spanCols = merge?.colSpan ?? 1;
              const endCol = cIdx + spanCols - 1;
              const endRow = rIdx + spanRows - 1;

              const cellStyle: IPdfTableCellStyle | undefined = element.cellStyles?.[key];
              const isUnifiedFirstRow =
                !showHead && Boolean(themeOpts.firstRow) && rIdx === 0;
              const isUnifiedLastRow =
                Boolean(themeOpts.lastRow) &&
                bodyRows.length > 1 &&
                rIdx === bodyRows.length - 1;
              const isFirstColumnAccent = Boolean(themeOpts.firstColumn) && cIdx === 0;
              const isLastColumnAccent =
                Boolean(themeOpts.lastColumn) && cIdx === colCount - 1;
              const bandParityIdx =
                !showHead && themeOpts.firstRow ? Math.max(0, rIdx - 1) : rIdx;
              const isZebraRow =
                !isUnifiedFirstRow && Boolean(themeOpts.bandedRows) && bandParityIdx % 2 === 1;
              const isBandedColumn = Boolean(themeOpts.bandedColumns) && cIdx % 2 === 1;

              const vAlign =
                cellStyle?.verticalAlign ??
                metaVertAligns[key] ??
                col.verticalAlign ??
                element.bodyStyle?.verticalAlign ??
                'middle';
              const mappedHa =
                cellStyle?.horizontalAlignment === 2 ||
                String(cellStyle?.horizontalAlignment ?? '').toLowerCase() === 'center'
                  ? 'center'
                  : cellStyle?.horizontalAlignment === 3 ||
                      String(cellStyle?.horizontalAlignment ?? '').toLowerCase() === 'right'
                    ? 'right'
                    : cellStyle?.horizontalAlignment === 1 ||
                        String(cellStyle?.horizontalAlignment ?? '').toLowerCase() === 'left'
                      ? 'left'
                      : undefined;
              const hAlign =
                cellStyle?.textAlign ?? mappedHa ?? col.align ?? element.bodyStyle?.textAlign ?? 'left';
              const cellBStyle = cellStyle?.borderStyle ?? baseBorderStyle;
              const cellBColor = cellStyle?.borderColor ?? baseBorderColor;
              const cellBW = cellStyle?.borderWidths ?? bw;
              const rightW = cellBW?.right !== undefined ? cellBW.right * zoom : baseBorderW;
              const bottomW = cellBW?.bottom !== undefined ? cellBW.bottom * zoom : baseBorderW;
              const fillBg =
                cellStyle?.fill === null
                  ? 'transparent'
                  : typeof cellStyle?.fill === 'string'
                    ? cellStyle.fill
                    : cellStyle?.fill && typeof cellStyle.fill === 'object'
                      ? cellStyle.fill.color
                      : undefined;

              let themeRegionBg: string | undefined;
              let themeRegionTextColor: string | undefined;
              let themeRegionBold = false;
              if (isUnifiedFirstRow) {
                themeRegionBg =
                  resolvedTheme?.headBgColor ??
                  element.headerStyle?.backgroundColor ??
                  '#F9FAFB';
                themeRegionTextColor =
                  resolvedTheme?.headTextColor ??
                  element.headerStyle?.color ??
                  '#182433';
                themeRegionBold = true;
              } else if (isUnifiedLastRow) {
                themeRegionBg =
                  resolvedTheme?.lastRowBgColor ??
                  extractedTheme.preset?.lastRowBackgroundColor ??
                  stripeBg ??
                  '#F1F5F9';
                themeRegionBold = true;
              } else if (isFirstColumnAccent) {
                themeRegionBg =
                  resolvedTheme?.firstColumnBgColor ??
                  extractedTheme.preset?.firstColumnBackgroundColor ??
                  stripeBg ??
                  '#F1F5F9';
                themeRegionBold = true;
              } else if (isLastColumnAccent) {
                themeRegionBg =
                  resolvedTheme?.lastColumnBgColor ??
                  extractedTheme.preset?.firstColumnBackgroundColor ??
                  stripeBg ??
                  '#F1F5F9';
                themeRegionBold = true;
              } else if (isZebraRow && stripeBg) {
                themeRegionBg = stripeBg;
              } else if (isBandedColumn) {
                themeRegionBg = resolvedTheme?.bandedColumnBgColor ?? stripeBg ?? '#F8FAFC';
              }

              const resolvedBg =
                cellStyle?.fill === null
                  ? 'transparent'
                  : (cellStyle?.backgroundColor ??
                    fillBg ??
                    themeRegionBg ??
                    resolvedTheme?.bodyBgColor ??
                    element.bodyStyle?.backgroundColor ??
                    '#FFFFFF');
              const resolvedTextColor =
                cellStyle?.color ??
                cellStyle?.fontColor ??
                themeRegionTextColor ??
                resolvedTheme?.bodyTextColor ??
                element.bodyStyle?.color ??
                '#31363F';
              const resolvedWeight =
                cellStyle?.fontWeight ??
                (cellStyle?.bold !== undefined
                  ? cellStyle.bold
                    ? 'bold'
                    : 'normal'
                  : themeRegionBold
                    ? 'bold'
                    : (element.bodyStyle?.fontWeight ?? 'normal'));

              return (
                <div
                  key={key}
                  className="univer-pdf-table-cell"
                  data-testid={`pdf-canvas-table-cell-${rIdx}-${cIdx}`}
                  style={{
                    gridColumn: `${cIdx + 1} / span ${spanCols}`,
                    gridRow: `${rIdx + 1} / span ${spanRows}`,
                    backgroundColor: resolvedBg,
                    color: resolvedTextColor,
                    fontSize: ((cellStyle?.fontSize ?? element.bodyStyle?.fontSize ?? 9.5) * zoom),
                    fontWeight: resolvedWeight,
                    fontStyle: (cellStyle?.italic ?? element.bodyStyle?.italic) ? 'italic' : 'normal',
                    textDecoration: formatCssTextDecoration(
                      cellStyle?.underline ?? element.bodyStyle?.underline,
                      cellStyle?.strikethrough ?? element.bodyStyle?.strikethrough
                    ),
                    display: 'flex',
                    alignItems:
                      vAlign === 'top' ? 'flex-start' : vAlign === 'bottom' ? 'flex-end' : 'center',
                    justifyContent:
                      hAlign === 'center' ? 'center' : hAlign === 'right' ? 'flex-end' : 'flex-start',
                    borderTop:
                      isUnifiedLastRow && resolvedTheme
                        ? `${Math.max(1, resolvedTheme.lastRowTopBorderWidth * zoom)}px ${cellBStyle} ${cellBColor}`
                        : undefined,
                    borderRight:
                      endCol < colCount - 1 && rightW > 0
                        ? `${Math.max(0.8, rightW)}px ${cellBStyle} ${cellBColor}`
                        : undefined,
                    borderBottom:
                      (endRow < bodyRows.length - 1 ||
                        Boolean(firstChunk?.subtotalRow) ||
                        Boolean(grandTotalPreviewRow && chunks.length === 1)) &&
                      bottomW > 0
                        ? `${Math.max(0.8, bottomW)}px ${cellBStyle} ${cellBColor}`
                        : undefined,
                    boxSizing: 'border-box',
                  }}
                >
                  <span>{r[cIdx] || (element.bindingField ? `\${${col.field}}` : '')}</span>
                </div>
              );
            })
          )}
        </div>
      )}

      {firstChunk?.subtotalRow && (
        <div
          className="univer-pdf-table-row"
          style={{
            height: rowH,
            backgroundColor: '#F9FAFB',
            color: '#1B1C1F',
            fontWeight: 700,
            fontSize: (element.bodyStyle?.fontSize ?? 9.5) * zoom,
            borderBottom: `${Math.max(0.8, baseBorderW)}px ${baseBorderStyle} ${baseBorderColor}`,
          }}
        >
          {element.columns.map((col, cIdx) => (
            <div
              key={`sub-${col.id || cIdx}`}
              className="univer-pdf-table-cell"
              style={{
                flex: `${col.widthRatio || 1} 1 0%`,
                justifyContent:
                  cIdx === 0
                    ? 'flex-start'
                    : col.align === 'center'
                      ? 'center'
                      : 'flex-end',
                borderRight:
                  cIdx < colCount - 1
                    ? `${Math.max(0.8, baseBorderW)}px ${baseBorderStyle} ${baseBorderColor}`
                    : undefined,
              }}
            >
              <span>{firstChunk.subtotalRow![cIdx] ?? ''}</span>
            </div>
          ))}
        </div>
      )}

      {grandTotalPreviewRow && chunks.length === 1 && (
        <div
          className="univer-pdf-table-row"
          style={{
            height: rowH,
            backgroundColor: '#F3F5FF',
            color: '#1B1C1F',
            fontWeight: 700,
            fontSize: (element.bodyStyle?.fontSize ?? 10) * zoom,
            borderBottom: `${Math.max(0.8, baseBorderW)}px ${baseBorderStyle} ${element.borderColor || '#D2DAFA'}`,
          }}
        >
          {element.columns.map((col, cIdx) => (
            <div
              key={`grand-${col.id || cIdx}`}
              className="univer-pdf-table-cell"
              style={{
                flex: `${col.widthRatio || 1} 1 0%`,
                justifyContent:
                  cIdx === 0
                    ? 'flex-start'
                    : col.align === 'center'
                      ? 'center'
                      : 'flex-end',
                borderRight:
                  cIdx < colCount - 1
                    ? `${Math.max(0.8, baseBorderW)}px ${baseBorderStyle} ${element.borderColor || '#D2DAFA'}`
                    : undefined,
              }}
            >
              <span>{grandTotalPreviewRow[cIdx] ?? ''}</span>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};

const AnnotationElementView: React.FC<{
  element: IPdfAnnotationElement;
  zoom: number;
  isSelected: boolean;
}> = ({ element, zoom, isSelected }) => {
  const [hovered, setHovered] = useState(false);
  const wPx = Math.max(8, element.transform.width * zoom);
  const hPx = Math.max(8, element.transform.height * zoom);
  const annotType = element.annotationType ?? 'highlight';
  const color =
    element.color ||
    (annotType === 'highlight'
      ? '#facc15'
      : annotType === 'stickyNote'
        ? '#2C53F1'
        : '#ef4444');
  const replies = element.replies ?? [];
  const hasThread = Boolean(element.comment || replies.length > 0);
  const showPopover = (isSelected || hovered) && (annotType === 'stickyNote' || hasThread);

  const squigglyPath = useMemo(() => {
    if (annotType !== 'squiggly') return '';
    const step = Math.max(3, 3.5 * zoom);
    const yLow = Math.max(2, hPx - 1.5 * zoom);
    const yHigh = Math.max(0, hPx - 4.5 * zoom);
    const pts: string[] = [];
    let x = 0;
    let up = false;
    while (x <= wPx) {
      pts.push(`${x === 0 ? 'M' : 'L'} ${Math.round(x * 10) / 10},${Math.round((up ? yHigh : yLow) * 10) / 10}`);
      x += step;
      up = !up;
    }
    return pts.join(' ');
  }, [annotType, hPx, wPx, zoom]);

  return (
    <div
      onMouseEnter={() => setHovered(true)}
      onMouseLeave={() => setHovered(false)}
      style={{ width: '100%', height: '100%', position: 'relative', boxSizing: 'border-box' }}
    >
      {annotType === 'highlight' && (
        <div
          style={{
            width: '100%',
            height: '100%',
            backgroundColor: color,
            opacity: element.opacity ?? 0.38,
            borderRadius: 2 * zoom,
          }}
        />
      )}

      {annotType === 'underline' && (
        <svg style={{ width: '100%', height: '100%', overflow: 'visible', pointerEvents: 'none' }}>
          <line
            x1={0}
            y1={Math.max(1, hPx - 1.5 * zoom)}
            x2={wPx}
            y2={Math.max(1, hPx - 1.5 * zoom)}
            stroke={color}
            strokeWidth={Math.max(1.5, 1.6 * zoom)}
          />
        </svg>
      )}

      {annotType === 'strikeout' && (
        <svg style={{ width: '100%', height: '100%', overflow: 'visible', pointerEvents: 'none' }}>
          <line
            x1={0}
            y1={hPx / 2}
            x2={wPx}
            y2={hPx / 2}
            stroke={color}
            strokeWidth={Math.max(1.5, 1.6 * zoom)}
          />
        </svg>
      )}

      {annotType === 'squiggly' && (
        <svg style={{ width: '100%', height: '100%', overflow: 'visible', pointerEvents: 'none' }}>
          <path
            d={squigglyPath}
            fill="none"
            stroke={color}
            strokeWidth={Math.max(1.2, 1.4 * zoom)}
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
      )}

      {annotType === 'stickyNote' && (
        <div
          style={{
            width: '100%',
            height: '100%',
            borderRadius: 5 * zoom,
            background: '#F3F5FF',
            border: `1.5px solid ${color}`,
            color: '#2C53F1',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            position: 'relative',
            boxSizing: 'border-box',
          }}
        >
          <UiStickyNoteIcon style={{ color }} />
          {replies.length > 0 && (
            <span
              style={{
                position: 'absolute',
                top: -5,
                right: -5,
                minWidth: 14,
                height: 14,
                padding: '0 3px',
                borderRadius: 999,
                background: '#2C53F1',
                color: '#FFFFFF',
                fontSize: 9,
                fontWeight: 600,
                display: 'inline-flex',
                alignItems: 'center',
                justifyContent: 'center',
              }}
            >
              {replies.length}
            </span>
          )}
        </div>
      )}

      {showPopover && (
        <div
          onPointerDown={(e) => e.stopPropagation()}
          style={{
            position: 'absolute',
            top: hPx + 6,
            left: 0,
            width: 210,
            padding: '7px 9px',
            background: '#FFFFFF',
            border: '1px solid #E3E5EA',
            borderRadius: 6,
            boxShadow: '0 4px 14px rgba(27, 28, 31, 0.12)',
            zIndex: 40,
            display: 'flex',
            flexDirection: 'column',
            gap: 4,
          }}
        >
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 10.5 }}>
            <span style={{ fontWeight: 600, color: '#1B1C1F' }}>{element.author || 'Reviewer'}</span>
            <span
              style={{
                fontSize: 9.5,
                padding: '1px 5px',
                borderRadius: 999,
                background:
                  (element.reviewStatus ?? element.status) === 'accepted' ||
                  (element.reviewStatus ?? element.status) === 'completed' ||
                  element.status === 'resolved'
                    ? '#F3F5FF'
                    : (element.reviewStatus ?? element.status) === 'rejected'
                      ? '#FEF2F2'
                      : '#EEEFF1',
                color:
                  (element.reviewStatus ?? element.status) === 'accepted' ||
                  (element.reviewStatus ?? element.status) === 'completed' ||
                  element.status === 'resolved'
                    ? '#2C53F1'
                    : (element.reviewStatus ?? element.status) === 'rejected'
                      ? '#DC2626'
                      : '#4E5565',
                border: `1px solid ${
                  (element.reviewStatus ?? element.status) === 'accepted' ||
                  (element.reviewStatus ?? element.status) === 'completed' ||
                  element.status === 'resolved'
                    ? '#D2DAFA'
                    : (element.reviewStatus ?? element.status) === 'rejected'
                      ? '#FECACA'
                      : '#E3E5EA'
                }`,
              }}
            >
              {(() => {
                const st = element.reviewStatus ?? element.status ?? 'open';
                if (st === 'accepted') return '已接受';
                if (st === 'rejected') return '已驳回';
                if (st === 'completed' || st === 'resolved') return '已完成';
                if (st === 'cancelled') return '已取消';
                return '待处理';
              })()}
            </span>
          </div>
          {element.comment && (
            <div style={{ fontSize: 11, color: '#31363F', lineHeight: 1.45, whiteSpace: 'pre-wrap' }}>
              {element.comment}
            </div>
          )}
          {replies.map((rep) => (
            <div
              key={rep.id}
              style={{
                fontSize: 10.5,
                paddingTop: 3,
                borderTop: '1px solid #EEEFF1',
                color: '#4E5565',
              }}
            >
              <strong style={{ color: '#1B1C1F' }}>{rep.author}: </strong>
              <span>{rep.content}</span>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};

const RedactionElementView: React.FC<{ element: IPdfRedactionElement; zoom: number }> = ({ element, zoom }) => {
  const fill = element.fillColor || '#000000';
  return (
    <div
      style={{
        width: '100%',
        height: '100%',
        backgroundColor: fill,
        color: '#FFFFFF',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        fontSize: Math.min(10.5, Math.max(7, element.transform.height * 0.5)) * zoom,
        fontWeight: 700,
        letterSpacing: 0.4,
        overflow: 'hidden',
        whiteSpace: 'nowrap',
        boxSizing: 'border-box',
      }}
    >
      {element.overlayLabel ?? '[CONFIDENTIAL]'}
    </div>
  );
};

const CircleMarkElementView: React.FC<{
  element: IPdfCircleMarkElement;
  zoom: number;
  interactive: boolean;
  onToggle: () => void;
}> = ({ element, zoom, interactive, onToggle }) => {
  const checked = isCircleMarkChecked(element);
  const strokeColor = element.strokeColor || '#1B1C1F';
  const strokeWidthPx = Math.max(1.2, mmToPt(element.strokeWidthMm ?? 0.6) * zoom);

  return (
    <div
      onClick={(e) => {
        if (interactive) {
          e.stopPropagation();
          onToggle();
        }
      }}
      style={{
        width: '100%',
        height: '100%',
        boxSizing: 'border-box',
        borderRadius: '50%',
        border: checked
          ? `${strokeWidthPx}px solid ${strokeColor}`
          : `1px dashed ${interactive ? '#2C53F1' : '#7D8698'}`,
        opacity: checked ? 1 : interactive ? 0.5 : 0.55,
        cursor: interactive ? 'pointer' : undefined,
      }}
    />
  );
};

const DateTimeElementView: React.FC<{
  element: IPdfDateTimeElement;
  zoom: number;
  interactive: boolean;
  onChangeValue: (nextVal: string) => void;
}> = ({ element, zoom, interactive, onChangeValue }) => {
  const fontSizePx = (element.fontSize ?? element.style?.fontSize ?? 11) * zoom;
  const color = element.color || element.style?.color || '#1B1C1F';
  const bg = element.backgroundColor || element.style?.backgroundColor || 'transparent';
  const align = element.align ?? element.style?.textAlign ?? 'left';
  const letterSpacingPx = element.characterSpacing ? element.characterSpacing * zoom : undefined;

  if (interactive) {
    const htmlInputType =
      element.dateKind === 'date' ? 'date' : element.dateKind === 'time' ? 'time' : 'datetime-local';
    return (
      <input
        type={htmlInputType}
        value={toHtmlDateTimeInputValue(element.value, element.dateKind)}
        onPointerDown={(e) => e.stopPropagation()}
        onChange={(e) => onChangeValue(e.target.value)}
        style={{
          width: '100%',
          height: '100%',
          boxSizing: 'border-box',
          fontSize: Math.max(10, fontSizePx),
          color,
          backgroundColor: bg === 'transparent' ? '#FFFFFF' : bg,
          border: '1px solid #2C53F1',
          borderRadius: 3 * zoom,
          padding: `0 ${4 * zoom}px`,
          textAlign: align,
        }}
      />
    );
  }

  const formatted = formatPdfDateTimeValue(element.value, element.format, element.dateKind, element.locale);

  return (
    <div
      style={{
        width: '100%',
        height: '100%',
        boxSizing: 'border-box',
        display: 'flex',
        alignItems: 'center',
        justifyContent: align === 'center' ? 'center' : align === 'right' ? 'flex-end' : 'flex-start',
        padding: `0 ${4 * zoom}px`,
        fontSize: fontSizePx,
        color: formatted ? color : '#7D8698',
        backgroundColor: bg,
        letterSpacing: letterSpacingPx,
        whiteSpace: 'nowrap',
        overflow: 'hidden',
        textOverflow: 'ellipsis',
      }}
    >
      <span>{formatted || element.format}</span>
    </div>
  );
};

const SignatureElementView: React.FC<{ element: IPdfSignatureElement; zoom: number }> = ({ element, zoom }) => (
  <div
    style={{
      width: '100%',
      height: '100%',
      boxSizing: 'border-box',
      background: '#F9FAFB',
      border: `${Math.max(1, 1 * zoom)}px ${element.signerName || element.signatureDataUri ? 'solid' : 'dashed'} #7D8698`,
      borderRadius: 3 * zoom,
      padding: `${3 * zoom}px ${6 * zoom}px`,
      display: 'flex',
      flexDirection: 'column',
      justifyContent: 'space-between',
      color: element.signerName ? '#1B1C1F' : '#4E5565',
      fontSize: Math.max(8, 9.5 * zoom),
      overflow: 'hidden',
    }}
  >
    {element.signatureDataUri ? (
      <img
        src={element.signatureDataUri}
        alt={element.signerName || element.label || 'Signature'}
        draggable={false}
        style={{ width: '100%', height: 'calc(100% - 4px)', objectFit: 'contain' }}
      />
    ) : (
      <span style={{ fontWeight: element.signerName ? 600 : 500, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
        {element.signerName ? `Signed: ${element.signerName}` : (element.label || 'Signature')}
      </span>
    )}
    <div style={{ width: '100%', borderBottom: `${Math.max(1, 0.8 * zoom)}px solid #7D8698` }} />
  </div>
);

const SIGNATURE_PEN_COLORS: ReadonlyArray<{ hex: '#1B1C1F' | '#2C53F1' | '#DC2626'; label: string }> = [
  { hex: '#1B1C1F', label: '墨黑' },
  { hex: '#2C53F1', label: '签批蓝' },
  { hex: '#DC2626', label: '印泥红' },
];

interface ISignatureStroke {
  color: string;
  points: Array<{ x: number; y: number }>;
}

const SignaturePadModal: React.FC<{
  element: IPdfSignatureElement;
  onClose: () => void;
  onConfirm: (pngDataUri: string, signerName?: string) => void;
}> = ({ element, onClose, onConfirm }) => {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const strokesRef = useRef<ISignatureStroke[]>([]);
  const activeStrokeRef = useRef<ISignatureStroke | null>(null);
  const [penColor, setPenColor] = useState<'#1B1C1F' | '#2C53F1' | '#DC2626'>('#1B1C1F');
  const [signerName, setSignerName] = useState(element.signerName ?? '');
  const [hasStrokes, setHasStrokes] = useState(false);

  const logicalW = 460;
  const logicalH = 180;
  const dpr = 2;

  const redrawCanvas = useCallback(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, logicalW, logicalH);

    const allStrokes = activeStrokeRef.current
      ? [...strokesRef.current, activeStrokeRef.current]
      : strokesRef.current;

    for (const stroke of allStrokes) {
      const segs = smoothSignatureStrokeQuadratic(stroke.points);
      if (segs.length === 0) continue;
      ctx.beginPath();
      ctx.strokeStyle = stroke.color;
      ctx.lineWidth = 2.4;
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';
      for (const seg of segs) {
        if (seg.type === 'M') {
          ctx.moveTo(seg.x, seg.y);
        } else if (seg.type === 'L') {
          ctx.lineTo(seg.x, seg.y);
        } else {
          ctx.quadraticCurveTo(seg.cx, seg.cy, seg.x, seg.y);
        }
      }
      ctx.stroke();
    }
  }, []);

  useEffect(() => {
    redrawCanvas();
  }, [redrawCanvas]);

  const toCanvasPoint = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const rect = e.currentTarget.getBoundingClientRect();
    const scaleX = rect.width > 0 ? logicalW / rect.width : 1;
    const scaleY = rect.height > 0 ? logicalH / rect.height : 1;
    return {
      x: Math.max(0, Math.min(logicalW, (e.clientX - rect.left) * scaleX)),
      y: Math.max(0, Math.min(logicalH, (e.clientY - rect.top) * scaleY)),
    };
  };

  const handlePointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
    e.stopPropagation();
    e.preventDefault();
    try {
      e.currentTarget.setPointerCapture(e.pointerId);
    } catch {
      // Ignore synthetic pointer events without active capture
    }
    const pt = toCanvasPoint(e);
    activeStrokeRef.current = { color: penColor, points: [pt] };
    redrawCanvas();
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!activeStrokeRef.current) return;
    e.stopPropagation();
    const pt = toCanvasPoint(e);
    const pts = activeStrokeRef.current.points;
    const prev = pts[pts.length - 1];
    if (!prev || Math.hypot(pt.x - prev.x, pt.y - prev.y) >= 1.2) {
      pts.push(pt);
      redrawCanvas();
    }
  };

  const finishActiveStroke = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!activeStrokeRef.current) return;
    e.stopPropagation();
    try {
      e.currentTarget.releasePointerCapture(e.pointerId);
    } catch {
      // Ignore synthetic pointer events
    }
    if (activeStrokeRef.current.points.length > 0) {
      strokesRef.current.push(activeStrokeRef.current);
      setHasStrokes(true);
    }
    activeStrokeRef.current = null;
    redrawCanvas();
  };

  const handleClear = () => {
    strokesRef.current = [];
    activeStrokeRef.current = null;
    setHasStrokes(false);
    redrawCanvas();
  };

  const handleConfirm = () => {
    const canvas = canvasRef.current;
    if (!canvas || strokesRef.current.length === 0) return;
    const pngDataUri = canvas.toDataURL('image/png');
    onConfirm(pngDataUri, signerName.trim() || undefined);
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="手写签名板"
      onPointerDown={(e) => {
        e.stopPropagation();
        if (e.target === e.currentTarget) onClose();
      }}
      style={{
        position: 'fixed',
        inset: 0,
        background: 'rgba(27, 28, 31, 0.42)',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        zIndex: 1200,
      }}
    >
      <div
        onPointerDown={(e) => e.stopPropagation()}
        style={{
          width: 504,
          maxWidth: 'calc(100vw - 32px)',
          background: '#FFFFFF',
          border: '1px solid #E3E5EA',
          borderRadius: 8,
          boxShadow: '0 12px 32px rgba(27, 28, 31, 0.18)',
          padding: '16px 20px',
          display: 'flex',
          flexDirection: 'column',
          gap: 12,
          color: '#1B1C1F',
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
          <div style={{ fontSize: 14, fontWeight: 600, color: '#1B1C1F' }}>
            手写签名板 · {element.label || element.name || '签署区域'}
          </div>
          <div style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
            <span style={{ fontSize: 12, color: '#4E5565' }}>笔迹颜色</span>
            {SIGNATURE_PEN_COLORS.map((item) => {
              const active = penColor === item.hex;
              return (
                <button
                  key={item.hex}
                  type="button"
                  title={item.label}
                  onClick={() => setPenColor(item.hex)}
                  style={{
                    width: 20,
                    height: 20,
                    borderRadius: '50%',
                    background: item.hex,
                    border: active ? '2px solid #2C53F1' : '1px solid #E3E5EA',
                    boxShadow: active ? '0 0 0 2px #F3F5FF' : undefined,
                    cursor: 'pointer',
                    padding: 0,
                  }}
                />
              );
            })}
          </div>
        </div>

        <div
          style={{
            position: 'relative',
            border: '1px dashed #7D8698',
            borderRadius: 6,
            background: '#F9FAFB',
            overflow: 'hidden',
          }}
        >
          {!hasStrokes && (
            <div
              style={{
                position: 'absolute',
                inset: 0,
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                fontSize: 12.5,
                color: '#7D8698',
                pointerEvents: 'none',
              }}
            >
              请在此区域按住鼠标或触控笔手写签名
            </div>
          )}
          <div
            style={{
              position: 'absolute',
              left: 20,
              right: 20,
              bottom: 28,
              borderBottom: '1px solid #E3E5EA',
              pointerEvents: 'none',
            }}
          />
          <canvas
            ref={canvasRef}
            width={logicalW * dpr}
            height={logicalH * dpr}
            onPointerDown={handlePointerDown}
            onPointerMove={handlePointerMove}
            onPointerUp={finishActiveStroke}
            onPointerCancel={finishActiveStroke}
            style={{
              display: 'block',
              width: '100%',
              height: logicalH,
              touchAction: 'none',
              cursor: 'crosshair',
            }}
          />
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
          <span style={{ fontSize: 12, color: '#4E5565', flexShrink: 0 }}>签署人姓名</span>
          <input
            type="text"
            value={signerName}
            placeholder="可选，例如：张三"
            onChange={(e) => setSignerName(e.target.value)}
            style={{
              flex: 1,
              height: 28,
              padding: '0 8px',
              fontSize: 12,
              color: '#1B1C1F',
              background: '#FFFFFF',
              border: '1px solid #E3E5EA',
              borderRadius: 4,
              outline: 'none',
            }}
          />
        </div>

        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginTop: 2 }}>
          <button
            type="button"
            onClick={handleClear}
            style={{
              height: 30,
              padding: '0 12px',
              fontSize: 12,
              color: '#31363F',
              background: '#F9FAFB',
              border: '1px solid #E3E5EA',
              borderRadius: 4,
              cursor: 'pointer',
            }}
          >
            清空重写
          </button>
          <div style={{ display: 'inline-flex', alignItems: 'center', gap: 8 }}>
            <button
              type="button"
              onClick={onClose}
              style={{
                height: 30,
                padding: '0 14px',
                fontSize: 12,
                color: '#31363F',
                background: '#FFFFFF',
                border: '1px solid #E3E5EA',
                borderRadius: 4,
                cursor: 'pointer',
              }}
            >
              取消
            </button>
            <button
              type="button"
              disabled={!hasStrokes}
              onClick={handleConfirm}
              style={{
                height: 30,
                padding: '0 16px',
                fontSize: 12,
                fontWeight: 500,
                color: '#FFFFFF',
                background: hasStrokes ? '#2C53F1' : '#7D8698',
                border: 'none',
                borderRadius: 4,
                cursor: hasStrokes ? 'pointer' : 'not-allowed',
              }}
            >
              确认签署
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
