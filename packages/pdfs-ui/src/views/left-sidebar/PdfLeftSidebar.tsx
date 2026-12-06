import {
  generateRandomId,
  ICommandService,
  IUniverInstanceService,
  LocaleService,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  AddPdfElementCommand,
  AddPdfLayerCommand,
  AddPdfPageCommand,
  AssignPdfElementLayerCommand,
  type IPdfAttachment,
  type IPdfBookmarkItem,
  type IPdfDatasetField,
  IPdfIoService,
  type IPdfLayerConfig,
  IPdfSelectionService,
  PdfElementType,
  type PdfPageRotation,
  type PdfUnitModel,
  RemovePdfLayerCommand,
  RemovePdfPageCommand,
  ReorderPdfPagesCommand,
  ReplacePdfSnapshotCommand,
  RotatePdfPageCommand,
  SetPdfAttachmentsCommand,
  SetPdfBookmarksCommand,
  UpdatePdfLayerCommand,
} from '@yudaocode/univer-pdfs';
import React, { useEffect, useRef, useState } from 'react';
import { of } from 'rxjs';
import {
  UiAiLayoutIcon,
  UiArrowLineIcon,
  UiBookmarkIcon,
  UiCircleMarkIcon,
  UiCropIcon,
  UiDatabaseIcon,
  UiDateTimeIcon,
  UiEllipseIcon,
  UiEyeIcon,
  UiEyeOffIcon,
  UiHighlightAnnotIcon,
  UiLayersIcon,
  UiLockIcon,
  UiPaperclipIcon,
  UiPolygonIcon,
  UiPrinterIcon,
  UiRedactionIcon,
  UiRotateIcon,
  UiSignatureIcon,
  UiSplitMergeIcon,
  UiStickyNoteIcon,
  UiUnlockIcon,
} from '../../icons/pdf-icons';
import {
  OpenPdfSplitModalOperation,
  SelectActivePdfPageOperation,
  SetPdfInteractionModeOperation,
} from '../../operations/pdf-ui.operation';
import { IPdfsUIFeatureService, isPdfElementTypeAllowed } from '../../services/pdfs-ui-feature.service';
import { renderSourcePdfPageToCanvas } from '../canvas/pdf-bg-renderer';

export type PdfLeftSidebarTab = 'pages' | 'bookmarks' | 'layers' | 'datasets';

export function countBookmarkTreeItems(items: IPdfBookmarkItem[]): number {
  let total = 0;
  for (const item of items) {
    total += 1;
    if (item.children?.length) {
      total += countBookmarkTreeItems(item.children);
    }
  }
  return total;
}

export function appendChildBookmarkToTree(
  tree: IPdfBookmarkItem[],
  parentId: string,
  child: IPdfBookmarkItem
): IPdfBookmarkItem[] {
  return tree.map((node) => {
    if (node.id === parentId) {
      return {
        ...Tools.deepClone(node),
        children: [...Tools.deepClone(node.children ?? []), Tools.deepClone(child)],
      };
    }
    if (node.children?.length) {
      return {
        ...Tools.deepClone(node),
        children: appendChildBookmarkToTree(node.children, parentId, child),
      };
    }
    return Tools.deepClone(node);
  });
}

export function patchBookmarkInTree(
  tree: IPdfBookmarkItem[],
  targetId: string,
  patch: Partial<Omit<IPdfBookmarkItem, 'id' | 'children'>>
): IPdfBookmarkItem[] {
  return tree.map((node) => {
    if (node.id === targetId) {
      return {
        ...Tools.deepClone(node),
        ...Tools.deepClone(patch),
        id: node.id,
      };
    }
    if (node.children?.length) {
      return {
        ...Tools.deepClone(node),
        children: patchBookmarkInTree(node.children, targetId, patch),
      };
    }
    return Tools.deepClone(node);
  });
}

export function reorderBookmarkInTree(
  tree: IPdfBookmarkItem[],
  targetId: string,
  delta: -1 | 1
): IPdfBookmarkItem[] {
  const idx = tree.findIndex((item) => item.id === targetId);
  if (idx !== -1) {
    const nextIdx = idx + delta;
    if (nextIdx < 0 || nextIdx >= tree.length) {
      return Tools.deepClone(tree);
    }
    const next = Tools.deepClone(tree);
    const [moved] = next.splice(idx, 1);
    next.splice(nextIdx, 0, moved);
    return next;
  }
  return tree.map((node) => {
    if (node.children?.length) {
      return {
        ...Tools.deepClone(node),
        children: reorderBookmarkInTree(node.children, targetId, delta),
      };
    }
    return Tools.deepClone(node);
  });
}

export function deleteBookmarkFromTree(
  tree: IPdfBookmarkItem[],
  targetId: string
): IPdfBookmarkItem[] {
  const filtered = tree.filter((item) => item.id !== targetId);
  return filtered.map((node) => {
    const cloned = Tools.deepClone(node);
    if (cloned.children?.length) {
      const nextChildren = deleteBookmarkFromTree(cloned.children, targetId);
      if (nextChildren.length > 0) {
        cloned.children = nextChildren;
      } else {
        delete cloned.children;
      }
    }
    return cloned;
  });
}

const LazyBasePdfThumbnailCanvas: React.FC<{
  dataUri: string;
  sourcePageNumber: number;
  width: number;
  height: number;
}> = ({ dataUri, sourcePageNumber, width, height }) => {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const [visible, setVisible] = useState(typeof IntersectionObserver === 'undefined');

  useEffect(() => {
    const el = canvasRef.current;
    if (!el || visible || typeof IntersectionObserver === 'undefined') return;
    const observer = new IntersectionObserver(
      (entries) => {
        if (entries.some((entry) => entry.isIntersecting)) {
          setVisible(true);
          observer.disconnect();
        }
      },
      { rootMargin: '120px' }
    );
    observer.observe(el);
    return () => observer.disconnect();
  }, [visible]);

  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas || !visible || !dataUri) return;
    renderSourcePdfPageToCanvas(canvas, dataUri, sourcePageNumber, width, height).catch(() => {});
  }, [visible, dataUri, sourcePageNumber, width, height]);

  return (
    <canvas
      ref={canvasRef}
      style={{
        position: 'absolute',
        inset: 0,
        width: '100%',
        height: '100%',
        pointerEvents: 'none',
        display: 'block',
      }}
    />
  );
};

export interface IPdfLeftSidebarProps {
  initialTab?: PdfLeftSidebarTab;
}

export const PdfLeftSidebar: React.FC<IPdfLeftSidebarProps> = ({ initialTab = 'pages' }) => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IPdfSelectionService);
  const ioService = useDependency(IPdfIoService);
  const localeService = useDependency(LocaleService);
  const featureService = useDependency(IPdfsUIFeatureService);

  const [tab, setTab] = useState<PdfLeftSidebarTab>(initialTab);
  const [collapsedBookmarkIds, setCollapsedBookmarkIds] = useState<Record<string, boolean>>({});
  const [editingBookmarkId, setEditingBookmarkId] = useState<string | null>(null);
  const [editingBookmarkTitle, setEditingBookmarkTitle] = useState<string>('');
  const [editingLayerId, setEditingLayerId] = useState<string | null>(null);
  const [editingLayerName, setEditingLayerName] = useState<string>('');
  const [aiQuickPrompt, setAiQuickPrompt] = useState('240×140mm 顺丰面单/三联出库套打，含 DataMatrix 追溯码与红章');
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
  const viewportRatio = useObservable(selectionService.viewportRatio$, {
    top: 0,
    left: 0,
    width: 1,
    height: 0.72,
  });

  const currentSnapshot = snapshot ?? unit?.getSnapshot() ?? null;
  if (!currentSnapshot || !unit) return null;

  const pageOrder = currentSnapshot.document.pageOrder;
  const activePageId = selState.activePageId ?? pageOrder[0];
  const activePageIndex = Math.max(0, pageOrder.indexOf(activePageId));
  const datasets = currentSnapshot.metadata?.datasets ?? [];
  const bookmarks: IPdfBookmarkItem[] =
    currentSnapshot.bookmarks ?? currentSnapshot.metadata?.bookmarks ?? [];
  const totalBookmarkCount = countBookmarkTreeItems(bookmarks);
  const layers: IPdfLayerConfig[] = currentSnapshot.layers ?? [];
  const attachments: IPdfAttachment[] =
    currentSnapshot.attachments ?? currentSnapshot.metadata?.attachments ?? [];
  const hiddenLayerSet = new Set(layers.filter((l) => l.visible === false).map((l) => l.id));
  const selectedIds = selState.selectedElementIds;

  const handleInsertField = (field: IPdfDatasetField) => {
    if (field.type === 'table') {
      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        elementType: PdfElementType.TABLE,
        element: {
          name: field.label,
          bindingField: field.key,
          columns: field.columns?.map((c, idx) => ({
            id: `col-${idx + 1}`,
            header: c.header,
            field: c.field,
            widthRatio: c.widthRatio ?? 1,
            align: c.align ?? 'left',
          })),
        } as any,
      });
    } else if (field.type === 'qrcode') {
      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        elementType: PdfElementType.QRCODE,
        element: {
          name: field.label,
          bindingField: field.key,
          content: `\${${field.key}}`,
        } as any,
      });
    } else if (field.type === 'barcode') {
      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        elementType: PdfElementType.BARCODE,
        element: {
          name: field.label,
          bindingField: field.key,
          content: String(field.sampleValue || 'SN12345678'),
        } as any,
      });
    } else {
      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
        elementType: PdfElementType.TEXT,
        element: {
          name: field.label,
          bindingField: field.key,
          content: `${field.label}：\${${field.key}}`,
          transform: { left: 48, top: 64, width: 210, height: 26 },
        } as any,
      });
    }
  };

  const movePage = (idx: number, delta: number) => {
    const targetIdx = idx + delta;
    if (targetIdx < 0 || targetIdx >= pageOrder.length) return;
    const nextOrder = [...pageOrder];
    const [moved] = nextOrder.splice(idx, 1);
    nextOrder.splice(targetIdx, 0, moved);
    commandService.syncExecuteCommand(ReorderPdfPagesCommand.id, { pageOrder: nextOrder });
  };

  const availableTabs: Array<{ key: PdfLeftSidebarTab; label: string }> = [
    { key: 'pages', label: localeService.t('pdfs.sidebar.pagesTab') || '页面' },
    ...(features.bookmarks
      ? [{ key: 'bookmarks' as const, label: localeService.t('pdfs.sidebar.bookmarksTab') || '书签' }]
      : []),
    ...(features.layers
      ? [{ key: 'layers' as const, label: localeService.t('pdfs.sidebar.layersTab') || '图层' }]
      : []),
    ...(features.datasetBinding && editorEnabled
      ? [{ key: 'datasets' as const, label: localeService.t('pdfs.sidebar.datasetsTab') || '数据集' }]
      : []),
  ];

  const effectiveTab: PdfLeftSidebarTab = availableTabs.some((t) => t.key === tab) ? tab : 'pages';

  const commitBookmarks = (nextBookmarks: IPdfBookmarkItem[]) => {
    commandService.syncExecuteCommand(SetPdfBookmarksCommand.id, {
      unitId: unit.getUnitId(),
      bookmarks: nextBookmarks,
    });
  };

  const handleNavigateBookmark = (item: IPdfBookmarkItem) => {
    const clampedIdx = Math.max(0, Math.min(pageOrder.length - 1, Math.floor(item.pageIndex || 0)));
    const targetPageId = pageOrder[clampedIdx];
    if (!targetPageId) return;
    const topVal = item.topPt ?? item.topOffsetPt;
    void commandService.executeCommand(SelectActivePdfPageOperation.id, {
      pageId: targetPageId,
      ...(typeof topVal === 'number' ? { topPt: topVal } : {}),
    });
  };

  const renderBookmarkItems = (items: IPdfBookmarkItem[], depth = 0): React.ReactNode => {
    return items.map((item, idx) => {
      const hasChildren = Boolean(item.children && item.children.length > 0);
      const isCollapsed = Boolean(collapsedBookmarkIds[item.id]);
      const isRenaming = editingBookmarkId === item.id;
      const clampedPageIdx = Math.max(0, Math.min(pageOrder.length - 1, Math.floor(item.pageIndex || 0)));
      const isTargetActive = pageOrder[clampedPageIdx] === activePageId;

      return (
        <div key={item.id} className="univer-pdf-bookmark-branch" data-testid={`pdf-bookmark-node-${item.id}`}>
          <div
            className={`univer-pdf-bookmark-row ${isTargetActive ? 'is-active' : ''}`}
            style={{ paddingLeft: 6 + depth * 12 }}
            onClick={() => {
              if (!isRenaming) {
                handleNavigateBookmark(item);
              }
            }}
          >
            <button
              type="button"
              className="univer-pdf-bookmark-chevron"
              style={{ visibility: hasChildren ? 'visible' : 'hidden' }}
              title={isCollapsed ? '展开子书签' : '折叠子书签'}
              onClick={(e) => {
                e.stopPropagation();
                setCollapsedBookmarkIds((prev) => ({
                  ...prev,
                  [item.id]: !prev[item.id],
                }));
              }}
            >
              {isCollapsed ? '▸' : '▾'}
            </button>

            {isRenaming && editorEnabled ? (
              <input
                type="text"
                className="univer-pdf-inline-rename-input"
                value={editingBookmarkTitle}
                autoFocus
                onClick={(e) => e.stopPropagation()}
                onChange={(e) => setEditingBookmarkTitle(e.target.value)}
                onBlur={() => {
                  const trimmed = editingBookmarkTitle.trim();
                  if (trimmed && trimmed !== item.title) {
                    commitBookmarks(patchBookmarkInTree(bookmarks, item.id, { title: trimmed }));
                  }
                  setEditingBookmarkId(null);
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    const trimmed = editingBookmarkTitle.trim();
                    if (trimmed && trimmed !== item.title) {
                      commitBookmarks(patchBookmarkInTree(bookmarks, item.id, { title: trimmed }));
                    }
                    setEditingBookmarkId(null);
                  } else if (e.key === 'Escape') {
                    setEditingBookmarkId(null);
                  }
                }}
              />
            ) : (
              <span
                className="univer-pdf-bookmark-title"
                title={`${item.title} (P${clampedPageIdx + 1})`}
                onDoubleClick={(e) => {
                  if (!editorEnabled) return;
                  e.stopPropagation();
                  setEditingBookmarkId(item.id);
                  setEditingBookmarkTitle(item.title);
                }}
              >
                {item.title}
              </span>
            )}

            {editorEnabled ? (
              <select
                className="univer-pdf-bookmark-page-select"
                title="目标页码"
                value={clampedPageIdx}
                onClick={(e) => e.stopPropagation()}
                onChange={(e) => {
                  const nextPageIndex = Math.max(0, Number(e.target.value) || 0);
                  commitBookmarks(patchBookmarkInTree(bookmarks, item.id, { pageIndex: nextPageIndex }));
                }}
              >
                {pageOrder.map((pid, pIdx) => (
                  <option key={pid} value={pIdx}>
                    P{pIdx + 1}
                  </option>
                ))}
              </select>
            ) : (
              <span className="univer-pdf-bookmark-page-badge">P{clampedPageIdx + 1}</span>
            )}
          </div>

          {editorEnabled && (
            <div className="univer-pdf-bookmark-actions" onClick={(e) => e.stopPropagation()}>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                style={{ padding: '1px 4px', fontSize: 9.5 }}
                title="新增子书签"
                onClick={() => {
                  const childCount = (item.children ?? []).length + 1;
                  const newChild: IPdfBookmarkItem = {
                    id: `bm-${generateRandomId(5)}`,
                    title: `${item.title}.${childCount}`,
                    pageIndex: clampedPageIdx,
                  };
                  setCollapsedBookmarkIds((prev) => ({ ...prev, [item.id]: false }));
                  commitBookmarks(appendChildBookmarkToTree(bookmarks, item.id, newChild));
                }}
              >
                + 子书签
              </button>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                style={{ padding: '1px 4px', fontSize: 9.5 }}
                title="重命名书签"
                onClick={() => {
                  setEditingBookmarkId(item.id);
                  setEditingBookmarkTitle(item.title);
                }}
              >
                重命名
              </button>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                style={{ padding: '1px 4px', fontSize: 9.5 }}
                disabled={idx === 0}
                title="上移"
                onClick={() => commitBookmarks(reorderBookmarkInTree(bookmarks, item.id, -1))}
              >
                ↑
              </button>
              <button
                type="button"
                className="univer-pdf-mini-btn"
                style={{ padding: '1px 4px', fontSize: 9.5 }}
                disabled={idx === items.length - 1}
                title="下移"
                onClick={() => commitBookmarks(reorderBookmarkInTree(bookmarks, item.id, 1))}
              >
                ↓
              </button>
              <button
                type="button"
                className="univer-pdf-mini-btn is-danger"
                style={{ padding: '1px 4px', fontSize: 9.5 }}
                title="删除书签"
                onClick={() => commitBookmarks(deleteBookmarkFromTree(bookmarks, item.id))}
              >
                ×
              </button>
            </div>
          )}

          {hasChildren && !isCollapsed && (
            <div className="univer-pdf-bookmark-children">
              {renderBookmarkItems(item.children!, depth + 1)}
            </div>
          )}
        </div>
      );
    });
  };

  return (
    <div className="univer-pdf-left-sidebar">
      <div className="univer-pdf-left-tabs" role="tablist">
        {availableTabs.map((item) => (
          <button
            key={item.key}
            type="button"
            role="tab"
            aria-selected={effectiveTab === item.key}
            data-testid={`pdf-sidebar-tab-${item.key}`}
            className={`univer-pdf-left-tab ${effectiveTab === item.key ? 'is-active' : ''}`}
            onClick={() => setTab(item.key)}
          >
            {item.label}
            {item.key === 'pages' ? ` (${pageOrder.length})` : ''}
            {item.key === 'bookmarks' && totalBookmarkCount > 0 ? ` (${totalBookmarkCount})` : ''}
            {item.key === 'layers' && layers.length > 0 ? ` (${layers.length})` : ''}
          </button>
        ))}
      </div>

      {effectiveTab === 'pages' && (
        <div className="univer-pdf-thumb-list">
          <div style={{ display: 'grid', gridTemplateColumns: editorEnabled && features.cropBox ? '1fr 1fr' : '1fr', gap: 4 }}>
            <button
              type="button"
              data-testid="pdf-sidebar-split-extract-btn"
              className="univer-pdf-mini-btn"
              style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
              onClick={() => void commandService.executeCommand(OpenPdfSplitModalOperation.id, { open: true })}
            >
              <UiSplitMergeIcon />
              <span>拆分提取</span>
            </button>
            {editorEnabled && features.cropBox && (
              <button
                type="button"
                data-testid="pdf-sidebar-crop-mode-btn"
                className="univer-pdf-mini-btn"
                style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                onClick={() =>
                  void commandService.executeCommand(SetPdfInteractionModeOperation.id, { mode: 'crop' })
                }
              >
                <UiCropIcon />
                <span>页面裁切</span>
              </button>
            )}
          </div>
          {editorEnabled && (
            <div className="univer-pdf-thumb-toolbar" style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
              <button
                type="button"
                className="univer-pdf-mini-btn is-soft-primary"
                style={{ width: '100%' }}
                onClick={() => commandService.syncExecuteCommand(AddPdfPageCommand.id)}
              >
                + {localeService.t('pdfs.sidebar.addPage')}
              </button>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                {isPdfElementTypeAllowed(PdfElementType.ELLIPSE, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.ELLIPSE,
                      })
                    }
                  >
                    <UiEllipseIcon />
                    <span>椭圆</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.POLYGON, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.POLYGON,
                      })
                    }
                  >
                    <UiPolygonIcon />
                    <span>多边形</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.LINE, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.LINE,
                      })
                    }
                  >
                    <UiArrowLineIcon />
                    <span>箭头线</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.SVG, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.SVG,
                      })
                    }
                  >
                    + SVG 矢量
                  </button>
                )}
                {features.form && isPdfElementTypeAllowed(PdfElementType.CHECKBOX, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.CHECKBOX,
                      })
                    }
                  >
                    + 复选框
                  </button>
                )}
                {features.form && isPdfElementTypeAllowed(PdfElementType.RADIO_GROUP, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.RADIO_GROUP,
                      })
                    }
                  >
                    + 单选组
                  </button>
                )}
                {features.form && isPdfElementTypeAllowed(PdfElementType.SELECT, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.SELECT,
                      })
                    }
                  >
                    + 下拉框
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.CIRCLE_MARK, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.CIRCLE_MARK,
                      })
                    }
                  >
                    <UiCircleMarkIcon />
                    <span>圈选标记</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.DATE_TIME, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.DATE_TIME,
                      })
                    }
                  >
                    <UiDateTimeIcon />
                    <span>日期时间</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.SIGNATURE, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.SIGNATURE,
                      })
                    }
                  >
                    <UiSignatureIcon />
                    <span>手写签名</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.ANNOTATION, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4, gridColumn: 'span 2' }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.ANNOTATION,
                        element: {
                          name: '高亮/下划线批注',
                          annotationType: 'highlight',
                          color: '#facc15',
                          opacity: 0.38,
                          status: 'open',
                        } as any,
                      })
                    }
                  >
                    <UiHighlightAnnotIcon />
                    <span>+ 高亮/下划线批注</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.ANNOTATION, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.ANNOTATION,
                        element: {
                          name: '审阅便签',
                          annotationType: 'stickyNote',
                          color: '#2C53F1',
                          comment: '请复核此处条款内容',
                          status: 'open',
                        } as any,
                      })
                    }
                  >
                    <UiStickyNoteIcon />
                    <span>+ 审阅便签</span>
                  </button>
                )}
                {isPdfElementTypeAllowed(PdfElementType.REDACTION, features) && (
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: 4 }}
                    onClick={() =>
                      commandService.syncExecuteCommand(AddPdfElementCommand.id, {
                        elementType: PdfElementType.REDACTION,
                        element: {
                          name: '脱敏涂黑',
                          fillColor: '#000000',
                          overlayLabel: '[CONFIDENTIAL]',
                        } as any,
                      })
                    }
                  >
                    <UiRedactionIcon />
                    <span>+ 脱敏涂黑</span>
                  </button>
                )}
              </div>
              {features.ai && (
                <div
                  style={{
                    marginTop: 4,
                    padding: '6px 7px',
                    background: '#F9FAFB',
                    border: '1px solid #E3E5EA',
                    borderRadius: 5,
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 4,
                  }}
                >
                  <div
                    style={{
                      fontSize: 10.5,
                      fontWeight: 600,
                      color: '#1B1C1F',
                      display: 'flex',
                      alignItems: 'center',
                      gap: 4,
                    }}
                  >
                    <UiAiLayoutIcon style={{ color: '#4E5565' }} />
                    <span>AI 智能票据套打生成</span>
                  </div>
                  <input
                    type="text"
                    value={aiQuickPrompt}
                    onChange={(e) => setAiQuickPrompt(e.target.value)}
                    placeholder="输入票据尺寸与要素..."
                    style={{
                      width: '100%',
                      boxSizing: 'border-box',
                      fontSize: 10.5,
                      padding: '3px 5px',
                      border: '1px solid #D5D8DF',
                      borderRadius: 4,
                      color: '#1B1C1F',
                      background: '#FFFFFF',
                    }}
                  />
                  <button
                    type="button"
                    className="univer-pdf-mini-btn"
                    style={{ width: '100%' }}
                    onClick={async () => {
                      const generated = await ioService.generateTemplateByAi(aiQuickPrompt);
                      commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
                        unitId: unit.getUnitId(),
                        snapshot: { ...generated, id: unit.getUnitId() },
                      });
                    }}
                  >
                    AI 生成套打版面
                  </button>
                </div>
              )}

              {/* Embedded File Attachments (`/EmbeddedFiles`) Sub-section */}
              {features.attachments && (
                <div
                  style={{
                    padding: '6px 7px',
                    background: '#F9FAFB',
                    border: '1px solid #E3E5EA',
                    borderRadius: 5,
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 4,
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span style={{ fontSize: 10.5, fontWeight: 600, color: '#1B1C1F', display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                      <UiPaperclipIcon style={{ color: '#4E5565' }} />
                      <span>内嵌附件 ({attachments.length})</span>
                    </span>
                    <button
                      type="button"
                      className="univer-pdf-mini-btn"
                      style={{ padding: '1px 6px', fontSize: 10 }}
                      onClick={() => {
                        const input = document.createElement('input');
                        input.type = 'file';
                        input.onchange = () => {
                          const file = input.files?.[0];
                          if (!file) return;
                          const reader = new FileReader();
                          reader.onload = () => {
                            const dataUri = String(reader.result || '');
                            const comma = dataUri.indexOf(',');
                            const b64 = comma >= 0 ? dataUri.slice(comma + 1) : dataUri;
                            const nextAtts: IPdfAttachment[] = [
                              ...attachments,
                              {
                                id: `att-${generateRandomId(6)}`,
                                fileName: file.name,
                                mimeType: file.type || 'application/octet-stream',
                                dataBase64: b64,
                              },
                            ];
                            commandService.syncExecuteCommand(SetPdfAttachmentsCommand.id, {
                              unitId: unit.getUnitId(),
                              attachments: nextAtts,
                            });
                          };
                          reader.readAsDataURL(file);
                        };
                        input.click();
                      }}
                    >
                      + 附件
                    </button>
                  </div>
                  {attachments.map((att) => (
                    <div
                      key={att.id}
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        gap: 4,
                        padding: '2px 5px',
                        background: '#FFFFFF',
                        border: '1px solid #E3E5EA',
                        borderRadius: 4,
                        fontSize: 10,
                      }}
                    >
                      <span
                        style={{ flex: 1, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', color: '#31363F' }}
                        title={att.fileName}
                      >
                        {att.fileName}
                      </span>
                      <button
                        type="button"
                        className="univer-pdf-mini-btn is-danger"
                        style={{ padding: '1px 4px', fontSize: 9.5 }}
                        onClick={() =>
                          commandService.syncExecuteCommand(SetPdfAttachmentsCommand.id, {
                            unitId: unit.getUnitId(),
                            attachments: attachments.filter((a) => a.id !== att.id),
                          })
                        }
                      >
                        ×
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}

          {pageOrder.map((pid, idx) => {
            const p = currentSnapshot.document.pages[pid];
            if (!p) return null;
            const pSize = p.pageSize ?? currentSnapshot.document.pageSize;
            const thumbWidth = 132;
            const scale = thumbWidth / pSize.width;
            const thumbHeight = Math.round(pSize.height * scale);
            const pageEls = unit.getPageElementsOrdered(pid);
            const isActive = pid === activePageId;

            return (
              <div
                key={pid}
                className={`univer-pdf-thumb-card ${isActive ? 'is-active' : ''}`}
                onClick={() => commandService.executeCommand(SelectActivePdfPageOperation.id, { pageId: pid })}
              >
                <div className="univer-pdf-thumb-header">
                  <span className="univer-pdf-thumb-index">
                    {idx + 1}. {p.title || `Page ${idx + 1}`}
                    {p.rotation ? ` (${p.rotation}°)` : ''}
                  </span>
                  {editorEnabled && (
                    <div className="univer-pdf-thumb-actions" onClick={(e) => e.stopPropagation()}>
                      {features.pageRotate && (
                        <button
                          type="button"
                          title="顺时针旋转 90°"
                          onClick={() => {
                            const nextRot = ((((p.rotation ?? 0) + 90) % 360) as PdfPageRotation);
                            commandService.syncExecuteCommand(RotatePdfPageCommand.id, {
                              pageId: pid,
                              rotation: nextRot,
                            });
                          }}
                        >
                          <UiRotateIcon />
                        </button>
                      )}
                      {idx > 0 && (
                        <button type="button" title="上移页面" onClick={() => movePage(idx, -1)}>
                          <svg viewBox="0 0 12 12" width="11" height="11" fill="none" stroke="currentColor" strokeWidth="1.6">
                            <path d="M6 9.5V2.5M3 5.5L6 2.5L9 5.5" strokeLinecap="round" strokeLinejoin="round" />
                          </svg>
                        </button>
                      )}
                      {idx < pageOrder.length - 1 && (
                        <button type="button" title="下移页面" onClick={() => movePage(idx, 1)}>
                          <svg viewBox="0 0 12 12" width="11" height="11" fill="none" stroke="currentColor" strokeWidth="1.6">
                            <path d="M6 2.5V9.5M3 6.5L6 9.5L9 6.5" strokeLinecap="round" strokeLinejoin="round" />
                          </svg>
                        </button>
                      )}
                      {pageOrder.length > 1 && (
                        <button
                          type="button"
                          title="删除页"
                          onClick={() => commandService.syncExecuteCommand(RemovePdfPageCommand.id, { pageId: pid })}
                        >
                          ×
                        </button>
                      )}
                    </div>
                  )}
                </div>

                <div
                  className="univer-pdf-thumb-preview"
                  style={{
                    width: thumbWidth,
                    height: thumbHeight,
                    backgroundColor: p.backgroundColor || '#FFFFFF',
                    transform: p.rotation ? `rotate(${p.rotation}deg)` : undefined,
                  }}
                >
                  {currentSnapshot.sourceDocumentRef?.dataUri && (
                    <LazyBasePdfThumbnailCanvas
                      dataUri={currentSnapshot.sourceDocumentRef.dataUri}
                      sourcePageNumber={p.sourcePageNumber ?? idx + 1}
                      width={thumbWidth}
                      height={thumbHeight}
                    />
                  )}
                  {pageEls.map((el) => {
                    if (el.hidden || (el.layerId && hiddenLayerSet.has(el.layerId))) return null;
                    return (
                      <div
                        key={el.id}
                        style={{
                          position: 'absolute',
                          left: el.transform.left * scale,
                          top: el.transform.top * scale,
                          width: Math.max(2, el.transform.width * scale),
                          height: Math.max(2, el.transform.height * scale),
                          backgroundColor:
                            el.type === PdfElementType.REDACTION
                              ? '#1B1C1F'
                              : el.type === PdfElementType.ANNOTATION
                                ? 'rgba(44, 83, 241, 0.18)'
                                : el.type === PdfElementType.TABLE
                                  ? 'rgba(44, 83, 241, 0.1)'
                                  : el.type === PdfElementType.QRCODE || el.type === PdfElementType.BARCODE
                                    ? 'rgba(49, 54, 63, 0.16)'
                                    : 'rgba(125, 134, 152, 0.14)',
                          border:
                            el.type === PdfElementType.REDACTION
                              ? '1px solid #1B1C1F'
                              : '1px solid rgba(125, 134, 152, 0.28)',
                          borderRadius: 1,
                        }}
                      />
                    );
                  })}

                  {/* Live Blue Viewport Indicator Box */}
                  {isActive && (
                    <div
                      className="univer-pdf-thumb-viewport-box"
                      style={{
                        left: `${viewportRatio.left * 100}%`,
                        top: `${viewportRatio.top * 100}%`,
                        width: `${viewportRatio.width * 100}%`,
                        height: `${viewportRatio.height * 100}%`,
                      }}
                    >
                      <span className="univer-pdf-thumb-viewport-dot" />
                    </div>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      )}

      {effectiveTab === 'bookmarks' && features.bookmarks && (
        <div className="univer-pdf-bookmarks-panel" data-testid="pdf-sidebar-bookmarks-panel">
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 6 }}>
            <span style={{ fontSize: 11, fontWeight: 600, color: '#1B1C1F', display: 'inline-flex', alignItems: 'center', gap: 4 }}>
              <UiBookmarkIcon style={{ color: '#4E5565' }} />
              <span>书签目录 (/Outlines)</span>
            </span>
            {editorEnabled && (
              <button
                type="button"
                data-testid="pdf-bookmark-add-root"
                className="univer-pdf-mini-btn is-soft-primary"
                style={{ padding: '2px 7px', fontSize: 10.5 }}
                onClick={() => {
                  const nextRoot: IPdfBookmarkItem = {
                    id: `bm-${generateRandomId(5)}`,
                    title: `第 ${bookmarks.length + 1} 节`,
                    pageIndex: activePageIndex,
                  };
                  commitBookmarks([...bookmarks, nextRoot]);
                }}
              >
                + 新增书签
              </button>
            )}
          </div>

          {bookmarks.length === 0 ? (
            <div className="univer-pdf-empty-note">
              暂无文档书签，点击「+ 新增书签」建立多级章节大纲
            </div>
          ) : (
            <div className="univer-pdf-bookmark-tree">{renderBookmarkItems(bookmarks, 0)}</div>
          )}
        </div>
      )}

      {effectiveTab === 'layers' && features.layers && (
        <div className="univer-pdf-layers-panel" data-testid="pdf-sidebar-layers-panel">
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 6 }}>
            <span style={{ fontSize: 11, fontWeight: 600, color: '#1B1C1F', display: 'inline-flex', alignItems: 'center', gap: 4 }}>
              <UiLayersIcon style={{ color: '#4E5565' }} />
              <span>可选图层 (/OCProperties)</span>
            </span>
            {editorEnabled && (
              <button
                type="button"
                data-testid="pdf-layer-add-btn"
                className="univer-pdf-mini-btn is-soft-primary"
                style={{ padding: '2px 7px', fontSize: 10.5 }}
                onClick={() =>
                  commandService.syncExecuteCommand(AddPdfLayerCommand.id, {
                    unitId: unit.getUnitId(),
                    layer: {
                      name: `图层 ${layers.length + 1}`,
                      visible: true,
                      locked: false,
                      printable: true,
                    },
                  })
                }
              >
                + 新建图层
              </button>
            )}
          </div>

          {layers.length === 0 ? (
            <div className="univer-pdf-empty-note">
              暂无自定义图层，点击「+ 新建图层」管理套打背景层、签章层或显隐打印层
            </div>
          ) : (
            <div className="univer-pdf-layer-list">
              {layers.map((layer) => {
                const isRenamingLayer = editingLayerId === layer.id;
                return (
                  <div
                    key={layer.id}
                    className="univer-pdf-layer-card"
                    data-testid={`pdf-layer-card-${layer.id}`}
                  >
                    <div className="univer-pdf-layer-row">
                      <button
                        type="button"
                        data-testid={`pdf-layer-toggle-visible-${layer.id}`}
                        className={`univer-pdf-layer-icon-btn ${layer.visible !== false ? 'is-on' : 'is-off'}`}
                        title={layer.visible === false ? '当前隐藏，点击显示图层' : '当前显示，点击隐藏图层'}
                        onClick={() =>
                          commandService.syncExecuteCommand(UpdatePdfLayerCommand.id, {
                            unitId: unit.getUnitId(),
                            layerId: layer.id,
                            patch: { visible: layer.visible === false },
                          })
                        }
                      >
                        {layer.visible === false ? <UiEyeOffIcon /> : <UiEyeIcon />}
                      </button>

                      <button
                        type="button"
                        data-testid={`pdf-layer-toggle-printable-${layer.id}`}
                        className={`univer-pdf-layer-icon-btn ${layer.printable !== false ? 'is-on' : 'is-off'}`}
                        disabled={!editorEnabled}
                        title={layer.printable === false ? '导出打印时隐藏，点击允许打印' : '允许打印，点击设为仅屏幕显示'}
                        onClick={() =>
                          commandService.syncExecuteCommand(UpdatePdfLayerCommand.id, {
                            unitId: unit.getUnitId(),
                            layerId: layer.id,
                            patch: { printable: layer.printable === false },
                          })
                        }
                      >
                        <UiPrinterIcon style={{ width: 13, height: 13 }} />
                      </button>

                      <button
                        type="button"
                        data-testid={`pdf-layer-toggle-locked-${layer.id}`}
                        className={`univer-pdf-layer-icon-btn ${layer.locked ? 'is-locked' : ''}`}
                        disabled={!editorEnabled}
                        title={layer.locked ? '图层已锁定，点击解锁' : '点击锁定此图层元素'}
                        onClick={() =>
                          commandService.syncExecuteCommand(UpdatePdfLayerCommand.id, {
                            unitId: unit.getUnitId(),
                            layerId: layer.id,
                            patch: { locked: !layer.locked },
                          })
                        }
                      >
                        {layer.locked ? <UiLockIcon /> : <UiUnlockIcon />}
                      </button>

                      {isRenamingLayer && editorEnabled ? (
                        <input
                          type="text"
                          className="univer-pdf-inline-rename-input"
                          value={editingLayerName}
                          autoFocus
                          onChange={(e) => setEditingLayerName(e.target.value)}
                          onBlur={() => {
                            const trimmed = editingLayerName.trim();
                            if (trimmed && trimmed !== layer.name) {
                              commandService.syncExecuteCommand(UpdatePdfLayerCommand.id, {
                                unitId: unit.getUnitId(),
                                layerId: layer.id,
                                patch: { name: trimmed },
                              });
                            }
                            setEditingLayerId(null);
                          }}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') {
                              const trimmed = editingLayerName.trim();
                              if (trimmed && trimmed !== layer.name) {
                                commandService.syncExecuteCommand(UpdatePdfLayerCommand.id, {
                                  unitId: unit.getUnitId(),
                                  layerId: layer.id,
                                  patch: { name: trimmed },
                                });
                              }
                              setEditingLayerId(null);
                            } else if (e.key === 'Escape') {
                              setEditingLayerId(null);
                            }
                          }}
                        />
                      ) : (
                        <span
                          className={`univer-pdf-layer-name ${layer.visible === false ? 'is-muted' : ''}`}
                          title={layer.name}
                          onDoubleClick={() => {
                            if (!editorEnabled) return;
                            setEditingLayerId(layer.id);
                            setEditingLayerName(layer.name);
                          }}
                        >
                          {layer.name}
                        </span>
                      )}

                      {editorEnabled && (
                        <>
                          <button
                            type="button"
                            className="univer-pdf-mini-btn"
                            style={{ padding: '1px 4px', fontSize: 9.5 }}
                            title="重命名图层"
                            onClick={() => {
                              setEditingLayerId(layer.id);
                              setEditingLayerName(layer.name);
                            }}
                          >
                            改名
                          </button>
                          <button
                            type="button"
                            data-testid={`pdf-layer-delete-${layer.id}`}
                            className="univer-pdf-mini-btn is-danger"
                            style={{ padding: '1px 4px', fontSize: 9.5 }}
                            title="删除图层"
                            onClick={() =>
                              commandService.syncExecuteCommand(RemovePdfLayerCommand.id, {
                                unitId: unit.getUnitId(),
                                layerId: layer.id,
                              })
                            }
                          >
                            ×
                          </button>
                        </>
                      )}
                    </div>

                    {editorEnabled && selectedIds.length > 0 && (
                      <button
                        type="button"
                        data-testid={`pdf-layer-assign-selected-${layer.id}`}
                        className="univer-pdf-mini-btn is-soft-primary"
                        style={{ width: '100%', padding: '2px 6px', fontSize: 10 }}
                        onClick={() =>
                          commandService.syncExecuteCommand(AssignPdfElementLayerCommand.id, {
                            unitId: unit.getUnitId(),
                            pageId: activePageId,
                            elementIds: selectedIds,
                            layerId: layer.id,
                          })
                        }
                      >
                        将选中元素移入此图层 ({selectedIds.length})
                      </button>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </div>
      )}

      {effectiveTab === 'datasets' && features.datasetBinding && (
        <div className="univer-pdf-dataset-panel">
          <div className="univer-pdf-dataset-tip">拖拽字段到画布或点击直接插入绑定组件</div>
          {datasets.length === 0 ? (
            <div className="univer-pdf-empty-note">当前文档暂未配置数据集 Schema</div>
          ) : (
            datasets.map((ds) => (
              <div key={ds.code} className="univer-pdf-dataset-group">
                <div className="univer-pdf-dataset-title">
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                    <UiDatabaseIcon />
                    <span>{ds.name}</span>
                  </span>
                  <code>{ds.code}</code>
                </div>
                <div className="univer-pdf-dataset-fields">
                  {ds.fields.map((f) => (
                    <div
                      key={f.key}
                      className="univer-pdf-dataset-field"
                      draggable
                      onDragStart={(e) => {
                        e.dataTransfer.setData('application/x-univer-pdf-field', JSON.stringify(f));
                        e.dataTransfer.effectAllowed = 'copy';
                      }}
                      onClick={() => handleInsertField(f)}
                      title={`点击或拖拽插入 \${${f.key}}`}
                    >
                      <span className="univer-pdf-field-tag">{f.type}</span>
                      <span className="univer-pdf-field-label">{f.label}</span>
                      <code className="univer-pdf-field-key">{f.key}</code>
                    </div>
                  ))}
                </div>
              </div>
            ))
          )}
        </div>
      )}
    </div>
  );
};
