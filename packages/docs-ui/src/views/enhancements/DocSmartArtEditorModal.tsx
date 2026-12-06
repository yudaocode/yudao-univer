import {
  type DocumentDataModel,
  generateRandomId,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  type DocSmartArtLayout,
  type IDocSmartArtNode,
  type IDocSmartArtSpec,
  InsertDocSmartArtCommand,
  listLiveSmartArts,
  renderSmartArtSvg,
  UpdateDocSmartArtCommand,
} from '@yudaocode/univer-docs';
import React, { useMemo, useState } from 'react';
import { IDocsUIFeatureService } from '../../services/docs-ui-feature.service';

const SMARTART_LAYOUT_OPTIONS: ReadonlyArray<{
  value: DocSmartArtLayout;
  label: string;
  desc: string;
}> = [
  { value: 'process', label: '递进流程', desc: 'process' },
  { value: 'hierarchy', label: '组织层级', desc: 'hierarchy' },
  { value: 'cycle', label: '闭环循环', desc: 'cycle' },
  { value: 'list', label: '分组列表', desc: 'list' },
  { value: 'matrix', label: '四象限矩阵', desc: 'matrix' },
];

const ACCENT_PALETTE: ReadonlyArray<string> = [
  '#2C53F1',
  '#059669',
  '#D97706',
  '#DC2626',
  '#7C3AED',
  '#0EA5E9',
  '#334155',
];

function createDefaultNodes(): IDocSmartArtNode[] {
  return [
    { id: 'sa_n1', label: '需求立项', subLabel: '业务调研与目标确认', subtitle: '业务调研与目标确认' },
    { id: 'sa_n2', label: '方案评审', subLabel: '架构设计与合规核验', subtitle: '架构设计与合规核验' },
    { id: 'sa_n3', label: '交付上线', subLabel: '联调测试与归档签署', subtitle: '联调测试与归档签署' },
  ];
}

function cloneNodeTree(nodes: IDocSmartArtNode[]): IDocSmartArtNode[] {
  return (nodes ?? []).map((n) => ({
    ...n,
    id: n.id || `nd_${generateRandomId(5)}`,
    subtitle: n.subtitle ?? n.subLabel ?? '',
    subLabel: n.subLabel ?? n.subtitle ?? '',
    ...(n.children?.length ? { children: cloneNodeTree(n.children) } : {}),
  }));
}

function updateNodeAtPath(
  nodes: IDocSmartArtNode[],
  path: number[],
  updater: (node: IDocSmartArtNode) => IDocSmartArtNode
): IDocSmartArtNode[] {
  if (path.length === 0) return nodes;
  const [head, ...rest] = path;
  return nodes.map((nd, idx) => {
    if (idx !== head) return nd;
    if (rest.length === 0) {
      return updater(nd);
    }
    return {
      ...nd,
      children: updateNodeAtPath(nd.children ?? [], rest, updater),
    };
  });
}

function appendChildAtPath(
  nodes: IDocSmartArtNode[],
  path: number[],
  child: IDocSmartArtNode
): IDocSmartArtNode[] {
  return updateNodeAtPath(nodes, path, (nd) => ({
    ...nd,
    children: [...(nd.children ?? []), child],
  }));
}

function moveNodeAtPath(
  nodes: IDocSmartArtNode[],
  path: number[],
  delta: -1 | 1
): IDocSmartArtNode[] {
  if (path.length === 0) return nodes;
  if (path.length === 1) {
    const idx = path[0]!;
    const target = idx + delta;
    if (target < 0 || target >= nodes.length) return nodes;
    const copy = [...nodes];
    const [picked] = copy.splice(idx, 1);
    copy.splice(target, 0, picked!);
    return copy;
  }
  const parentPath = path.slice(0, -1);
  const childIdx = path[path.length - 1]!;
  return updateNodeAtPath(nodes, parentPath, (parent) => {
    const list = [...(parent.children ?? [])];
    const target = childIdx + delta;
    if (target < 0 || target >= list.length) return parent;
    const [picked] = list.splice(childIdx, 1);
    list.splice(target, 0, picked!);
    return { ...parent, children: list };
  });
}

function deleteNodeAtPath(nodes: IDocSmartArtNode[], path: number[]): IDocSmartArtNode[] {
  if (path.length === 0) return nodes;
  if (path.length === 1) {
    if (nodes.length <= 1) return nodes;
    return nodes.filter((_, idx) => idx !== path[0]);
  }
  const parentPath = path.slice(0, -1);
  const childIdx = path[path.length - 1]!;
  return updateNodeAtPath(nodes, parentPath, (parent) => ({
    ...parent,
    children: (parent.children ?? []).filter((_, idx) => idx !== childIdx),
  }));
}

function renderLayoutIcon(layout: DocSmartArtLayout, active: boolean): React.ReactNode {
  const stroke = active ? '#2C53F1' : '#475569';
  if (layout === 'hierarchy') {
    return (
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <rect x="5" y="1.5" width="6" height="3.5" rx="1" stroke={stroke} strokeWidth="1.3" />
        <rect x="1.5" y="10.5" width="5" height="3.5" rx="1" stroke={stroke} strokeWidth="1.3" />
        <rect x="9.5" y="10.5" width="5" height="3.5" rx="1" stroke={stroke} strokeWidth="1.3" />
        <path d="M8 5V8M4 8H12M4 8V10.5M12 8V10.5" stroke={stroke} strokeWidth="1.2" />
      </svg>
    );
  }
  if (layout === 'cycle') {
    return (
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <circle cx="8" cy="8" r="5.5" stroke={stroke} strokeWidth="1.3" strokeDasharray="3 1.5" />
        <path d="M10.5 2.3L12.8 3.2L11.6 5.3" stroke={stroke} strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
      </svg>
    );
  }
  if (layout === 'list') {
    return (
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <rect x="2" y="2.5" width="12" height="3" rx="1" stroke={stroke} strokeWidth="1.2" />
        <rect x="2" y="6.8" width="12" height="3" rx="1" stroke={stroke} strokeWidth="1.2" />
        <rect x="2" y="11.1" width="12" height="3" rx="1" stroke={stroke} strokeWidth="1.2" />
      </svg>
    );
  }
  if (layout === 'matrix') {
    return (
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <rect x="2" y="2" width="5.2" height="5.2" rx="1" stroke={stroke} strokeWidth="1.2" />
        <rect x="8.8" y="2" width="5.2" height="5.2" rx="1" stroke={stroke} strokeWidth="1.2" />
        <rect x="2" y="8.8" width="5.2" height="5.2" rx="1" stroke={stroke} strokeWidth="1.2" />
        <rect x="8.8" y="8.8" width="5.2" height="5.2" rx="1" stroke={stroke} strokeWidth="1.2" />
      </svg>
    );
  }
  return (
    <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <rect x="1.5" y="5.5" width="3.8" height="5" rx="1" stroke={stroke} strokeWidth="1.2" />
      <rect x="6.1" y="5.5" width="3.8" height="5" rx="1" stroke={stroke} strokeWidth="1.2" />
      <rect x="10.7" y="5.5" width="3.8" height="5" rx="1" stroke={stroke} strokeWidth="1.2" />
    </svg>
  );
}

export const DocSmartArtEditorModal: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const featureService = useDependency(IDocsUIFeatureService);

  const editingSmartArtId = useObservable(
    featureService.editingSmartArtId$,
    featureService.getEditingSmartArtId()
  );
  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    false,
    [instanceService]
  );

  const [syncedKey, setSyncedKey] = useState<string | null>(null);
  const [title, setTitle] = useState('业务核心结构图示');
  const [layout, setLayout] = useState<DocSmartArtLayout>('process');
  const [accentColor, setAccentColor] = useState('#2C53F1');
  const [nodes, setNodes] = useState<IDocSmartArtNode[]>(createDefaultNodes);
  const [width, setWidth] = useState(440);
  const [height, setHeight] = useState(210);

  const activeSyncKey = editingSmartArtId && unit ? `${unit.getUnitId()}:${editingSmartArtId}` : null;
  if (activeSyncKey && syncedKey !== activeSyncKey && unit) {
    setSyncedKey(activeSyncKey);
    if (editingSmartArtId === '__new__') {
      setTitle('业务核心结构图示');
      setLayout('process');
      setAccentColor('#2C53F1');
      setNodes(createDefaultNodes());
      setWidth(440);
      setHeight(210);
    } else {
      const existing = listLiveSmartArts(unit.getSnapshot()).find((s) => s.id === editingSmartArtId);
      if (existing) {
        setTitle(existing.title || '');
        setLayout(existing.layout || 'process');
        setAccentColor(existing.accentColor || '#2C53F1');
        setNodes(existing.nodes?.length ? cloneNodeTree(existing.nodes) : createDefaultNodes());
        setWidth(existing.width ?? 440);
        setHeight(existing.height ?? 210);
      }
    }
  } else if (!activeSyncKey && syncedKey !== null) {
    setSyncedKey(null);
  }

  const previewSpec: IDocSmartArtSpec = useMemo(
    () => ({
      title,
      layout,
      accentColor,
      nodes,
      width,
      height,
    }),
    [title, layout, accentColor, nodes, width, height]
  );

  const previewSvg = useMemo(() => renderSmartArtSvg(previewSpec), [previewSpec]);

  if (!editingSmartArtId || !unit) return null;

  const handleAddRootNode = () => {
    const nextIdx = nodes.length + 1;
    setNodes((prev) => [
      ...prev,
      {
        id: `nd_${generateRandomId(5)}`,
        label: `节点 ${nextIdx}`,
        subLabel: '',
        subtitle: '',
      },
    ]);
  };

  const handleSave = () => {
    const unitId = unit.getUnitId();
    if (editingSmartArtId === '__new__') {
      commandService.syncExecuteCommand(InsertDocSmartArtCommand.id, {
        unitId,
        spec: previewSpec,
      });
    } else {
      commandService.syncExecuteCommand(UpdateDocSmartArtCommand.id, {
        unitId,
        id: editingSmartArtId,
        patch: previewSpec,
      });
    }
    featureService.closeSmartArtEditor();
  };

  const renderNodeRows = (list: IDocSmartArtNode[], parentPath: number[], depth: number): React.ReactNode =>
    list.map((nd, idx) => {
      const path = [...parentPath, idx];
      const pathKey = path.join('-');
      return (
        <div
          key={nd.id || pathKey}
          style={{
            marginLeft: depth * 18,
            display: 'flex',
            flexDirection: 'column',
            gap: 5,
          }}
        >
          <div
            style={{
              display: 'flex',
              alignItems: 'center',
              gap: 5,
              padding: '5px 7px',
              borderRadius: 6,
              background: depth === 0 ? '#ffffff' : '#f8fafc',
              border: '1px solid #e2e8f0',
            }}
          >
            <span
              style={{
                width: 8,
                height: 8,
                borderRadius: 999,
                background: nd.color || accentColor,
                flexShrink: 0,
              }}
            />
            <input
              type="text"
              data-testid={`yudao-smartart-node-label-${pathKey}`}
              value={nd.label}
              placeholder="节点标题"
              onChange={(e) =>
                setNodes((prev) =>
                  updateNodeAtPath(prev, path, (cur) => ({ ...cur, label: e.target.value }))
                )
              }
              style={{
                flex: 1.1,
                minWidth: 0,
                fontSize: 11.5,
                padding: '3px 6px',
                border: '1px solid #cbd5e1',
                borderRadius: 4,
                fontWeight: 600,
                color: '#1b1c1f',
              }}
            />
            <input
              type="text"
              data-testid={`yudao-smartart-node-sub-${pathKey}`}
              value={nd.subtitle ?? nd.subLabel ?? ''}
              placeholder="副标题 / 备注"
              onChange={(e) =>
                setNodes((prev) =>
                  updateNodeAtPath(prev, path, (cur) => ({
                    ...cur,
                    subLabel: e.target.value,
                    subtitle: e.target.value,
                  }))
                )
              }
              style={{
                flex: 1,
                minWidth: 0,
                fontSize: 11,
                padding: '3px 6px',
                border: '1px solid #e2e8f0',
                borderRadius: 4,
                color: '#475569',
              }}
            />
            {depth < 2 && (
              <button
                type="button"
                data-testid={`yudao-smartart-add-child-${pathKey}`}
                className="yudao-doc-mini-btn is-soft-primary"
                style={{ padding: '2px 6px', fontSize: 10.5, whiteSpace: 'nowrap' }}
                title="新增子节点"
                onClick={() =>
                  setNodes((prev) =>
                    appendChildAtPath(prev, path, {
                      id: `nd_${generateRandomId(5)}`,
                      label: `子节点 ${(nd.children?.length ?? 0) + 1}`,
                      subLabel: '',
                      subtitle: '',
                    })
                  )
                }
              >
                + 新增子节点
              </button>
            )}
            <button
              type="button"
              className="yudao-doc-mini-btn"
              style={{ padding: '2px 5px', fontSize: 10 }}
              disabled={idx === 0}
              title="上移"
              onClick={() => setNodes((prev) => moveNodeAtPath(prev, path, -1))}
            >
              <svg width="10" height="10" viewBox="0 0 12 12" fill="none" aria-hidden="true">
                <path d="M6 2.5V9.5M6 2.5L3 5.5M6 2.5L9 5.5" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              style={{ padding: '2px 5px', fontSize: 10 }}
              disabled={idx === list.length - 1}
              title="下移"
              onClick={() => setNodes((prev) => moveNodeAtPath(prev, path, 1))}
            >
              <svg width="10" height="10" viewBox="0 0 12 12" fill="none" aria-hidden="true">
                <path d="M6 9.5V2.5M6 9.5L3 6.5M6 9.5L9 6.5" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn is-danger"
              style={{ padding: '2px 5px', fontSize: 10 }}
              disabled={depth === 0 && list.length <= 1}
              title="删除节点"
              onClick={() => setNodes((prev) => deleteNodeAtPath(prev, path))}
            >
              删除
            </button>
          </div>
          {nd.children && nd.children.length > 0 && renderNodeRows(nd.children, path, depth + 1)}
        </div>
      );
    });

  return (
    <div
      className="yudao-doc-modal-backdrop"
      data-testid="yudao-smartart-editor-modal"
      onClick={() => featureService.closeSmartArtEditor()}
    >
      <div
        className="yudao-doc-modal-card"
        style={{ width: 'min(960px, 95vw)', height: 'min(660px, 89vh)' }}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="yudao-doc-modal-header">
          <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <span style={{ fontSize: 13.5, fontWeight: 600, color: '#1b1c1f' }}>
              {editingSmartArtId === '__new__' ? '插入智能结构图示 (SmartArt)' : '编辑图示节点与布局'}
            </span>
            <span
              style={{
                fontSize: 10.5,
                padding: '1px 7px',
                borderRadius: 999,
                background: '#f3f5ff',
                color: '#2c53f1',
                fontWeight: 500,
              }}
            >
              矢量 SVG / DOCX / PDF 同步往返
            </span>
          </div>
          <div style={{ display: 'flex', gap: 6 }}>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => featureService.closeSmartArtEditor()}
            >
              取消
            </button>
            <button
              type="button"
              data-testid="yudao-smartart-editor-save"
              className="yudao-doc-mini-btn is-primary"
              onClick={handleSave}
            >
              保存图示
            </button>
          </div>
        </div>

        <div
          style={{
            flex: 1,
            display: 'grid',
            gridTemplateColumns: '1fr 1.2fr',
            gap: 14,
            padding: 16,
            overflow: 'auto',
          }}
        >
          {/* Left: Live Vector SVG Preview + Layout & Palette Switcher */}
          <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
            <div
              data-testid="yudao-smartart-live-preview"
              style={{
                border: '1px solid #e3e5ea',
                borderRadius: 8,
                background: '#f9fafb',
                padding: 10,
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                minHeight: 230,
                overflow: 'hidden',
              }}
              dangerouslySetInnerHTML={{ __html: previewSvg }}
            />

            <label className="yudao-doc-field-row">
              <span>图示标题</span>
              <input
                type="text"
                data-testid="yudao-smartart-title-input"
                value={title}
                onChange={(e) => setTitle(e.target.value)}
                placeholder="输入结构图示标题"
              />
            </label>

            <div className="yudao-doc-field-row">
              <span>图示布局切换</span>
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: 6 }}>
                {SMARTART_LAYOUT_OPTIONS.map((opt) => {
                  const active = layout === opt.value;
                  return (
                    <button
                      key={opt.value}
                      type="button"
                      data-testid={`yudao-smartart-layout-${opt.value}`}
                      onClick={() => setLayout(opt.value)}
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        gap: 5,
                        padding: '5px 8px',
                        borderRadius: 6,
                        border: active ? '1.5px solid #2C53F1' : '1px solid #e2e8f0',
                        background: active ? '#f3f5ff' : '#ffffff',
                        color: active ? '#2C53F1' : '#334155',
                        fontSize: 11.5,
                        fontWeight: active ? 600 : 500,
                        cursor: 'pointer',
                      }}
                    >
                      {renderLayoutIcon(opt.value, active)}
                      <span>{opt.label}</span>
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="yudao-doc-field-row">
              <span>主题配色 (Accent Palette)</span>
              <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                {ACCENT_PALETTE.map((hex) => (
                  <button
                    key={hex}
                    type="button"
                    data-testid={`yudao-smartart-color-${hex.slice(1)}`}
                    onClick={() => setAccentColor(hex)}
                    style={{
                      width: 22,
                      height: 22,
                      borderRadius: 999,
                      background: hex,
                      border: accentColor.toUpperCase() === hex ? '2.5px solid #0f172a' : '2px solid #ffffff',
                      boxShadow: '0 0 0 1px #cbd5e1',
                      cursor: 'pointer',
                      padding: 0,
                    }}
                    title={hex}
                  />
                ))}
              </div>
            </div>
          </div>

          {/* Right: Hierarchical Node-Tree Editor */}
          <div style={{ display: 'flex', flexDirection: 'column', gap: 8, minWidth: 0 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={{ fontSize: 12, fontWeight: 600, color: '#1b1c1f' }}>
                层级节点树编辑器 ({nodes.length} 个主节点)
              </span>
              <button
                type="button"
                data-testid="yudao-smartart-add-node"
                className="yudao-doc-mini-btn is-soft-primary"
                onClick={handleAddRootNode}
              >
                + 新增节点
              </button>
            </div>

            <div
              style={{
                flex: 1,
                display: 'flex',
                flexDirection: 'column',
                gap: 6,
                overflowY: 'auto',
                paddingRight: 2,
              }}
            >
              {renderNodeRows(nodes, [], 0)}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
