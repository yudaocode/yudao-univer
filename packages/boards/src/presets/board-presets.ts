import { generateRandomId, Tools } from '@univerjs/core';
import { layoutBoardMindmap } from '../engine/mindmap-layout';
import type { IBoardElement, IBoardUnitData } from '../types/board-data';
import { syncBoardSnapshotHierarchy } from './board-element-factories';

export function createDefaultBoardUnitData(partial?: Partial<IBoardUnitData>): IBoardUnitData {
  const id = partial?.id || `board-${generateRandomId(6)}`;
  let rawElements: Record<string, IBoardElement> =
    partial?.elements && Object.keys(partial.elements).length > 0
      ? Tools.deepClone(partial.elements)
      : {};
  let elementOrder: string[] = partial?.elementOrder ? [...partial.elementOrder] : [];

  // Hydrate from Pro `pages[activePageId]` if top-level `elements` was omitted
  if (Object.keys(rawElements).length === 0 && partial?.pages) {
    const firstPageId =
      partial.activePageId || partial.pageOrder?.[0] || Object.keys(partial.pages)[0];
    const sourcePage = firstPageId ? partial.pages[firstPageId] : undefined;
    if (sourcePage?.elements) {
      rawElements = Tools.deepClone(sourcePage.elements);
      elementOrder = sourcePage.elementOrder
        ? [...sourcePage.elementOrder]
        : Object.keys(rawElements);
    }
  }

  if (elementOrder.length === 0) {
    elementOrder = Object.keys(rawElements);
  }
  const frameOrder = partial?.frameOrder
    ? [...partial.frameOrder]
    : elementOrder.filter((eid) => rawElements[eid]?.type === 'frame');

  const snapshot: IBoardUnitData = {
    id,
    name: partial?.name ?? '未命名协作白板',
    rev: partial?.rev ?? 1,
    ...(partial?.appVersion ? { appVersion: partial.appVersion } : {}),
    ...(partial?.locale ? { locale: partial.locale } : {}),
    ...(partial?.defaultPageSize
      ? { defaultPageSize: Tools.deepClone(partial.defaultPageSize) }
      : {}),
    ...(partial?.pageOrder ? { pageOrder: [...partial.pageOrder] } : {}),
    ...(partial?.pages ? { pages: Tools.deepClone(partial.pages) } : {}),
    ...(partial?.activePageId ? { activePageId: partial.activePageId } : {}),
    ...(partial?.theme ? { theme: Tools.deepClone(partial.theme) } : {}),
    ...(partial?.themes ? { themes: Tools.deepClone(partial.themes) } : {}),
    ...(partial?.zoomRatio !== undefined ? { zoomRatio: partial.zoomRatio } : {}),
    ...(partial?.resources ? { resources: Tools.deepClone(partial.resources) } : {}),
    ...(partial?.custom !== undefined ? { custom: Tools.deepClone(partial.custom) } : {}),
    ...(partial?.background ? { background: Tools.deepClone(partial.background) } : {}),
    ...(partial?.mindMaps ? { mindMaps: Tools.deepClone(partial.mindMaps) } : {}),
    ...(partial?.settings ? { settings: Tools.deepClone(partial.settings) } : {}),
    viewport: partial?.viewport
      ? { ...partial.viewport }
      : { panX: 48, panY: 48, zoom: 0.78 },
    gridStyle: partial?.gridStyle ?? 'dots',
    backgroundColor: partial?.backgroundColor ?? '#F8FAFC',
    snapToGrid: partial?.snapToGrid ?? true,
    elementOrder,
    elements: rawElements,
    frameOrder,
    comments: partial?.comments ? Tools.deepClone(partial.comments) : [],
    ...(partial?.brainstorm ? { brainstorm: Tools.deepClone(partial.brainstorm) } : {}),
    ...(partial?.votingSession ? { votingSession: Tools.deepClone(partial.votingSession) } : {}),
    ...(partial?.permissions ? { permissions: Tools.deepClone(partial.permissions) } : {}),
  };

  return syncBoardSnapshotHierarchy(snapshot);
}

/**
 * Rich showcase board preset featuring:
 * 1. System Architecture Flowchart Frame
 * 2. ER Database Model Frame (with Crow's Foot connectors)
 * 3. Product Mindmap Frame (auto-laid out via `layoutBoardMindmap`)
 * 4. Sprint Retrospective Swimlane & Sticky Voting Frame
 */
export function createSampleArchitectureBoardData(
  partial?: Partial<IBoardUnitData>
): IBoardUnitData {
  const items: IBoardElement[] = [
    // =========================================================================
    // Frame 1: System Architecture Flowchart Frame
    // =========================================================================
    {
      id: 'frame-arch',
      type: 'frame',
      title: '01 · 云原生微服务系统架构图',
      x: 60,
      y: 60,
      width: 780,
      height: 480,
      backgroundColor: '#FFFFFF',
      borderColor: '#93C5FD',
    },
    {
      id: 'arch-client',
      type: 'shape',
      shapeType: 'roundRect',
      text: 'Web / 移动端入口',
      fill: '#EFF6FF',
      stroke: '#2563EB',
      strokeWidth: 2,
      textColor: '#1E3A8A',
      x: 100,
      y: 250,
      width: 145,
      height: 58,
      frameId: 'frame-arch',
    },
    {
      id: 'arch-gateway',
      type: 'shape',
      shapeType: 'hexagon',
      text: 'API 流量网关',
      fill: '#EEF2FF',
      stroke: '#4F46E5',
      strokeWidth: 2,
      textColor: '#312E81',
      x: 300,
      y: 246,
      width: 150,
      height: 66,
      frameId: 'frame-arch',
    },
    {
      id: 'arch-order',
      type: 'shape',
      shapeType: 'rect',
      text: '订单交易服务',
      fill: '#F0FDF4',
      stroke: '#16A34A',
      strokeWidth: 2,
      textColor: '#14532D',
      x: 505,
      y: 145,
      width: 145,
      height: 60,
      frameId: 'frame-arch',
    },
    {
      id: 'arch-pay',
      type: 'shape',
      shapeType: 'rect',
      text: '账务支付中心',
      fill: '#FFF7ED',
      stroke: '#EA580C',
      strokeWidth: 2,
      textColor: '#7C2D12',
      x: 505,
      y: 350,
      width: 145,
      height: 60,
      frameId: 'frame-arch',
    },
    {
      id: 'arch-redis',
      type: 'shape',
      shapeType: 'cylinder',
      text: 'Redis 分布式缓存',
      fill: '#FEF2F2',
      stroke: '#DC2626',
      strokeWidth: 2,
      textColor: '#7F1D1D',
      x: 690,
      y: 138,
      width: 120,
      height: 74,
      frameId: 'frame-arch',
    },
    {
      id: 'arch-mysql',
      type: 'shape',
      shapeType: 'cylinder',
      text: 'MySQL 主从集群',
      fill: '#ECFEFF',
      stroke: '#0891B2',
      strokeWidth: 2,
      textColor: '#164E63',
      x: 690,
      y: 342,
      width: 120,
      height: 74,
      frameId: 'frame-arch',
    },
    {
      id: 'conn-arch-1',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'arch-client', port: 'right' },
      to: { elementId: 'arch-gateway', port: 'left' },
      label: 'HTTPS',
      stroke: '#2563EB',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 245,
      y: 279,
      width: 55,
      height: 2,
      frameId: 'frame-arch',
    },
    {
      id: 'conn-arch-2',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'arch-gateway', port: 'right' },
      to: { elementId: 'arch-order', port: 'left' },
      label: '下单路由',
      stroke: '#16A34A',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 450,
      y: 175,
      width: 55,
      height: 100,
      frameId: 'frame-arch',
    },
    {
      id: 'conn-arch-3',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'arch-gateway', port: 'right' },
      to: { elementId: 'arch-pay', port: 'left' },
      label: '收银台鉴权',
      stroke: '#EA580C',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 450,
      y: 279,
      width: 55,
      height: 100,
      frameId: 'frame-arch',
    },
    {
      id: 'conn-arch-4',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'arch-order', port: 'right' },
      to: { elementId: 'arch-redis', port: 'left' },
      label: '库存预扣',
      stroke: '#DC2626',
      strokeWidth: 2,
      dashed: true,
      endMarker: 'arrow',
      x: 650,
      y: 175,
      width: 40,
      height: 2,
      frameId: 'frame-arch',
    },
    {
      id: 'conn-arch-5',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'arch-pay', port: 'right' },
      to: { elementId: 'arch-mysql', port: 'left' },
      label: 'ACID 落库',
      stroke: '#0891B2',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 650,
      y: 380,
      width: 40,
      height: 2,
      frameId: 'frame-arch',
    },

    // =========================================================================
    // Frame 2: ER Database Model Frame
    // =========================================================================
    {
      id: 'frame-erd',
      type: 'frame',
      title: '02 · 核心电商数据库关系模型 (ER Diagram)',
      x: 900,
      y: 60,
      width: 780,
      height: 480,
      backgroundColor: '#FFFFFF',
      borderColor: '#C4B5FD',
    },
    {
      id: 'erd-customer',
      type: 'entityCard',
      cardKind: 'erd',
      title: 'CUSTOMER',
      headerColor: '#1D4ED8',
      fields: [
        { name: 'id', type: 'bigint', pk: true },
        { name: 'email', type: 'varchar(128)' },
        { name: 'tier_level', type: 'varchar(16)' },
        { name: 'created_at', type: 'timestamp' },
      ],
      x: 945,
      y: 145,
      width: 225,
      height: 165,
      frameId: 'frame-erd',
    },
    {
      id: 'erd-order',
      type: 'entityCard',
      cardKind: 'erd',
      title: 'SALES_ORDER',
      headerColor: '#7C3AED',
      fields: [
        { name: 'id', type: 'bigint', pk: true },
        { name: 'customer_id', type: 'bigint', fk: true },
        { name: 'pay_amount', type: 'decimal(12,2)' },
        { name: 'order_status', type: 'varchar(24)' },
      ],
      x: 1380,
      y: 145,
      width: 235,
      height: 165,
      frameId: 'frame-erd',
    },
    {
      id: 'erd-item',
      type: 'entityCard',
      cardKind: 'erd',
      title: 'ORDER_LINE_ITEM',
      headerColor: '#0F766E',
      fields: [
        { name: 'id', type: 'bigint', pk: true },
        { name: 'order_id', type: 'bigint', fk: true },
        { name: 'sku_code', type: 'varchar(64)' },
        { name: 'quantity', type: 'int' },
      ],
      x: 1380,
      y: 350,
      width: 235,
      height: 165,
      frameId: 'frame-erd',
    },
    {
      id: 'erd-table-sla',
      type: 'table',
      title: '分库分表容量规划',
      headers: ['逻辑表名', '分片键', '预估日增'],
      rows: [
        ['SALES_ORDER', 'customer_id', '200 万行'],
        ['ORDER_LINE_ITEM', 'order_id', '650 万行'],
      ],
      headerFill: '#F5F3FF',
      borderColor: '#CBD5E1',
      x: 945,
      y: 355,
      width: 310,
      height: 135,
      frameId: 'frame-erd',
    },
    {
      id: 'conn-erd-1',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'erd-customer', port: 'right' },
      to: { elementId: 'erd-order', port: 'left' },
      label: '1 : N places',
      stroke: '#6D28D9',
      strokeWidth: 2,
      startMarker: 'crowsFootOne',
      endMarker: 'crowsFootMany',
      x: 1170,
      y: 228,
      width: 210,
      height: 2,
      frameId: 'frame-erd',
    },
    {
      id: 'conn-erd-2',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'erd-order', port: 'bottom' },
      to: { elementId: 'erd-item', port: 'top' },
      label: 'contains',
      stroke: '#0F766E',
      strokeWidth: 2,
      startMarker: 'crowsFootOne',
      endMarker: 'crowsFootMany',
      x: 1497,
      y: 310,
      width: 2,
      height: 40,
      frameId: 'frame-erd',
    },

    // =========================================================================
    // Frame 3: Product Mindmap Frame
    // =========================================================================
    {
      id: 'frame-mindmap',
      type: 'frame',
      title: '03 · 智能协作白板产品演进脑图',
      x: 60,
      y: 600,
      width: 780,
      height: 460,
      backgroundColor: '#FFFFFF',
      borderColor: '#6EE7B7',
    },
    {
      id: 'mm-root',
      type: 'mindmap',
      text: '无限白板引擎 2.0',
      direction: 'both',
      branchColor: '#2563EB',
      fill: '#2563EB',
      textColor: '#FFFFFF',
      x: 268,
      y: 805,
      width: 154,
      height: 50,
      frameId: 'frame-mindmap',
    },
    {
      id: 'mm-mermaid',
      type: 'mindmap',
      text: 'Mermaid 双向互转',
      parentId: 'mm-root',
      direction: 'right',
      branchColor: '#7C3AED',
      fill: '#F5F3FF',
      textColor: '#3B0764',
      x: 590,
      y: 700,
      width: 162,
      height: 42,
      frameId: 'frame-mindmap',
    },
    {
      id: 'mm-mermaid-1',
      type: 'mindmap',
      text: '流程图与时序图',
      parentId: 'mm-mermaid',
      direction: 'right',
      branchColor: '#7C3AED',
      fill: '#FFFFFF',
      textColor: '#1E293B',
      x: 780,
      y: 675,
      width: 136,
      height: 38,
      frameId: 'frame-mindmap',
    },
    {
      id: 'mm-mermaid-2',
      type: 'mindmap',
      text: 'ER 模型与类图',
      parentId: 'mm-mermaid',
      direction: 'right',
      branchColor: '#7C3AED',
      fill: '#FFFFFF',
      textColor: '#1E293B',
      x: 780,
      y: 730,
      width: 136,
      height: 38,
      frameId: 'frame-mindmap',
    },
    {
      id: 'mm-export',
      type: 'mindmap',
      text: '全格式矢量导出',
      parentId: 'mm-root',
      direction: 'left',
      branchColor: '#059669',
      fill: '#ECFDF5',
      textColor: '#064E3B',
      x: 130,
      y: 720,
      width: 152,
      height: 42,
      frameId: 'frame-mindmap',
    },
    {
      id: 'mm-workshop',
      type: 'mindmap',
      text: '画框放映与投票共创',
      parentId: 'mm-root',
      direction: 'right',
      branchColor: '#EA580C',
      fill: '#FFF7ED',
      textColor: '#7C2D12',
      x: 590,
      y: 900,
      width: 168,
      height: 42,
      frameId: 'frame-mindmap',
    },

    // =========================================================================
    // Frame 4: Sprint Retrospective Swimlane & Sticky Voting Frame
    // =========================================================================
    {
      id: 'frame-retro',
      type: 'frame',
      title: '04 · 敏捷迭代回顾泳道与团队投票工作坊',
      x: 900,
      y: 600,
      width: 780,
      height: 460,
      backgroundColor: '#FFFFFF',
      borderColor: '#FDBA74',
    },
    {
      id: 'swimlane-retro',
      type: 'swimlane',
      title: 'Sprint 24 敏捷共创看板',
      orientation: 'vertical',
      lanes: [
        { id: 'lane-good', title: '进展顺利 (Keep)', size: 150, color: '#F0FDF4' },
        { id: 'lane-improve', title: '有待改进 (Improve)', size: 150, color: '#FEFCE8' },
        { id: 'lane-action', title: '行动项 (Action)', size: 150, color: '#EFF6FF' },
      ],
      backgroundColor: '#FFFFFF',
      borderColor: '#CBD5E1',
      headerSize: 38,
      x: 925,
      y: 655,
      width: 450,
      height: 380,
      frameId: 'frame-retro',
    },
    {
      id: 'sticky-1',
      type: 'sticky',
      text: '网关灰度自动化发布零故障完成',
      color: 'green',
      author: '林工',
      authorId: 'user-lin',
      votes: ['u1', 'u2', 'u3'],
      tags: ['DevOps'],
      x: 936,
      y: 740,
      width: 128,
      height: 120,
      frameId: 'frame-retro',
    },
    {
      id: 'sticky-2',
      type: 'sticky',
      text: '大促压测慢 SQL 需提前一周巡检',
      color: 'yellow',
      author: '陈工',
      authorId: 'user-chen',
      votes: ['u1', 'u4'],
      tags: ['DBA'],
      x: 1086,
      y: 740,
      width: 128,
      height: 120,
      frameId: 'frame-retro',
    },
    {
      id: 'sticky-3',
      type: 'sticky',
      text: '接入 Mermaid 代码一键生成架构图文档',
      color: 'blue',
      author: '周工',
      authorId: 'user-zhou',
      votes: ['u1', 'u2', 'u3', 'u4', 'u5'],
      tags: ['P0'],
      x: 1236,
      y: 740,
      width: 128,
      height: 120,
      frameId: 'frame-retro',
    },
    {
      id: 'chart-velocity',
      type: 'chart',
      chartType: 'bar',
      title: '迭代交付速率 (Story Points)',
      categories: ['S21', 'S22', 'S23', 'S24'],
      series: [
        { name: '承诺', values: [34, 38, 40, 44], color: '#93C5FD' },
        { name: '交付', values: [33, 39, 42, 46], color: '#2563EB' },
      ],
      x: 1395,
      y: 665,
      width: 260,
      height: 205,
      frameId: 'frame-retro',
    },
  ];

  // Auto-layout mindmap nodes inside Frame 3 cleanly so nothing overflows or overlaps
  const laidOut = layoutBoardMindmap(items, 'mm-root', { horizontalGap: 36, verticalGap: 16 });

  const elements: Record<string, IBoardElement> = {};
  const elementOrder: string[] = [];
  for (const el of laidOut) {
    elements[el.id] = el;
    elementOrder.push(el.id);
  }

  return createDefaultBoardUnitData({
    name: '系统架构与产研共创白板',
    viewport: { panX: 36, panY: 28, zoom: 0.65 },
    gridStyle: 'dots',
    backgroundColor: '#F8FAFC',
    snapToGrid: true,
    elements,
    elementOrder,
    frameOrder: ['frame-arch', 'frame-erd', 'frame-mindmap', 'frame-retro'],
    comments: [
      {
        id: 'comment-1',
        x: 655,
        y: 125,
        author: '架构师张工',
        text: 'Redis 库存预扣建议补充 Lua 原子脚本幂等校验说明',
        createdAt: 1733011200000,
        elementId: 'arch-redis',
      },
    ],
    ...partial,
  });
}
