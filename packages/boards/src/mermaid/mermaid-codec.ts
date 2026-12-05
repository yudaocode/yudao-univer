import { generateRandomId } from '@univerjs/core';
import { resolveAutoPortPair } from '../engine/connector-router';
import { layoutBoardMindmap } from '../engine/mindmap-layout';
import {
  type BoardConnectorMarker,
  type BoardShapeType,
  type IBoardConnectorElement,
  type IBoardElement,
  type IBoardEntityCardElement,
  type IBoardEntityField,
  type IBoardFrameElement,
  type IBoardMindmapElement,
  type IBoardShapeElement,
  type IBoardStickyElement,
  type IBoardUnitData,
  MINDMAP_BRANCH_PALETTE,
} from '../types/board-data';

export type MermaidDiagramKind =
  | 'flowchart'
  | 'sequenceDiagram'
  | 'classDiagram'
  | 'erDiagram'
  | 'mindmap';

export type FlowchartDirection = 'TD' | 'TB' | 'LR' | 'RL' | 'BT';

export interface IParseMermaidOptions {
  originX?: number;
  originY?: number;
  direction?: FlowchartDirection;
  idPrefix?: string;
}

export interface IExportBoardMermaidOptions {
  diagramType?: 'auto' | MermaidDiagramKind;
  direction?: FlowchartDirection;
  frameId?: string;
}

export interface IMermaidPresetTemplate {
  key: string;
  title: string;
  diagramType: MermaidDiagramKind;
  code: string;
}

export const MERMAID_PRESET_TEMPLATES: IMermaidPresetTemplate[] = [
  {
    key: 'microservice-arch',
    title: '微服务架构图',
    diagramType: 'flowchart',
    code: `flowchart TD
  subgraph 接入层
    Client([客户端 Web / App]) --> Gateway{{API 流量网关}}
  end
  subgraph 核心业务域
    Gateway -->|鉴权通过| OrderSvc[订单服务]
    Gateway -->|账务路由| PaySvc[支付中心]
    OrderSvc --> RiskCheck{风控校验}
    RiskCheck -->|通过| MQ([消息总线 Kafka])
    RiskCheck -.->|拦截告警| AuditLog[风控审计服务]
  end
  subgraph 存储基础设施
    OrderSvc --> Redis[(Redis 缓存)]
    PaySvc ==> MySQL[(MySQL 账务集群)]
  end`,
  },
  {
    key: 'api-sequence',
    title: '接口时序图',
    diagramType: 'sequenceDiagram',
    code: `sequenceDiagram
  actor User as 终端买家
  participant GW as API 网关
  participant Order as 订单中心
  participant Pay as 支付网关
  User->>GW: POST /api/orders 提交订单
  GW->>Order: 校验库存并锁单
  Note right of Order: 分布式锁防重校验 300ms
  Order-->>GW: 返回预下单号
  GW->>Pay: 创建预支付交易单
  Pay-->>User: 唤起收银台签名参数`,
  },
  {
    key: 'order-class',
    title: '订单领域类图',
    diagramType: 'classDiagram',
    code: `classDiagram
  class AggregateRoot {
    <<abstract>>
    +id: string
    +version: number
    +domainEvents()
  }
  class Order {
    +orderNo: string
    -totalAmount: number
    +status: OrderStatus
    +confirmPayment()
    +cancelOrder(reason)
  }
  class OrderRepository {
    <<interface>>
    +findById(id)
    +save(order)
  }
  class OrderDomainService {
    -repo: OrderRepository
    +placeOrder(cmd)
  }
  AggregateRoot <|-- Order : 继承
  OrderDomainService --> OrderRepository : 依赖注入
  OrderDomainService ..> Order : 编排聚合`,
  },
  {
    key: 'ecommerce-erd',
    title: '电商实体关系图',
    diagramType: 'erDiagram',
    code: `erDiagram
  CUSTOMER ||--o{ ORDER : places
  ORDER ||--|{ ORDER_ITEM : contains
  PRODUCT ||--o{ ORDER_ITEM : referenced_by
  CUSTOMER {
    bigint id PK
    string nickname
    string phone
    timestamp registered_at
  }
  ORDER {
    bigint id PK
    bigint customer_id FK
    decimal pay_amount
    string status
  }
  ORDER_ITEM {
    bigint id PK
    bigint order_id FK
    bigint product_id FK
    int quantity
  }
  PRODUCT {
    bigint id PK
    string sku_code
    decimal unit_price
  }`,
  },
  {
    key: 'product-mindmap',
    title: '产品规划脑图',
    diagramType: 'mindmap',
    code: `mindmap
  root((智能白板路线图))
    架构绘图引擎
      Mermaid 双向互转
      智能正交连线
      ER 与 UML 建模卡
    团队共创工作坊
      泳道看板与便签投票
      研讨倒计时器
      画框演示与激光笔
    开放生态导出
      矢量 SVG 与高清 PNG
      多页矢量 PDF
      原生可编辑 PPTX`,
  },
];

function stripFrontmatterAndComments(raw: string): string[] {
  const rawLines = raw.replace(/\r\n/g, '\n').split('\n');
  let idx = 0;
  while (idx < rawLines.length && rawLines[idx].trim() === '') idx += 1;
  if (rawLines[idx]?.trim() === '---') {
    idx += 1;
    while (idx < rawLines.length && rawLines[idx].trim() !== '---') idx += 1;
    if (rawLines[idx]?.trim() === '---') idx += 1;
  }

  const cleaned: string[] = [];
  for (; idx < rawLines.length; idx += 1) {
    const line = rawLines[idx];
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith('%%')) continue;
    // Remove trailing %% inline comments outside quotes
    const commentPos = line.indexOf('%%');
    const effective = commentPos >= 0 ? line.slice(0, commentPos) : line;
    if (effective.trim()) {
      cleaned.push(effective);
    }
  }
  return cleaned;
}

export function detectMermaidDiagramType(mermaidCode: string): MermaidDiagramKind {
  const lines = stripFrontmatterAndComments(mermaidCode);
  const first = (lines[0] ?? '').trim();
  if (/^sequenceDiagram\b/i.test(first)) return 'sequenceDiagram';
  if (/^classDiagram\b/i.test(first)) return 'classDiagram';
  if (/^erDiagram\b/i.test(first)) return 'erDiagram';
  if (/^mindmap\b/i.test(first)) return 'mindmap';
  return 'flowchart';
}

function unquoteLabel(raw: string): string {
  let s = raw.trim();
  if ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) {
    s = s.slice(1, -1);
  }
  return s.replace(/<br\s*\/?>/gi, '\n').replace(/\\n/g, '\n').trim();
}

// ============================================================================
// 1. FLOWCHART PARSER & LAYERED SUGIYAMA / SUBGRAPH LAYOUT
// ============================================================================

interface IFlowNodeSpec {
  key: string;
  elementId: string;
  label: string;
  shapeType: BoardShapeType;
  subgraphKey?: string;
  explicitLabel: boolean;
}

interface IFlowEdgeSpec {
  fromKey: string;
  toKey: string;
  label?: string;
  dashed: boolean;
  thick: boolean;
  startMarker: BoardConnectorMarker;
  endMarker: BoardConnectorMarker;
}

interface IFlowSubgraphSpec {
  key: string;
  elementId: string;
  title: string;
  parentKey?: string;
  nodeKeys: string[];
}

const FLOW_PALETTE: Record<BoardShapeType, { fill: string; stroke: string; text: string }> = {
  rect: { fill: '#EFF6FF', stroke: '#2563EB', text: '#1E3A8A' },
  roundRect: { fill: '#F0FDF4', stroke: '#16A34A', text: '#14532D' },
  ellipse: { fill: '#FAF5FF', stroke: '#9333EA', text: '#581C87' },
  diamond: { fill: '#FFFBEB', stroke: '#D97706', text: '#78350F' },
  parallelogram: { fill: '#ECFEFF', stroke: '#0891B2', text: '#164E63' },
  cylinder: { fill: '#FEF2F2', stroke: '#DC2626', text: '#7F1D1D' },
  hexagon: { fill: '#EEF2FF', stroke: '#4F46E5', text: '#312E81' },
  cloud: { fill: '#F0F9FF', stroke: '#0284C7', text: '#0C4A6E' },
  document: { fill: '#FFF7ED', stroke: '#EA580C', text: '#7C2D12' },
  actor: { fill: '#FDF2F8', stroke: '#DB2777', text: '#831843' },
  callout: { fill: '#FEFCE8', stroke: '#CA8A04', text: '#713F12' },
};

function parseFlowNodeToken(rawToken: string): {
  key: string;
  label?: string;
  shapeType?: BoardShapeType;
} | null {
  const token = rawToken.trim();
  if (!token) return null;

  // Match identifier followed by shape brackets
  const match = token.match(/^([A-Za-z0-9_\u4e00-\u9fa5.-]+)\s*([\s\S]*)$/);
  if (!match) return null;
  const key = match[1].trim();
  const rest = match[2].trim();
  if (!rest) {
    return { key };
  }

  if (rest.startsWith('{{') && rest.endsWith('}}')) {
    return { key, label: unquoteLabel(rest.slice(2, -2)), shapeType: 'hexagon' };
  }
  if (rest.startsWith('([') && rest.endsWith('])')) {
    return { key, label: unquoteLabel(rest.slice(2, -2)), shapeType: 'roundRect' };
  }
  if (rest.startsWith('[(') && rest.endsWith(')]')) {
    return { key, label: unquoteLabel(rest.slice(2, -2)), shapeType: 'cylinder' };
  }
  if (rest.startsWith('((') && rest.endsWith('))')) {
    return { key, label: unquoteLabel(rest.slice(2, -2)), shapeType: 'ellipse' };
  }
  if (rest.startsWith('[/') && rest.endsWith('/]')) {
    return { key, label: unquoteLabel(rest.slice(2, -2)), shapeType: 'parallelogram' };
  }
  if (rest.startsWith('[\\') && rest.endsWith('\\]')) {
    return { key, label: unquoteLabel(rest.slice(2, -2)), shapeType: 'parallelogram' };
  }
  if (rest.startsWith('>') && rest.endsWith(']')) {
    return { key, label: unquoteLabel(rest.slice(1, -1)), shapeType: 'callout' };
  }
  if (rest.startsWith('{') && rest.endsWith('}')) {
    return { key, label: unquoteLabel(rest.slice(1, -1)), shapeType: 'diamond' };
  }
  if (rest.startsWith('(') && rest.endsWith(')')) {
    return { key, label: unquoteLabel(rest.slice(1, -1)), shapeType: 'roundRect' };
  }
  if (rest.startsWith('[') && rest.endsWith(']')) {
    return { key, label: unquoteLabel(rest.slice(1, -1)), shapeType: 'rect' };
  }
  return { key };
}

interface IParsedEdgeOperator {
  index: number;
  length: number;
  label?: string;
  dashed: boolean;
  thick: boolean;
  startMarker: BoardConnectorMarker;
  endMarker: BoardConnectorMarker;
}

function findNextFlowEdge(stmt: string, startIndex: number): IParsedEdgeOperator | null {
  let depthSquare = 0;
  let depthRound = 0;
  let depthCurly = 0;
  let inQuote: '"' | "'" | null = null;

  for (let i = startIndex; i < stmt.length; i += 1) {
    const ch = stmt[i];
    if (inQuote) {
      if (ch === inQuote && stmt[i - 1] !== '\\') inQuote = null;
      continue;
    }
    if (ch === '"' || ch === "'") {
      inQuote = ch;
      continue;
    }
    if (ch === '[') {
      depthSquare += 1;
      continue;
    }
    if (ch === ']') {
      depthSquare = Math.max(0, depthSquare - 1);
      continue;
    }
    if (ch === '(') {
      depthRound += 1;
      continue;
    }
    if (ch === ')') {
      depthRound = Math.max(0, depthRound - 1);
      continue;
    }
    if (ch === '{') {
      depthCurly += 1;
      continue;
    }
    if (ch === '}') {
      depthCurly = Math.max(0, depthCurly - 1);
      continue;
    }

    if (depthSquare > 0 || depthRound > 0 || depthCurly > 0) continue;

    const tail = stmt.slice(i);

    // 1. Inline label patterns: `-- label -->`, `-. label .->`, `== label ==>`
    const inlineSolidArrow = tail.match(/^--\s+([^-\n]+?)\s*-->/);
    if (inlineSolidArrow) {
      return {
        index: i,
        length: inlineSolidArrow[0].length,
        label: unquoteLabel(inlineSolidArrow[1]),
        dashed: false,
        thick: false,
        startMarker: 'none',
        endMarker: 'arrow',
      };
    }
    const inlineSolidLine = tail.match(/^--\s+([^-\n]+?)\s*---/);
    if (inlineSolidLine) {
      return {
        index: i,
        length: inlineSolidLine[0].length,
        label: unquoteLabel(inlineSolidLine[1]),
        dashed: false,
        thick: false,
        startMarker: 'none',
        endMarker: 'none',
      };
    }
    const inlineDashed = tail.match(/^-\.\s*([^.\n]+?)\s*\.->/);
    if (inlineDashed) {
      return {
        index: i,
        length: inlineDashed[0].length,
        label: unquoteLabel(inlineDashed[1]),
        dashed: true,
        thick: false,
        startMarker: 'none',
        endMarker: 'arrow',
      };
    }
    const inlineThick = tail.match(/^==\s+([^=\n]+?)\s*==>/);
    if (inlineThick) {
      return {
        index: i,
        length: inlineThick[0].length,
        label: unquoteLabel(inlineThick[1]),
        dashed: false,
        thick: true,
        startMarker: 'none',
        endMarker: 'arrow',
      };
    }

    // 2. Standard & pipe-labeled arrows: `<-->`, `-.->|lbl|`, `-->|lbl|`, `==>|lbl|`, `---|lbl|`
    const stdMatch = tail.match(
      /^(<-->|<-.->|<==>|-\.->|-\.-|==>|-->|---)(?:\s*\|([^|]*)\|)?/
    );
    if (stdMatch) {
      const op = stdMatch[1];
      const lbl = stdMatch[2] !== undefined ? unquoteLabel(stdMatch[2]) : undefined;
      return {
        index: i,
        length: stdMatch[0].length,
        ...(lbl ? { label: lbl } : {}),
        dashed: op.includes('.'),
        thick: op.includes('='),
        startMarker: op.startsWith('<') ? 'arrow' : 'none',
        endMarker: op.endsWith('>') ? 'arrow' : 'none',
      };
    }
  }
  return null;
}

function parseFlowchartDiagram(
  lines: string[],
  options?: IParseMermaidOptions
): IBoardElement[] {
  const prefix = options?.idPrefix || `mmf-${generateRandomId(4)}`;
  const originX = options?.originX ?? 80;
  const originY = options?.originY ?? 80;
  let direction: FlowchartDirection = options?.direction ?? 'TD';

  let startLine = 0;
  const firstLine = (lines[0] ?? '').trim();
  const headerMatch = firstLine.match(/^(?:flowchart|graph)(?:\s+(TD|TB|LR|RL|BT))?\b/i);
  if (headerMatch) {
    if (headerMatch[1] && !options?.direction) {
      direction = headerMatch[1].toUpperCase() as FlowchartDirection;
    }
    startLine = 1;
  }

  const nodes = new Map<string, IFlowNodeSpec>();
  const edges: IFlowEdgeSpec[] = [];
  const subgraphs = new Map<string, IFlowSubgraphSpec>();
  const subgraphOrder: string[] = [];
  const subgraphStack: string[] = [];

  const ensureNode = (
    key: string,
    label?: string,
    shapeType?: BoardShapeType
  ): IFlowNodeSpec => {
    const activeSg = subgraphStack[subgraphStack.length - 1];
    let existing = nodes.get(key);
    if (!existing) {
      existing = {
        key,
        elementId: `${prefix}-node-${nodes.size + 1}`,
        label: label ?? key,
        shapeType: shapeType ?? 'rect',
        subgraphKey: activeSg,
        explicitLabel: label !== undefined,
      };
      nodes.set(key, existing);
    } else {
      if (label !== undefined) {
        existing.label = label;
        existing.explicitLabel = true;
      }
      if (shapeType !== undefined) {
        existing.shapeType = shapeType;
      }
      if (!existing.subgraphKey && activeSg) {
        existing.subgraphKey = activeSg;
      }
    }
    if (activeSg) {
      const sg = subgraphs.get(activeSg);
      if (sg && !sg.nodeKeys.includes(key)) {
        sg.nodeKeys.push(key);
      }
    }
    return existing;
  };

  for (let l = startLine; l < lines.length; l += 1) {
    const rawLine = lines[l].trim();
    if (!rawLine) continue;

    // Handle `subgraph` and `end`
    const sgMatch = rawLine.match(/^subgraph\s+([\s\S]+)$/i);
    if (sgMatch) {
      const sgRest = sgMatch[1].trim();
      let sgKey = `sg_${subgraphs.size + 1}`;
      let sgTitle = sgRest;
      const bracketTitle = sgRest.match(/^([A-Za-z0-9_-]+)\s*\[([\s\S]+)\]$/);
      if (bracketTitle) {
        sgKey = bracketTitle[1];
        sgTitle = unquoteLabel(bracketTitle[2]);
      } else {
        sgTitle = unquoteLabel(sgRest);
        if (/^[A-Za-z0-9_-]+$/.test(sgTitle) && !subgraphs.has(sgTitle)) {
          sgKey = sgTitle;
        }
      }
      const parentKey = subgraphStack[subgraphStack.length - 1];
      if (!subgraphs.has(sgKey)) {
        subgraphs.set(sgKey, {
          key: sgKey,
          elementId: `${prefix}-frame-${subgraphs.size + 1}`,
          title: sgTitle,
          parentKey,
          nodeKeys: [],
        });
        subgraphOrder.push(sgKey);
      }
      subgraphStack.push(sgKey);
      continue;
    }

    if (/^end$/i.test(rawLine)) {
      subgraphStack.pop();
      continue;
    }

    if (/^(?:style|classDef|class|click|linkStyle|direction)\b/i.test(rawLine)) {
      const dirOverride = rawLine.match(/^direction\s+(TD|TB|LR|RL|BT)$/i);
      if (dirOverride && !options?.direction) {
        direction = dirOverride[1].toUpperCase() as FlowchartDirection;
      }
      continue;
    }

    const statements = rawLine
      .split(';')
      .map((s) => s.trim())
      .filter(Boolean);

    for (const stmt of statements) {
      const chainSegments: string[] = [];
      const chainOps: IParsedEdgeOperator[] = [];
      let cursor = 0;
      while (cursor < stmt.length) {
        const op = findNextFlowEdge(stmt, cursor);
        if (!op) {
          chainSegments.push(stmt.slice(cursor).trim());
          break;
        }
        chainSegments.push(stmt.slice(cursor, op.index).trim());
        chainOps.push(op);
        cursor = op.index + op.length;
      }

      if (chainOps.length === 0) {
        const parsed = parseFlowNodeToken(chainSegments[0] ?? '');
        if (parsed && !subgraphs.has(parsed.key)) {
          ensureNode(parsed.key, parsed.label, parsed.shapeType);
        }
        continue;
      }

      const groupNodeKeys: string[][] = chainSegments.map((seg) => {
        const parts = seg
          .split('&')
          .map((s) => s.trim())
          .filter(Boolean);
        const keys: string[] = [];
        for (const p of parts) {
          const parsed = parseFlowNodeToken(p);
          if (parsed) {
            ensureNode(parsed.key, parsed.label, parsed.shapeType);
            keys.push(parsed.key);
          }
        }
        return keys;
      });

      for (let i = 0; i < chainOps.length; i += 1) {
        const leftKeys = groupNodeKeys[i] ?? [];
        const rightKeys = groupNodeKeys[i + 1] ?? [];
        const op = chainOps[i];
        for (const fk of leftKeys) {
          for (const tk of rightKeys) {
            edges.push({
              fromKey: fk,
              toKey: tk,
              label: op.label,
              dashed: op.dashed,
              thick: op.thick,
              startMarker: op.startMarker,
              endMarker: op.endMarker,
            });
          }
        }
      }
    }
  }

  // Topological layered Sugiyama rank assignment (cycle-safe)
  const nodeList = Array.from(nodes.values());
  const adj = new Map<string, string[]>();
  const inDegree = new Map<string, number>();
  for (const n of nodeList) {
    adj.set(n.key, []);
    inDegree.set(n.key, 0);
  }
  for (const e of edges) {
    if (e.fromKey === e.toKey) continue;
    if (adj.has(e.fromKey) && adj.has(e.toKey)) {
      adj.get(e.fromKey)!.push(e.toKey);
      inDegree.set(e.toKey, (inDegree.get(e.toKey) ?? 0) + 1);
    }
  }

  const rank = new Map<string, number>();
  const queue: string[] = [];
  for (const n of nodeList) {
    if ((inDegree.get(n.key) ?? 0) === 0) {
      rank.set(n.key, 0);
      queue.push(n.key);
    }
  }
  if (queue.length === 0 && nodeList.length > 0) {
    rank.set(nodeList[0].key, 0);
    queue.push(nodeList[0].key);
  }

  const processed = new Set<string>();
  while (queue.length > 0) {
    const u = queue.shift()!;
    processed.add(u);
    const r = rank.get(u) ?? 0;
    for (const v of adj.get(u) ?? []) {
      if (!processed.has(v)) {
        rank.set(v, Math.max(rank.get(v) ?? 0, r + 1));
        const nextDeg = (inDegree.get(v) ?? 1) - 1;
        inDegree.set(v, nextDeg);
        if (nextDeg <= 0) {
          queue.push(v);
        }
      }
    }
  }

  // Assign any remaining cycle participants
  for (const n of nodeList) {
    if (!rank.has(n.key)) {
      let maxPredRank = -1;
      for (const e of edges) {
        if (e.toKey === n.key && rank.has(e.fromKey)) {
          maxPredRank = Math.max(maxPredRank, rank.get(e.fromKey)!);
        }
      }
      rank.set(n.key, maxPredRank + 1);
    }
  }

  const isHorizontal = direction === 'LR' || direction === 'RL';
  const maxRank = Math.max(0, ...Array.from(rank.values()));

  const layers: IFlowNodeSpec[][] = Array.from({ length: maxRank + 1 }, () => []);
  for (const n of nodeList) {
    layers[rank.get(n.key) ?? 0].push(n);
  }

  // Sort within each layer by subgraph index first (keeps subgraph frames clean!) then barycenter
  const sgRankIndex = new Map<string, number>();
  subgraphOrder.forEach((sgk, idx) => sgRankIndex.set(sgk, idx));

  const orderIndex = new Map<string, number>();
  layers.forEach((layer, layerIdx) => {
    layer.sort((a, b) => {
      const sga = a.subgraphKey ? (sgRankIndex.get(a.subgraphKey) ?? 999) : 999;
      const sgb = b.subgraphKey ? (sgRankIndex.get(b.subgraphKey) ?? 999) : 999;
      if (sga !== sgb) return sga - sgb;
      if (layerIdx === 0) return 0;
      const predsA = edges
        .filter((e) => e.toKey === a.key && orderIndex.has(e.fromKey))
        .map((e) => orderIndex.get(e.fromKey)!);
      const predsB = edges
        .filter((e) => e.toKey === b.key && orderIndex.has(e.fromKey))
        .map((e) => orderIndex.get(e.fromKey)!);
      const baryA = predsA.length ? predsA.reduce((x, y) => x + y, 0) / predsA.length : 0;
      const baryB = predsB.length ? predsB.reduce((x, y) => x + y, 0) / predsB.length : 0;
      return baryA - baryB;
    });
    layer.forEach((n, idx) => orderIndex.set(n.key, idx));
  });

  const NODE_W = 160;
  const NODE_H = 64;
  const LAYER_GAP = isHorizontal ? 240 : 148;
  const SIBLING_GAP = isHorizontal ? 124 : 216;
  const SUBGRAPH_EXTRA_GAP = 56;

  const shapeElements: IBoardShapeElement[] = [];
  const shapeByKey = new Map<string, IBoardShapeElement>();

  // If subgraphs exist and are sequential across layers, add extra spacing when crossing subgraph boundary
  let cumulativePrimaryOffset = 0;
  let prevLayerPrimarySg: string | undefined;

  for (let l = 0; l <= maxRank; l += 1) {
    const effectiveLayerIdx =
      direction === 'BT' || direction === 'RL' ? maxRank - l : l;
    const layer = layers[effectiveLayerIdx];
    if (!layer || layer.length === 0) continue;

    const layerPrimarySg = layer[0]?.subgraphKey;
    if (l > 0 && layerPrimarySg !== prevLayerPrimarySg && (layerPrimarySg || prevLayerPrimarySg)) {
      cumulativePrimaryOffset += SUBGRAPH_EXTRA_GAP;
    }
    prevLayerPrimarySg = layerPrimarySg;

    let crossCursor = 0;
    const crossPositions: number[] = [];
    for (let i = 0; i < layer.length; i += 1) {
      if (i > 0) {
        crossCursor += SIBLING_GAP;
        if (layer[i].subgraphKey !== layer[i - 1].subgraphKey) {
          crossCursor += SUBGRAPH_EXTRA_GAP;
        }
      }
      crossPositions.push(crossCursor);
    }
    const maxCross = crossPositions[crossPositions.length - 1] ?? 0;

    layer.forEach((spec, idx) => {
      const primaryPos = l * LAYER_GAP + cumulativePrimaryOffset;
      const centeredCross = crossPositions[idx] - maxCross / 2 + Math.max(180, maxCross / 2);

      const x = isHorizontal ? originX + primaryPos : originX + centeredCross;
      const y = isHorizontal ? originY + centeredCross : originY + primaryPos;
      const palette = FLOW_PALETTE[spec.shapeType] ?? FLOW_PALETTE.rect;
      const width =
        spec.shapeType === 'diamond'
          ? 168
          : spec.shapeType === 'cylinder'
            ? 144
            : NODE_W;
      const height =
        spec.shapeType === 'diamond'
          ? 76
          : spec.shapeType === 'cylinder'
            ? 74
            : NODE_H;

      const shapeEl: IBoardShapeElement = {
        id: spec.elementId,
        type: 'shape',
        shapeType: spec.shapeType,
        text: spec.label,
        fill: palette.fill,
        stroke: palette.stroke,
        strokeWidth: 2,
        textColor: palette.text,
        x: Math.round(x),
        y: Math.round(y),
        width,
        height,
        ...(spec.subgraphKey ? { frameId: subgraphs.get(spec.subgraphKey)?.elementId } : {}),
        metadata: { mermaidId: spec.key, diagramType: 'flowchart' },
      };
      shapeElements.push(shapeEl);
      shapeByKey.set(spec.key, shapeEl);
    });
  }

  // Create enclosing Frame elements for each subgraph (innermost to outermost if nested)
  const frameElements: IBoardFrameElement[] = [];
  const collectSubgraphShapes = (sgKey: string): IBoardShapeElement[] => {
    const sg = subgraphs.get(sgKey);
    if (!sg) return [];
    const direct = sg.nodeKeys
      .map((nk) => shapeByKey.get(nk))
      .filter((el): el is IBoardShapeElement => Boolean(el));
    const childSgs = Array.from(subgraphs.values()).filter((c) => c.parentKey === sgKey);
    for (const c of childSgs) {
      direct.push(...collectSubgraphShapes(c.key));
    }
    return direct;
  };

  const FRAME_BORDERS = ['#93C5FD', '#C4B5FD', '#6EE7B7', '#FDBA74', '#F9A8D4'];
  subgraphOrder.forEach((sgKey, idx) => {
    const sg = subgraphs.get(sgKey)!;
    const memberShapes = collectSubgraphShapes(sgKey);
    if (memberShapes.length === 0) return;

    let minX = Infinity;
    let minY = Infinity;
    let maxX = -Infinity;
    let maxY = -Infinity;
    for (const s of memberShapes) {
      minX = Math.min(minX, s.x);
      minY = Math.min(minY, s.y);
      maxX = Math.max(maxX, s.x + s.width);
      maxY = Math.max(maxY, s.y + s.height);
    }

    const padX = 28;
    const padTop = 44;
    const padBottom = 24;
    frameElements.push({
      id: sg.elementId,
      type: 'frame',
      title: sg.title,
      x: Math.round(minX - padX),
      y: Math.round(minY - padTop),
      width: Math.round(maxX - minX + padX * 2),
      height: Math.round(maxY - minY + padTop + padBottom),
      backgroundColor: 'rgba(248, 250, 252, 0.72)',
      borderColor: FRAME_BORDERS[idx % FRAME_BORDERS.length],
      metadata: { mermaidSubgraphId: sg.key, diagramType: 'flowchart' },
    });
  });

  // Ensure positive coordinates if padding pushed frames slightly above origin
  let shiftX = 0;
  let shiftY = 0;
  for (const f of frameElements) {
    if (f.x < 24) shiftX = Math.max(shiftX, 24 - f.x);
    if (f.y < 24) shiftY = Math.max(shiftY, 24 - f.y);
  }
  if (shiftX > 0 || shiftY > 0) {
    for (const f of frameElements) {
      f.x += shiftX;
      f.y += shiftY;
    }
    for (const s of shapeElements) {
      s.x += shiftX;
      s.y += shiftY;
    }
  }

  // Create smart orthogonal connectors
  const connectorElements: IBoardConnectorElement[] = edges
    .map((e, idx): IBoardConnectorElement | null => {
      const fromEl = shapeByKey.get(e.fromKey);
      const toEl = shapeByKey.get(e.toKey);
      if (!fromEl || !toEl) return null;
      const { fromPort, toPort } = resolveAutoPortPair(
        fromEl,
        toEl,
        { x: fromEl.x, y: fromEl.y },
        { x: toEl.x, y: toEl.y }
      );
      const sameFrame =
        fromEl.frameId && fromEl.frameId === toEl.frameId ? fromEl.frameId : undefined;
      return {
        id: `${prefix}-conn-${idx + 1}`,
        type: 'connector',
        routeType: 'orthogonal',
        from: { elementId: fromEl.id, port: fromPort },
        to: { elementId: toEl.id, port: toPort },
        ...(e.label ? { label: e.label } : {}),
        stroke: e.dashed ? '#64748B' : e.thick ? '#1D4ED8' : '#475569',
        strokeWidth: e.thick ? 3 : 2,
        dashed: e.dashed,
        startMarker: e.startMarker,
        endMarker: e.endMarker,
        x: Math.min(fromEl.x, toEl.x),
        y: Math.min(fromEl.y, toEl.y),
        width: Math.max(20, Math.abs(toEl.x - fromEl.x)),
        height: Math.max(20, Math.abs(toEl.y - fromEl.y)),
        ...(sameFrame ? { frameId: sameFrame } : {}),
        metadata: { diagramType: 'flowchart' },
      };
    })
    .filter((c): c is IBoardConnectorElement => c !== null);

  return [...frameElements, ...shapeElements, ...connectorElements];
}

// ============================================================================
// 2. SEQUENCE DIAGRAM PARSER & STEP-ORDERED VERTICAL LAYOUT
// ============================================================================

interface ISequenceParticipant {
  alias: string;
  label: string;
  kind: 'participant' | 'actor';
  headerId: string;
  centerX: number;
}

function parseSequenceDiagram(
  lines: string[],
  options?: IParseMermaidOptions
): IBoardElement[] {
  const prefix = options?.idPrefix || `mms-${generateRandomId(4)}`;
  const originX = options?.originX ?? 80;
  const originY = options?.originY ?? 80;

  const participants = new Map<string, ISequenceParticipant>();
  const participantOrder: string[] = [];

  const ensureParticipant = (
    alias: string,
    label?: string,
    kind: 'participant' | 'actor' = 'participant'
  ): ISequenceParticipant => {
    const cleanAlias = alias.trim();
    let existing = participants.get(cleanAlias);
    if (!existing) {
      existing = {
        alias: cleanAlias,
        label: label ? unquoteLabel(label) : cleanAlias,
        kind,
        headerId: `${prefix}-part-${participants.size + 1}`,
        centerX: 0,
      };
      participants.set(cleanAlias, existing);
      participantOrder.push(cleanAlias);
    } else if (label) {
      existing.label = unquoteLabel(label);
      existing.kind = kind;
    }
    return existing;
  };

  type SeqEvent =
    | {
        type: 'message';
        from: string;
        to: string;
        arrow: string;
        text: string;
      }
    | {
        type: 'note';
        placement: 'left' | 'right' | 'over';
        targets: string[];
        text: string;
      };

  const events: SeqEvent[] = [];

  for (let i = 1; i < lines.length; i += 1) {
    const line = lines[i].trim();
    if (!line || /^(?:autonumber|activate|deactivate|loop|alt|else|opt|par|rect|end)\b/i.test(line)) {
      continue;
    }

    const partMatch = line.match(/^(participant|actor)\s+([^\s]+)(?:\s+as\s+([\s\S]+))?$/i);
    if (partMatch) {
      const kind = partMatch[1].toLowerCase() === 'actor' ? 'actor' : 'participant';
      ensureParticipant(partMatch[2], partMatch[3], kind);
      continue;
    }

    const noteMatch = line.match(/^Note\s+(left of|right of|over)\s+([^:]+):\s*([\s\S]+)$/i);
    if (noteMatch) {
      const rawPlace = noteMatch[1].toLowerCase();
      const placement: 'left' | 'right' | 'over' =
        rawPlace === 'left of' ? 'left' : rawPlace === 'right of' ? 'right' : 'over';
      const targets = noteMatch[2]
        .split(',')
        .map((t) => t.trim())
        .filter(Boolean);
      for (const t of targets) ensureParticipant(t);
      events.push({
        type: 'note',
        placement,
        targets,
        text: unquoteLabel(noteMatch[3]),
      });
      continue;
    }

    const msgMatch = line.match(
      /^([A-Za-z0-9_\u4e00-\u9fa5.-]+?)\s*(-->>|->>|-->|->|--x|-x|--\)|-\))[+-]?\s*([A-Za-z0-9_\u4e00-\u9fa5.-]+?)\s*:\s*([\s\S]*)$/
    );
    if (msgMatch) {
      const from = msgMatch[1];
      const arrow = msgMatch[2];
      const to = msgMatch[3];
      const text = unquoteLabel(msgMatch[4]);
      ensureParticipant(from);
      ensureParticipant(to);
      events.push({ type: 'message', from, to, arrow, text });
    }
  }

  const COL_PITCH = 220;
  const HEADER_W = 144;
  const HEADER_H = 58;

  const headerShapes: IBoardShapeElement[] = [];
  participantOrder.forEach((alias, idx) => {
    const p = participants.get(alias)!;
    const x = originX + idx * COL_PITCH;
    p.centerX = x + HEADER_W / 2;
    headerShapes.push({
      id: p.headerId,
      type: 'shape',
      shapeType: p.kind === 'actor' ? 'actor' : 'roundRect',
      text: p.label,
      fill: p.kind === 'actor' ? '#FDF2F8' : '#EFF6FF',
      stroke: p.kind === 'actor' ? '#DB2777' : '#2563EB',
      strokeWidth: 2,
      textColor: p.kind === 'actor' ? '#831843' : '#1E3A8A',
      x,
      y: originY,
      width: HEADER_W,
      height: HEADER_H,
      metadata: {
        diagramType: 'sequenceDiagram',
        mermaidRole: p.kind,
        alias: p.alias,
      },
    });
  });

  const stepStartY = originY + HEADER_H + 52;
  const STEP_GAP = 68;
  const totalLifelineBottomY = stepStartY + Math.max(1, events.length) * STEP_GAP + 36;

  // Lifelines behind messages
  const lifelines: IBoardConnectorElement[] = participantOrder.map((alias, idx) => {
    const p = participants.get(alias)!;
    const topY = originY + HEADER_H;
    return {
      id: `${prefix}-lifeline-${idx + 1}`,
      type: 'connector',
      routeType: 'straight',
      from: { x: p.centerX, y: topY },
      to: { x: p.centerX, y: totalLifelineBottomY },
      stroke: '#94A3B8',
      strokeWidth: 1.5,
      dashed: true,
      startMarker: 'none',
      endMarker: 'none',
      x: p.centerX - 1,
      y: topY,
      width: 2,
      height: totalLifelineBottomY - topY,
      locked: true,
      metadata: {
        diagramType: 'sequenceDiagram',
        mermaidRole: 'lifeline',
        alias: p.alias,
      },
    };
  });

  const stepElements: IBoardElement[] = [];
  let msgCounter = 0;
  let noteCounter = 0;

  events.forEach((ev, stepIdx) => {
    const stepY = stepStartY + stepIdx * STEP_GAP;
    if (ev.type === 'message') {
      msgCounter += 1;
      const pFrom = participants.get(ev.from)!;
      const pTo = participants.get(ev.to)!;
      const isSelf = pFrom.alias === pTo.alias;
      const isDashed = ev.arrow.startsWith('--');

      stepElements.push({
        id: `${prefix}-msg-${msgCounter}`,
        type: 'connector',
        routeType: isSelf ? 'orthogonal' : 'straight',
        from: { x: pFrom.centerX, y: stepY },
        to: { x: pTo.centerX, y: isSelf ? stepY + 26 : stepY },
        ...(isSelf
          ? {
              waypoints: [
                { x: pFrom.centerX + 54, y: stepY },
                { x: pFrom.centerX + 54, y: stepY + 26 },
              ],
            }
          : {}),
        label: ev.text,
        stroke: isDashed ? '#64748B' : '#1E293B',
        strokeWidth: 2,
        dashed: isDashed,
        startMarker: 'none',
        endMarker: 'arrow',
        x: Math.min(pFrom.centerX, pTo.centerX),
        y: stepY,
        width: Math.max(40, Math.abs(pTo.centerX - pFrom.centerX)),
        height: isSelf ? 26 : 4,
        metadata: {
          diagramType: 'sequenceDiagram',
          mermaidRole: 'message',
          stepIndex: stepIdx,
          fromAlias: pFrom.alias,
          toAlias: pTo.alias,
          arrow: ev.arrow,
        },
      });
    } else {
      noteCounter += 1;
      const firstTarget = participants.get(ev.targets[0]);
      const lastTarget = participants.get(ev.targets[ev.targets.length - 1]);
      const baseCx = firstTarget?.centerX ?? originX + 80;
      const endCx = lastTarget?.centerX ?? baseCx;
      const noteW = ev.targets.length > 1 ? Math.max(180, Math.abs(endCx - baseCx) + 120) : 168;
      let noteX = (baseCx + endCx) / 2 - noteW / 2;
      if (ev.placement === 'left') noteX = baseCx - noteW - 18;
      if (ev.placement === 'right') noteX = baseCx + 18;

      const sticky: IBoardStickyElement = {
        id: `${prefix}-note-${noteCounter}`,
        type: 'sticky',
        text: ev.text,
        color: 'yellow',
        author: 'Sequence Note',
        votes: [],
        x: Math.round(Math.max(16, noteX)),
        y: Math.round(stepY - 22),
        width: Math.round(noteW),
        height: 56,
        metadata: {
          diagramType: 'sequenceDiagram',
          mermaidRole: 'note',
          stepIndex: stepIdx,
          placement: ev.placement,
          targets: ev.targets,
        },
      };
      stepElements.push(sticky);
    }
  });

  return [...lifelines, ...headerShapes, ...stepElements];
}

// ============================================================================
// 3. CLASS DIAGRAM PARSER & LAYERED GRID LAYOUT
// ============================================================================

interface IClassSpec {
  name: string;
  elementId: string;
  stereotype?: string;
  fields: IBoardEntityField[];
  methods: string[];
}

interface IClassRelSpec {
  left: string;
  right: string;
  op: string;
  label?: string;
}

function parseUmlMemberLine(
  memberLine: string,
  spec: IClassSpec
): void {
  const trimmed = memberLine.trim();
  if (!trimmed) return;
  const stereo = trimmed.match(/^<<\s*([^>]+)\s*>>$/);
  if (stereo) {
    spec.stereotype = stereo[1].trim();
    return;
  }

  if (trimmed.includes('(') && trimmed.includes(')')) {
    spec.methods.push(trimmed);
    return;
  }

  let vis: '+' | '-' | '#' | undefined;
  let body = trimmed;
  if (body.startsWith('+') || body.startsWith('-') || body.startsWith('#')) {
    vis = body[0] as '+' | '-' | '#';
    body = body.slice(1).trim();
  } else if (body.startsWith('~')) {
    body = body.slice(1).trim();
  }

  if (body.includes(':')) {
    const [rawName, ...restType] = body.split(':');
    spec.fields.push({
      name: rawName.trim(),
      type: restType.join(':').trim() || 'any',
      ...(vis ? { visibility: vis } : {}),
    });
  } else {
    const parts = body.split(/\s+/);
    if (parts.length >= 2) {
      spec.fields.push({
        type: parts[0],
        name: parts.slice(1).join(' '),
        ...(vis ? { visibility: vis } : {}),
      });
    } else {
      spec.fields.push({
        name: body,
        type: 'string',
        ...(vis ? { visibility: vis } : {}),
      });
    }
  }
}

function mapUmlOperatorToMarkers(op: string): {
  startMarker: BoardConnectorMarker;
  endMarker: BoardConnectorMarker;
  dashed: boolean;
} {
  switch (op) {
    case '<|--':
      return { startMarker: 'triangle', endMarker: 'none', dashed: false };
    case '--|>':
      return { startMarker: 'none', endMarker: 'triangle', dashed: false };
    case '<|..':
      return { startMarker: 'triangle', endMarker: 'none', dashed: true };
    case '..|>':
      return { startMarker: 'none', endMarker: 'triangle', dashed: true };
    case '*--':
      return { startMarker: 'filledDiamond', endMarker: 'none', dashed: false };
    case '--*':
      return { startMarker: 'none', endMarker: 'filledDiamond', dashed: false };
    case 'o--':
      return { startMarker: 'diamond', endMarker: 'none', dashed: false };
    case '--o':
      return { startMarker: 'none', endMarker: 'diamond', dashed: false };
    case '<--':
      return { startMarker: 'arrow', endMarker: 'none', dashed: false };
    case '-->':
      return { startMarker: 'none', endMarker: 'arrow', dashed: false };
    case '<..':
      return { startMarker: 'arrow', endMarker: 'none', dashed: true };
    case '..>':
      return { startMarker: 'none', endMarker: 'arrow', dashed: true };
    case '..':
      return { startMarker: 'none', endMarker: 'none', dashed: true };
    case '--':
    default:
      return { startMarker: 'none', endMarker: 'none', dashed: false };
  }
}

function parseClassDiagram(
  lines: string[],
  options?: IParseMermaidOptions
): IBoardElement[] {
  const prefix = options?.idPrefix || `mmc-${generateRandomId(4)}`;
  const originX = options?.originX ?? 80;
  const originY = options?.originY ?? 80;

  const classes = new Map<string, IClassSpec>();
  const rels: IClassRelSpec[] = [];

  const ensureClass = (name: string): IClassSpec => {
    const clean = name.trim();
    let existing = classes.get(clean);
    if (!existing) {
      existing = {
        name: clean,
        elementId: `${prefix}-cls-${classes.size + 1}`,
        fields: [],
        methods: [],
      };
      classes.set(clean, existing);
    }
    return existing;
  };

  let activeClass: IClassSpec | null = null;

  for (let i = 1; i < lines.length; i += 1) {
    const line = lines[i].trim();
    if (!line) continue;

    if (activeClass) {
      if (line === '}') {
        activeClass = null;
        continue;
      }
      parseUmlMemberLine(line, activeClass);
      continue;
    }

    const openBlock = line.match(/^class\s+([A-Za-z0-9_\u4e00-\u9fa5]+)\s*\{\s*([\s\S]*)$/);
    if (openBlock) {
      const cls = ensureClass(openBlock[1]);
      const inlineRest = openBlock[2].trim();
      if (inlineRest.endsWith('}')) {
        const inner = inlineRest.slice(0, -1).trim();
        for (const sub of inner.split(/;|\n/)) {
          parseUmlMemberLine(sub, cls);
        }
      } else {
        if (inlineRest) parseUmlMemberLine(inlineRest, cls);
        activeClass = cls;
      }
      continue;
    }

    const simpleClass = line.match(/^class\s+([A-Za-z0-9_\u4e00-\u9fa5]+)$/);
    if (simpleClass) {
      ensureClass(simpleClass[1]);
      continue;
    }

    const relMatch = line.match(
      /^([A-Za-z0-9_\u4e00-\u9fa5]+)\s*(?:["'][^"']*["']\s*)?(<\|--|\*--|o--|<--|<\|\.\.|<\.\.|--\|>|--\*|--o|-->|\.\.\|>|\.\.>|--|\.\.)\s*(?:["'][^"']*["']\s*)?([A-Za-z0-9_\u4e00-\u9fa5]+)(?:\s*:\s*([\s\S]+))?$/
    );
    if (relMatch) {
      ensureClass(relMatch[1]);
      ensureClass(relMatch[3]);
      rels.push({
        left: relMatch[1],
        right: relMatch[3],
        op: relMatch[2],
        ...(relMatch[4] ? { label: unquoteLabel(relMatch[4]) } : {}),
      });
      continue;
    }

    const memberAssign = line.match(/^([A-Za-z0-9_\u4e00-\u9fa5]+)\s*:\s*([\s\S]+)$/);
    if (memberAssign) {
      const cls = ensureClass(memberAssign[1]);
      parseUmlMemberLine(memberAssign[2], cls);
    }
  }

  const classList = Array.from(classes.values());
  const cols = Math.max(2, Math.ceil(Math.sqrt(classList.length)));
  const CARD_W = 240;
  const GAP_X = 110;
  const GAP_Y = 90;

  const cards: IBoardEntityCardElement[] = [];
  const cardByName = new Map<string, IBoardEntityCardElement>();

  classList.forEach((spec, idx) => {
    const col = idx % cols;
    const row = Math.floor(idx / cols);
    const rowCount = spec.fields.length + spec.methods.length + (spec.stereotype ? 1 : 0);
    const cardH = Math.max(132, 62 + rowCount * 24);
    const card: IBoardEntityCardElement = {
      id: spec.elementId,
      type: 'entityCard',
      cardKind: 'uml',
      title: spec.name,
      ...(spec.stereotype ? { stereotype: spec.stereotype } : {}),
      fields: spec.fields,
      methods: spec.methods,
      headerColor: '#7C3AED',
      x: originX + col * (CARD_W + GAP_X),
      y: originY + row * (200 + GAP_Y),
      width: CARD_W,
      height: cardH,
      metadata: { diagramType: 'classDiagram', className: spec.name },
    };
    cards.push(card);
    cardByName.set(spec.name, card);
  });

  const connectors: IBoardConnectorElement[] = rels
    .map((rel, idx): IBoardConnectorElement | null => {
      const fromEl = cardByName.get(rel.left);
      const toEl = cardByName.get(rel.right);
      if (!fromEl || !toEl) return null;
      const markers = mapUmlOperatorToMarkers(rel.op);
      const { fromPort, toPort } = resolveAutoPortPair(
        fromEl,
        toEl,
        { x: fromEl.x, y: fromEl.y },
        { x: toEl.x, y: toEl.y }
      );
      return {
        id: `${prefix}-rel-${idx + 1}`,
        type: 'connector',
        routeType: 'orthogonal',
        from: { elementId: fromEl.id, port: fromPort },
        to: { elementId: toEl.id, port: toPort },
        ...(rel.label ? { label: rel.label } : {}),
        stroke: '#5B21B6',
        strokeWidth: 2,
        dashed: markers.dashed,
        startMarker: markers.startMarker,
        endMarker: markers.endMarker,
        x: Math.min(fromEl.x, toEl.x),
        y: Math.min(fromEl.y, toEl.y),
        width: Math.max(20, Math.abs(toEl.x - fromEl.x)),
        height: Math.max(20, Math.abs(toEl.y - fromEl.y)),
        metadata: { diagramType: 'classDiagram', umlOperator: rel.op },
      };
    })
    .filter((c): c is IBoardConnectorElement => c !== null);

  return [...cards, ...connectors];
}

// ============================================================================
// 4. ER DIAGRAM PARSER & CROW'S FOOT CONNECTOR LAYOUT
// ============================================================================

interface IErEntitySpec {
  name: string;
  elementId: string;
  fields: IBoardEntityField[];
}

interface IErRelSpec {
  left: string;
  right: string;
  leftCard: string;
  rightCard: string;
  dashed: boolean;
  label?: string;
}

function parseErDiagram(
  lines: string[],
  options?: IParseMermaidOptions
): IBoardElement[] {
  const prefix = options?.idPrefix || `mme-${generateRandomId(4)}`;
  const originX = options?.originX ?? 80;
  const originY = options?.originY ?? 80;

  const entities = new Map<string, IErEntitySpec>();
  const rels: IErRelSpec[] = [];

  const ensureEntity = (name: string): IErEntitySpec => {
    const clean = unquoteLabel(name);
    let existing = entities.get(clean);
    if (!existing) {
      existing = {
        name: clean,
        elementId: `${prefix}-erd-${entities.size + 1}`,
        fields: [],
      };
      entities.set(clean, existing);
    }
    return existing;
  };

  let activeEntity: IErEntitySpec | null = null;

  const parseErFieldLine = (rawField: string, entity: IErEntitySpec) => {
    const cleaned = rawField.replace(/"[^"]*"/g, '').trim();
    if (!cleaned) return;
    const parts = cleaned.split(/\s+/);
    if (parts.length >= 2) {
      const type = parts[0];
      const name = parts[1];
      const upperFlags = parts.slice(2).map((f) => f.toUpperCase());
      entity.fields.push({
        name,
        type,
        ...(upperFlags.includes('PK') ? { pk: true } : {}),
        ...(upperFlags.includes('FK') ? { fk: true } : {}),
      });
    }
  };

  for (let i = 1; i < lines.length; i += 1) {
    const line = lines[i].trim();
    if (!line) continue;

    if (activeEntity) {
      if (line === '}') {
        activeEntity = null;
        continue;
      }
      parseErFieldLine(line, activeEntity);
      continue;
    }

    const openEntity = line.match(/^([A-Za-z0-9_\u4e00-\u9fa5"-]+)\s*\{\s*([\s\S]*)$/);
    if (openEntity) {
      const ent = ensureEntity(openEntity[1]);
      const rest = openEntity[2].trim();
      if (rest.endsWith('}')) {
        const inner = rest.slice(0, -1).trim();
        for (const sub of inner.split(/\n|;/)) {
          parseErFieldLine(sub, ent);
        }
      } else {
        if (rest) parseErFieldLine(rest, ent);
        activeEntity = ent;
      }
      continue;
    }

    const relMatch = line.match(
      /^([A-Za-z0-9_\u4e00-\u9fa5"-]+)\s+([|o}{]{1,2})(--|\.\.)([|o}{]{1,2})\s+([A-Za-z0-9_\u4e00-\u9fa5"-]+)(?:\s*:\s*([\s\S]+))?$/
    );
    if (relMatch) {
      const left = ensureEntity(relMatch[1]);
      const right = ensureEntity(relMatch[5]);
      rels.push({
        left: left.name,
        right: right.name,
        leftCard: relMatch[2],
        dashed: relMatch[3] === '..',
        rightCard: relMatch[4],
        ...(relMatch[6] ? { label: unquoteLabel(relMatch[6]) } : {}),
      });
      continue;
    }

    if (/^[A-Za-z0-9_\u4e00-\u9fa5]+$/.test(line)) {
      ensureEntity(line);
    }
  }

  const entityList = Array.from(entities.values());
  const cols = Math.max(2, Math.ceil(Math.sqrt(entityList.length)));
  const CARD_W = 236;
  const GAP_X = 128;
  const GAP_Y = 96;
  const ERD_HEADER_COLORS = ['#1D4ED8', '#0F766E', '#7C3AED', '#B45309'];

  const cards: IBoardEntityCardElement[] = [];
  const cardByName = new Map<string, IBoardEntityCardElement>();

  entityList.forEach((ent, idx) => {
    const col = idx % cols;
    const row = Math.floor(idx / cols);
    const fields =
      ent.fields.length > 0
        ? ent.fields
        : [{ name: 'id', type: 'bigint', pk: true }];
    const cardH = Math.max(128, 56 + fields.length * 26);
    const card: IBoardEntityCardElement = {
      id: ent.elementId,
      type: 'entityCard',
      cardKind: 'erd',
      title: ent.name,
      fields,
      headerColor: ERD_HEADER_COLORS[idx % ERD_HEADER_COLORS.length],
      x: originX + col * (CARD_W + GAP_X),
      y: originY + row * (186 + GAP_Y),
      width: CARD_W,
      height: cardH,
      metadata: { diagramType: 'erDiagram', entityName: ent.name },
    };
    cards.push(card);
    cardByName.set(ent.name, card);
  });

  const toErMarker = (cardToken: string): BoardConnectorMarker =>
    cardToken.includes('{') || cardToken.includes('}') ? 'crowsFootMany' : 'crowsFootOne';

  const connectors: IBoardConnectorElement[] = rels
    .map((rel, idx): IBoardConnectorElement | null => {
      const fromEl = cardByName.get(rel.left);
      const toEl = cardByName.get(rel.right);
      if (!fromEl || !toEl) return null;
      const { fromPort, toPort } = resolveAutoPortPair(
        fromEl,
        toEl,
        { x: fromEl.x, y: fromEl.y },
        { x: toEl.x, y: toEl.y }
      );
      return {
        id: `${prefix}-erconn-${idx + 1}`,
        type: 'connector',
        routeType: 'orthogonal',
        from: { elementId: fromEl.id, port: fromPort },
        to: { elementId: toEl.id, port: toPort },
        ...(rel.label ? { label: rel.label } : {}),
        stroke: '#1E40AF',
        strokeWidth: 2,
        dashed: rel.dashed,
        startMarker: toErMarker(rel.leftCard),
        endMarker: toErMarker(rel.rightCard),
        x: Math.min(fromEl.x, toEl.x),
        y: Math.min(fromEl.y, toEl.y),
        width: Math.max(20, Math.abs(toEl.x - fromEl.x)),
        height: Math.max(20, Math.abs(toEl.y - fromEl.y)),
        metadata: {
          diagramType: 'erDiagram',
          leftCard: rel.leftCard,
          rightCard: rel.rightCard,
        },
      };
    })
    .filter((c): c is IBoardConnectorElement => c !== null);

  return [...cards, ...connectors];
}

// ============================================================================
// 5. MINDMAP PARSER & NON-OVERLAPPING TREE LAYOUT
// ============================================================================

function unwrapMindmapLabel(raw: string): string {
  const s = raw.trim();
  const wrapped =
    s.match(/^[A-Za-z0-9_-]*\(\(([\s\S]+)\)\)$/) ||
    s.match(/^[A-Za-z0-9_-]*\{\{([\s\S]+)\}\}$/) ||
    s.match(/^[A-Za-z0-9_-]*\)\(([\s\S]+)\)\($/) ||
    s.match(/^[A-Za-z0-9_-]*\[([\s\S]+)\]$/) ||
    s.match(/^[A-Za-z0-9_-]*\(([\s\S]+)\)$/);
  if (wrapped) {
    return unquoteLabel(wrapped[1]);
  }
  return unquoteLabel(s);
}

function parseMindmapDiagram(
  lines: string[],
  options?: IParseMermaidOptions
): IBoardElement[] {
  const prefix = options?.idPrefix || `mmm-${generateRandomId(4)}`;
  const originX = options?.originX ?? 340;
  const originY = options?.originY ?? 220;

  const rawNodes: IBoardMindmapElement[] = [];
  const stack: Array<{ indent: number; id: string; depth: number; color: string }> = [];

  for (let i = 1; i < lines.length; i += 1) {
    const rawLine = lines[i];
    if (!rawLine.trim()) continue;
    if (/^::icon\(/i.test(rawLine.trim())) continue;

    const expanded = rawLine.replace(/\t/g, '  ');
    const indentMatch = expanded.match(/^(\s*)/);
    const indent = indentMatch ? indentMatch[1].length : 0;
    const text = unwrapMindmapLabel(expanded.trim());
    if (!text) continue;

    while (stack.length > 0 && stack[stack.length - 1].indent >= indent) {
      stack.pop();
    }

    const parent = stack[stack.length - 1];
    const id = `${prefix}-mm-${rawNodes.length + 1}`;
    const depth = parent ? parent.depth + 1 : 0;
    const branchColor =
      depth === 0
        ? '#2563EB'
        : depth === 1
          ? MINDMAP_BRANCH_PALETTE[rawNodes.length % MINDMAP_BRANCH_PALETTE.length]
          : parent!.color;

    const width = Math.max(124, Math.min(220, text.length * 14 + 36));
    const height = depth === 0 ? 52 : 42;

    rawNodes.push({
      id,
      type: 'mindmap',
      text,
      ...(parent ? { parentId: parent.id } : {}),
      collapsed: false,
      branchColor,
      direction: depth === 0 ? 'both' : 'right',
      fill: depth === 0 ? '#2563EB' : depth === 1 ? '#EFF6FF' : '#FFFFFF',
      textColor: depth === 0 ? '#FFFFFF' : '#0F172A',
      x: originX,
      y: originY,
      width,
      height,
      metadata: { diagramType: 'mindmap', depth },
    });

    stack.push({ indent, id, depth, color: branchColor });
  }

  if (rawNodes.length === 0) return [];

  const laidOut = layoutBoardMindmap(rawNodes, rawNodes[0].id);

  // Ensure all mindmap nodes sit cleanly inside positive canvas coordinates (>= 40)
  let minX = Infinity;
  let minY = Infinity;
  for (const el of laidOut) {
    minX = Math.min(minX, el.x);
    minY = Math.min(minY, el.y);
  }
  const dx = minX < 40 ? 40 - minX : 0;
  const dy = minY < 40 ? 40 - minY : 0;
  if (dx > 0 || dy > 0) {
    for (const el of laidOut) {
      el.x += dx;
      el.y += dy;
    }
  }

  return laidOut;
}

/**
 * Clean-room pure-TS Mermaid parser converting `flowchart`, `sequenceDiagram`,
 * `classDiagram`, `erDiagram`, and `mindmap` code into real, individually editable
 * `IBoardElement[]` (frames, shapes, entityCards, stickies, mindmap nodes, and smart connectors).
 */
export function parseMermaidToBoardElements(
  mermaidCode: string,
  options?: IParseMermaidOptions
): IBoardElement[] {
  const lines = stripFrontmatterAndComments(mermaidCode);
  if (lines.length === 0) return [];

  const diagramType = detectMermaidDiagramType(mermaidCode);
  switch (diagramType) {
    case 'sequenceDiagram':
      return parseSequenceDiagram(lines, options);
    case 'classDiagram':
      return parseClassDiagram(lines, options);
    case 'erDiagram':
      return parseErDiagram(lines, options);
    case 'mindmap':
      return parseMindmapDiagram(lines, options);
    case 'flowchart':
    default:
      return parseFlowchartDiagram(lines, options);
  }
}

// ============================================================================
// REVERSE COMPILER: BOARD SNAPSHOT -> CLEAN MERMAID SYNTAX
// ============================================================================

function sanitizeMermaidIdentifier(raw: string, fallbackIndex: number): string {
  const ascii = raw.replace(/[^A-Za-z0-9_]/g, '_').replace(/^_+|_+$/g, '');
  if (ascii && /^[A-Za-z]/.test(ascii)) {
    return ascii;
  }
  if (ascii) {
    return `N_${ascii}`;
  }
  return `Node_${fallbackIndex}`;
}

function escapeMermaidQuote(text: string): string {
  return text.replace(/"/g, "'").replace(/\r?\n/g, '<br/>').trim();
}

function formatFlowShapeSyntax(id: string, shapeType: BoardShapeType, text: string): string {
  const safe = escapeMermaidQuote(text || id);
  switch (shapeType) {
    case 'diamond':
      return `${id}{"${safe}"}`;
    case 'roundRect':
      return `${id}("${safe}")`;
    case 'ellipse':
      return `${id}(("${safe}"))`;
    case 'cylinder':
      return `${id}[("${safe}")]`;
    case 'hexagon':
      return `${id}{{"${safe}"}}`;
    case 'parallelogram':
      return `${id}[/"${safe}"/]`;
    case 'callout':
      return `${id}>"${safe}"]`;
    case 'rect':
    default:
      return `${id}["${safe}"]`;
  }
}

function collectScopedElements(
  snapshot: IBoardUnitData,
  frameId?: string
): IBoardElement[] {
  const seen = new Set<string>();
  const ordered: IBoardElement[] = [];
  for (const id of snapshot.elementOrder) {
    const el = snapshot.elements[id];
    if (el && !el.hidden && !seen.has(id)) {
      seen.add(id);
      ordered.push(el);
    }
  }
  for (const [id, el] of Object.entries(snapshot.elements)) {
    if (!el.hidden && !seen.has(id)) {
      seen.add(id);
      ordered.push(el);
    }
  }
  if (!frameId) return ordered;
  const frame = snapshot.elements[frameId];
  if (!frame || frame.type !== 'frame') return ordered;
  return ordered.filter((el) => {
    if (el.id === frameId) return true;
    if (el.frameId === frameId) return true;
    const cx = el.x + el.width / 2;
    const cy = el.y + el.height / 2;
    return (
      cx >= frame.x &&
      cx <= frame.x + frame.width &&
      cy >= frame.y &&
      cy <= frame.y + frame.height
    );
  });
}

function detectReverseDiagramKind(elements: IBoardElement[]): MermaidDiagramKind {
  const mindmaps = elements.filter((e) => e.type === 'mindmap');
  const erdCards = elements.filter(
    (e): e is IBoardEntityCardElement => e.type === 'entityCard' && e.cardKind === 'erd'
  );
  const umlCards = elements.filter(
    (e): e is IBoardEntityCardElement => e.type === 'entityCard' && e.cardKind === 'uml'
  );
  const shapes = elements.filter((e) => e.type === 'shape');
  const stickies = elements.filter((e) => e.type === 'sticky');

  if (mindmaps.length > 0 && shapes.length === 0 && erdCards.length === 0 && umlCards.length === 0) {
    return 'mindmap';
  }
  if (erdCards.length > 0 && umlCards.length === 0 && shapes.length === 0) {
    return 'erDiagram';
  }
  if (umlCards.length > 0 && erdCards.length === 0 && shapes.length === 0) {
    return 'classDiagram';
  }
  if (
    shapes.length > 0 &&
    shapes.every((s) => s.metadata?.diagramType === 'sequenceDiagram') &&
    erdCards.length === 0 &&
    umlCards.length === 0 &&
    mindmaps.length === 0
  ) {
    return 'sequenceDiagram';
  }
  void stickies;
  return 'flowchart';
}

function exportMindmapMermaid(elements: IBoardElement[]): string {
  const nodes = elements.filter((e): e is IBoardMindmapElement => e.type === 'mindmap');
  if (nodes.length === 0) {
    return 'mindmap\n  root((空白脑图))';
  }
  const byId = new Map(nodes.map((n) => [n.id, n]));
  const childrenMap = new Map<string, IBoardMindmapElement[]>();
  const roots: IBoardMindmapElement[] = [];

  for (const n of nodes) {
    if (n.parentId && byId.has(n.parentId)) {
      const list = childrenMap.get(n.parentId) ?? [];
      list.push(n);
      childrenMap.set(n.parentId, list);
    } else {
      roots.push(n);
    }
  }

  for (const list of childrenMap.values()) {
    list.sort((a, b) => a.y - b.y);
  }

  const out: string[] = ['mindmap'];
  const visited = new Set<string>();

  const emitNode = (node: IBoardMindmapElement, depth: number) => {
    if (visited.has(node.id)) return;
    visited.add(node.id);
    const pad = '  '.repeat(depth + 1);
    const cleanText = node.text.replace(/\r?\n/g, ' ').trim() || '节点';
    if (depth === 0) {
      out.push(`${pad}root((${cleanText}))`);
    } else {
      out.push(`${pad}${cleanText}`);
    }
    for (const child of childrenMap.get(node.id) ?? []) {
      emitNode(child, depth + 1);
    }
  };

  emitNode(roots[0] ?? nodes[0], 0);
  return out.join('\n');
}

function exportErMermaid(elements: IBoardElement[]): string {
  const cards = elements.filter(
    (e): e is IBoardEntityCardElement => e.type === 'entityCard' && e.cardKind === 'erd'
  );
  const connectors = elements.filter((e): e is IBoardConnectorElement => e.type === 'connector');
  const nameById = new Map<string, string>();
  const usedNames = new Set<string>();

  cards.forEach((card, idx) => {
    let name = sanitizeMermaidIdentifier(card.title, idx + 1).toUpperCase();
    while (usedNames.has(name)) name = `${name}_${idx + 1}`;
    usedNames.add(name);
    nameById.set(card.id, name);
  });

  const out: string[] = ['erDiagram'];

  for (const c of connectors) {
    const fromName = c.from?.elementId ? nameById.get(c.from.elementId) : undefined;
    const toName = c.to?.elementId ? nameById.get(c.to.elementId) : undefined;
    if (!fromName || !toName) continue;
    const leftCard = c.startMarker === 'crowsFootMany' ? '}o' : '||';
    const rightCard = c.endMarker === 'crowsFootMany' ? 'o{' : '||';
    const lineTok = c.dashed ? '..' : '--';
    const lbl = (c.label || 'relates').replace(/\r?\n/g, ' ').trim();
    out.push(`  ${fromName} ${leftCard}${lineTok}${rightCard} ${toName} : "${escapeMermaidQuote(lbl)}"`);
  }

  for (const card of cards) {
    const entityName = nameById.get(card.id)!;
    out.push(`  ${entityName} {`);
    for (const f of card.fields) {
      const safeType = (f.type || 'string').replace(/[^A-Za-z0-9_]/g, '') || 'string';
      const safeField = sanitizeMermaidIdentifier(f.name, 1).toLowerCase();
      const flag = f.pk ? ' PK' : f.fk ? ' FK' : '';
      out.push(`    ${safeType} ${safeField}${flag}`);
    }
    out.push('  }');
  }

  return out.join('\n');
}

function exportClassMermaid(elements: IBoardElement[]): string {
  const cards = elements.filter((e): e is IBoardEntityCardElement => e.type === 'entityCard');
  const connectors = elements.filter((e): e is IBoardConnectorElement => e.type === 'connector');
  const nameById = new Map<string, string>();
  const usedNames = new Set<string>();

  cards.forEach((card, idx) => {
    let name = sanitizeMermaidIdentifier(card.title, idx + 1);
    while (usedNames.has(name)) name = `${name}_${idx + 1}`;
    usedNames.add(name);
    nameById.set(card.id, name);
  });

  const out: string[] = ['classDiagram'];

  for (const card of cards) {
    const clsName = nameById.get(card.id)!;
    out.push(`  class ${clsName} {`);
    if (card.stereotype) {
      out.push(`    <<${card.stereotype}>>`);
    }
    for (const f of card.fields) {
      const vis = f.visibility ?? '+';
      out.push(`    ${vis}${f.name}: ${f.type}`);
    }
    for (const m of card.methods ?? []) {
      const cleanM = m.trim();
      out.push(`    ${cleanM.includes('(') ? cleanM : `${cleanM}()`}`);
    }
    out.push('  }');
  }

  for (const c of connectors) {
    const fromName = c.from?.elementId ? nameById.get(c.from.elementId) : undefined;
    const toName = c.to?.elementId ? nameById.get(c.to.elementId) : undefined;
    if (!fromName || !toName) continue;

    let op = '-->';
    if (c.startMarker === 'triangle') op = c.dashed ? '<|..' : '<|--';
    else if (c.endMarker === 'triangle') op = c.dashed ? '..|>' : '--|>';
    else if (c.startMarker === 'filledDiamond') op = '*--';
    else if (c.endMarker === 'filledDiamond') op = '--*';
    else if (c.startMarker === 'diamond') op = 'o--';
    else if (c.endMarker === 'diamond') op = '--o';
    else if (c.dashed && c.endMarker === 'arrow') op = '..>';
    else if (c.endMarker === 'none' && c.startMarker === 'none') op = c.dashed ? '..' : '--';

    const lblSuffix = c.label ? ` : ${c.label.replace(/\r?\n/g, ' ').trim()}` : '';
    out.push(`  ${fromName} ${op} ${toName}${lblSuffix}`);
  }

  return out.join('\n');
}

function exportSequenceMermaid(elements: IBoardElement[]): string {
  const headers = elements
    .filter(
      (e): e is IBoardShapeElement =>
        e.type === 'shape' &&
        (e.metadata?.mermaidRole === 'participant' ||
          e.metadata?.mermaidRole === 'actor' ||
          e.shapeType === 'actor')
    )
    .sort((a, b) => a.x - b.x);

  if (headers.length === 0) {
    return exportFlowchartMermaid(elements, 'TD');
  }

  const out: string[] = ['sequenceDiagram'];
  const aliasByCenterX: Array<{ alias: string; cx: number }> = [];

  headers.forEach((h, idx) => {
    const alias =
      (typeof h.metadata?.alias === 'string' && h.metadata.alias) ||
      sanitizeMermaidIdentifier(h.text, idx + 1);
    const kw = h.shapeType === 'actor' || h.metadata?.mermaidRole === 'actor' ? 'actor' : 'participant';
    out.push(`  ${kw} ${alias} as ${h.text.replace(/\r?\n/g, ' ').trim()}`);
    aliasByCenterX.push({ alias, cx: h.x + h.width / 2 });
  });

  const findNearestAlias = (x: number): string => {
    let best = aliasByCenterX[0].alias;
    let bestDist = Infinity;
    for (const item of aliasByCenterX) {
      const d = Math.abs(item.cx - x);
      if (d < bestDist) {
        bestDist = d;
        best = item.alias;
      }
    }
    return best;
  };

  const messages = elements
    .filter(
      (e): e is IBoardConnectorElement =>
        e.type === 'connector' && e.metadata?.mermaidRole !== 'lifeline'
    )
    .sort((a, b) => (a.from?.y ?? a.y) - (b.from?.y ?? b.y));

  for (const m of messages) {
    const fromAlias =
      (typeof m.metadata?.fromAlias === 'string' && m.metadata.fromAlias) ||
      findNearestAlias(m.from?.x ?? m.x);
    const toAlias =
      (typeof m.metadata?.toAlias === 'string' && m.metadata.toAlias) ||
      findNearestAlias(m.to?.x ?? m.x + m.width);
    const arrow = m.dashed ? '-->>' : '->>';
    out.push(`  ${fromAlias}${arrow}${toAlias}: ${(m.label || '调用').replace(/\r?\n/g, ' ').trim()}`);
  }

  return out.join('\n');
}

function exportFlowchartMermaid(
  elements: IBoardElement[],
  direction: FlowchartDirection
): string {
  const frames = elements.filter((e): e is IBoardFrameElement => e.type === 'frame');
  const nodeEls = elements.filter(
    (e) =>
      e.type === 'shape' ||
      e.type === 'sticky' ||
      e.type === 'entityCard' ||
      e.type === 'mindmap' ||
      e.type === 'text'
  );
  const connectors = elements.filter(
    (e): e is IBoardConnectorElement =>
      e.type === 'connector' && e.metadata?.mermaidRole !== 'lifeline'
  );

  const mermaidIdByElementId = new Map<string, string>();
  const usedIds = new Set<string>();

  nodeEls.forEach((el, idx) => {
    const rawHint =
      (typeof el.metadata?.mermaidId === 'string' && el.metadata.mermaidId) ||
      (el.type === 'entityCard' ? el.title : `N${idx + 1}`);
    let mid = sanitizeMermaidIdentifier(rawHint, idx + 1);
    while (usedIds.has(mid)) mid = `${mid}_${idx + 1}`;
    usedIds.add(mid);
    mermaidIdByElementId.set(el.id, mid);
  });

  const renderNodeDecl = (el: IBoardElement): string => {
    const mid = mermaidIdByElementId.get(el.id)!;
    if (el.type === 'shape') {
      return formatFlowShapeSyntax(mid, el.shapeType, el.text);
    }
    if (el.type === 'sticky') {
      return `${mid}["${escapeMermaidQuote(el.text)}"]`;
    }
    if (el.type === 'entityCard') {
      return `${mid}["${escapeMermaidQuote(el.title)}"]`;
    }
    if (el.type === 'mindmap') {
      return `${mid}("${escapeMermaidQuote(el.text)}")`;
    }
    if (el.type === 'text') {
      return `${mid}["${escapeMermaidQuote(el.text)}"]`;
    }
    return `${mid}["Node"]`;
  };

  const out: string[] = [`flowchart ${direction}`];
  const emittedElementIds = new Set<string>();

  frames.forEach((frame, fIdx) => {
    const members = nodeEls.filter((el) => {
      if (emittedElementIds.has(el.id)) return false;
      if (el.frameId === frame.id) return true;
      const cx = el.x + el.width / 2;
      const cy = el.y + el.height / 2;
      return (
        cx >= frame.x &&
        cx <= frame.x + frame.width &&
        cy >= frame.y &&
        cy <= frame.y + frame.height
      );
    });
    if (members.length === 0) return;
    const sgId = sanitizeMermaidIdentifier(
      (typeof frame.metadata?.mermaidSubgraphId === 'string' && frame.metadata.mermaidSubgraphId) ||
        `SG_${fIdx + 1}`,
      fIdx + 1
    );
    out.push(`  subgraph ${sgId}["${escapeMermaidQuote(frame.title)}"]`);
    for (const m of members) {
      emittedElementIds.add(m.id);
      out.push(`    ${renderNodeDecl(m)}`);
    }
    out.push('  end');
  });

  for (const el of nodeEls) {
    if (!emittedElementIds.has(el.id)) {
      emittedElementIds.add(el.id);
      out.push(`  ${renderNodeDecl(el)}`);
    }
  }

  for (const c of connectors) {
    const fromMid = c.from?.elementId ? mermaidIdByElementId.get(c.from.elementId) : undefined;
    const toMid = c.to?.elementId ? mermaidIdByElementId.get(c.to.elementId) : undefined;
    if (!fromMid || !toMid) continue;

    let arrow = '-->';
    if (c.dashed) {
      arrow = c.endMarker === 'none' ? '-.-' : '-.->';
    } else if (c.strokeWidth >= 3) {
      arrow = '==>';
    } else if (c.endMarker === 'none' && c.startMarker === 'none') {
      arrow = '---';
    } else if (c.startMarker === 'arrow' && c.endMarker === 'arrow') {
      arrow = '<-->';
    }

    const labelPart = c.label
      ? `|${escapeMermaidQuote(c.label).replace(/\|/g, '/')}|`
      : '';
    out.push(`  ${fromMid} ${arrow}${labelPart} ${toMid}`);
  }

  // Also connect mindmap parent-child pairs if exported as flowchart
  for (const el of nodeEls) {
    if (el.type === 'mindmap' && el.parentId) {
      const pMid = mermaidIdByElementId.get(el.parentId);
      const cMid = mermaidIdByElementId.get(el.id);
      if (pMid && cMid) {
        out.push(`  ${pMid} --> ${cMid}`);
      }
    }
  }

  return out.join('\n');
}

/**
 * Reverse compiler inspecting board elements & connectors (or mindmap tree / ER / UML cards)
 * and emitting clean, valid Mermaid `flowchart TD`, `erDiagram`, `classDiagram`, `sequenceDiagram`, or `mindmap` code.
 */
export function exportBoardToMermaid(
  snapshot: IBoardUnitData,
  options?: IExportBoardMermaidOptions
): string {
  const scoped = collectScopedElements(snapshot, options?.frameId);
  const kind =
    !options?.diagramType || options.diagramType === 'auto'
      ? detectReverseDiagramKind(scoped)
      : options.diagramType;

  switch (kind) {
    case 'mindmap':
      return exportMindmapMermaid(scoped);
    case 'erDiagram':
      return exportErMermaid(scoped);
    case 'classDiagram':
      return exportClassMermaid(scoped);
    case 'sequenceDiagram':
      return exportSequenceMermaid(scoped);
    case 'flowchart':
    default:
      return exportFlowchartMermaid(scoped, options?.direction ?? 'TD');
  }
}
