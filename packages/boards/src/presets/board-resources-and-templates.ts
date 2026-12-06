import { generateRandomId } from '@univerjs/core';
import type { IBoardElement, IBoardImageElement, IBoardUnitData } from '../types/board-data';
import { createDefaultBoardUnitData } from './board-presets';

export type BoardResourcePackId =
  | 'cloud-arch'
  | 'flowchart-bpmn'
  | 'ui-wireframe'
  | 'status-badges';

export interface IBoardResourceStencilItem {
  id: string;
  packId: BoardResourcePackId;
  uri: string;
  name: string;
  titleZh: string;
  keywords: string[];
  defaultWidth: number;
  defaultHeight: number;
  svg: string;
}

export interface IBoardResourceStencilPack {
  id: BoardResourcePackId;
  title: string;
  description: string;
  items: IBoardResourceStencilItem[];
}

export type BoardSceneTemplateId =
  | 'system-architecture'
  | 'sprint-retro'
  | 'user-story-map'
  | 'business-model-canvas'
  | 'incident-fishbone';

export interface IBoardSceneTemplateMeta {
  id: BoardSceneTemplateId;
  title: string;
  category: string;
  description: string;
  frameCount: number;
  build: (partial?: Partial<IBoardUnitData>) => IBoardUnitData;
}

export function formatBoardResourceUri(packId: string, itemId: string): string {
  return `#resource=${packId.trim()}/${itemId.trim()}`;
}

export function parseBoardResourceUri(
  uri: string
): { packId: string; itemId: string } | null {
  if (typeof uri !== 'string') return null;
  const trimmed = uri.trim();
  const match = /^#resource=([a-zA-Z0-9_-]+)\/([a-zA-Z0-9_-]+)$/.exec(trimmed);
  if (!match) return null;
  return {
    packId: match[1],
    itemId: match[2],
  };
}

function makeItem(
  packId: BoardResourcePackId,
  id: string,
  name: string,
  titleZh: string,
  defaultWidth: number,
  defaultHeight: number,
  keywords: string[],
  svg: string
): IBoardResourceStencilItem {
  return {
    id,
    packId,
    uri: formatBoardResourceUri(packId, id),
    name,
    titleZh,
    keywords,
    defaultWidth,
    defaultHeight,
    svg,
  };
}

export const BOARD_RESOURCE_STENCIL_PACKS: readonly IBoardResourceStencilPack[] = [
  {
    id: 'cloud-arch',
    title: '云原生与架构图标',
    description: '微服务网关、负载均衡、消息队列、缓存与分布式存储矢量组件',
    items: [
      makeItem(
        'cloud-arch',
        'api-gateway',
        'API Gateway',
        'API 流量网关',
        128,
        96,
        ['api', 'gateway', 'ingress', '网关', '路由'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="128" height="96" viewBox="0 0 128 96"><rect x="4" y="4" width="120" height="88" rx="14" fill="#EEF2FF" stroke="#4F46E5" stroke-width="2"/><polygon points="64,14 90,29 90,55 64,70 38,55 38,29" fill="#FFFFFF" stroke="#4F46E5" stroke-width="2"/><path d="M22 42H38M90 32H106M90 52H106M54 42H74M68 36L74 42L68 48" fill="none" stroke="#4338CA" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/><text x="64" y="84" font-family="Inter, sans-serif" font-size="11" font-weight="700" fill="#312E81" text-anchor="middle">API Gateway</text></svg>'
      ),
      makeItem(
        'cloud-arch',
        'load-balancer',
        'Load Balancer',
        '负载均衡器',
        128,
        96,
        ['lb', 'load', 'balancer', 'nginx', '负载均衡'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="128" height="96" viewBox="0 0 128 96"><rect x="4" y="4" width="120" height="88" rx="14" fill="#EFF6FF" stroke="#2563EB" stroke-width="2"/><circle cx="34" cy="42" r="9" fill="#DBEAFE" stroke="#2563EB" stroke-width="2"/><circle cx="94" cy="24" r="7" fill="#FFFFFF" stroke="#2563EB" stroke-width="2"/><circle cx="94" cy="42" r="7" fill="#FFFFFF" stroke="#2563EB" stroke-width="2"/><circle cx="94" cy="60" r="7" fill="#FFFFFF" stroke="#2563EB" stroke-width="2"/><path d="M43 42H64M64 42L87 24M64 42H87M64 42L87 60" fill="none" stroke="#1D4ED8" stroke-width="2" stroke-linecap="round"/><text x="64" y="84" font-family="Inter, sans-serif" font-size="11" font-weight="700" fill="#1E3A8A" text-anchor="middle">Load Balancer</text></svg>'
      ),
      makeItem(
        'cloud-arch',
        'microservice',
        'Microservice',
        '微服务实例',
        128,
        96,
        ['service', 'pod', 'container', 'k8s', '微服务'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="128" height="96" viewBox="0 0 128 96"><rect x="4" y="4" width="120" height="88" rx="14" fill="#F0FDF4" stroke="#16A34A" stroke-width="2"/><polygon points="64,16 88,28 88,54 64,66 40,54 40,28" fill="#DCFCE7" stroke="#15803D" stroke-width="2"/><path d="M40 28L64 40L88 28M64 40V66" fill="none" stroke="#15803D" stroke-width="1.8"/><text x="64" y="84" font-family="Inter, sans-serif" font-size="11" font-weight="700" fill="#14532D" text-anchor="middle">Microservice</text></svg>'
      ),
      makeItem(
        'cloud-arch',
        'message-queue',
        'Message Queue',
        '消息队列集群',
        136,
        96,
        ['mq', 'kafka', 'rocketmq', 'rabbitmq', '消息队列'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="136" height="96" viewBox="0 0 136 96"><rect x="4" y="4" width="128" height="88" rx="14" fill="#FFF7ED" stroke="#EA580C" stroke-width="2"/><rect x="24" y="24" width="88" height="34" rx="8" fill="#FFFFFF" stroke="#EA580C" stroke-width="2"/><rect x="34" y="31" width="14" height="20" rx="3" fill="#FED7AA" stroke="#C2410C" stroke-width="1.5"/><rect x="54" y="31" width="14" height="20" rx="3" fill="#FED7AA" stroke="#C2410C" stroke-width="1.5"/><rect x="74" y="31" width="14" height="20" rx="3" fill="#FDBA74" stroke="#C2410C" stroke-width="1.5"/><path d="M94 41H106M102 37L106 41L102 45" fill="none" stroke="#C2410C" stroke-width="2" stroke-linecap="round"/><text x="68" y="84" font-family="Inter, sans-serif" font-size="11" font-weight="700" fill="#7C2D12" text-anchor="middle">Message Queue</text></svg>'
      ),
      makeItem(
        'cloud-arch',
        'cache-cluster',
        'Cache Cluster',
        '分布式缓存',
        128,
        96,
        ['redis', 'cache', 'memcached', '缓存'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="128" height="96" viewBox="0 0 128 96"><rect x="4" y="4" width="120" height="88" rx="14" fill="#FEF2F2" stroke="#DC2626" stroke-width="2"/><polygon points="64,16 94,30 64,44 34,30" fill="#FEE2E2" stroke="#DC2626" stroke-width="1.8"/><path d="M34 40L64 54L94 40M34 50L64 64L94 50" fill="none" stroke="#B91C1C" stroke-width="2" stroke-linecap="round"/><text x="64" y="84" font-family="Inter, sans-serif" font-size="11" font-weight="700" fill="#7F1D1D" text-anchor="middle">Cache Cluster</text></svg>'
      ),
      makeItem(
        'cloud-arch',
        'relational-db',
        'Relational DB',
        '关系型数据库',
        128,
        96,
        ['mysql', 'postgres', 'sql', 'db', 'database', '数据库'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="128" height="96" viewBox="0 0 128 96"><rect x="4" y="4" width="120" height="88" rx="14" fill="#ECFEFF" stroke="#0891B2" stroke-width="2"/><ellipse cx="64" cy="24" rx="26" ry="8" fill="#CFFAFE" stroke="#0E7490" stroke-width="2"/><path d="M38 24V56C38 60.4 49.6 64 64 64C78.4 64 90 60.4 90 56V24" fill="#FFFFFF" stroke="#0E7490" stroke-width="2"/><path d="M38 40C38 44.4 49.6 48 64 48C78.4 48 90 44.4 90 40" fill="none" stroke="#0891B2" stroke-width="1.6"/><text x="64" y="84" font-family="Inter, sans-serif" font-size="11" font-weight="700" fill="#164E63" text-anchor="middle">Relational DB</text></svg>'
      ),
      makeItem(
        'cloud-arch',
        'object-storage',
        'Object Storage',
        '对象存储桶',
        128,
        96,
        ['s3', 'oss', 'minio', 'blob', '对象存储'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="128" height="96" viewBox="0 0 128 96"><rect x="4" y="4" width="120" height="88" rx="14" fill="#F5F3FF" stroke="#7C3AED" stroke-width="2"/><path d="M40 24H88L82 62H46L40 24Z" fill="#EDE9FE" stroke="#6D28D9" stroke-width="2" stroke-linejoin="round"/><ellipse cx="64" cy="24" rx="24" ry="6" fill="#FFFFFF" stroke="#6D28D9" stroke-width="2"/><circle cx="56" cy="42" r="4" fill="#7C3AED"/><rect x="65" y="38" width="9" height="9" rx="2" fill="#8B5CF6"/><text x="64" y="84" font-family="Inter, sans-serif" font-size="11" font-weight="700" fill="#4C1D95" text-anchor="middle">Object Storage</text></svg>'
      ),
      makeItem(
        'cloud-arch',
        'client-app',
        'Client App',
        '多端客户端',
        128,
        96,
        ['web', 'mobile', 'client', 'app', '客户端', '前端'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="128" height="96" viewBox="0 0 128 96"><rect x="4" y="4" width="120" height="88" rx="14" fill="#F8FAFC" stroke="#334155" stroke-width="2"/><rect x="26" y="20" width="58" height="38" rx="5" fill="#FFFFFF" stroke="#334155" stroke-width="2"/><path d="M26 29H84M46 64H64" stroke="#334155" stroke-width="2" stroke-linecap="round"/><rect x="78" y="30" width="22" height="34" rx="4" fill="#DBEAFE" stroke="#2563EB" stroke-width="2"/><circle cx="89" cy="59" r="1.5" fill="#2563EB"/><text x="64" y="84" font-family="Inter, sans-serif" font-size="11" font-weight="700" fill="#0F172A" text-anchor="middle">Client App</text></svg>'
      ),
    ],
  },
  {
    id: 'flowchart-bpmn',
    title: '业务流程模具',
    description: '标准 BPMN 2.0 事件、人工/自动化任务、排他网关与业务数据对象',
    items: [
      makeItem(
        'flowchart-bpmn',
        'start-event',
        'Start Event',
        '开始事件',
        84,
        84,
        ['bpmn', 'start', 'event', '开始'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="84" height="84" viewBox="0 0 84 84"><circle cx="42" cy="36" r="24" fill="#ECFDF5" stroke="#10B981" stroke-width="2.5"/><polygon points="37,27 51,36 37,45" fill="#059669"/><text x="42" y="76" font-family="Inter, sans-serif" font-size="10.5" font-weight="700" fill="#065F46" text-anchor="middle">Start Event</text></svg>'
      ),
      makeItem(
        'flowchart-bpmn',
        'user-task',
        'User Task',
        '人工审批任务',
        144,
        84,
        ['bpmn', 'user', 'task', 'approval', '人工任务', '审批'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="144" height="84" viewBox="0 0 144 84"><rect x="4" y="6" width="136" height="72" rx="12" fill="#EFF6FF" stroke="#2563EB" stroke-width="2"/><circle cx="24" cy="22" r="5" fill="none" stroke="#1D4ED8" stroke-width="1.8"/><path d="M16 34C16 29.5 19.6 27 24 27C28.4 27 32 29.5 32 34" fill="none" stroke="#1D4ED8" stroke-width="1.8" stroke-linecap="round"/><text x="78" y="46" font-family="Inter, sans-serif" font-size="12" font-weight="700" fill="#1E3A8A" text-anchor="middle">User Task</text></svg>'
      ),
      makeItem(
        'flowchart-bpmn',
        'service-task',
        'Service Task',
        '自动化服务任务',
        144,
        84,
        ['bpmn', 'service', 'auto', 'task', '服务任务', '自动化'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="144" height="84" viewBox="0 0 144 84"><rect x="4" y="6" width="136" height="72" rx="12" fill="#F5F3FF" stroke="#7C3AED" stroke-width="2"/><circle cx="24" cy="24" r="5" fill="none" stroke="#6D28D9" stroke-width="1.8"/><path d="M24 15V18M24 30V33M15 24H18M30 24H33M18 18L20 20M28 28L30 30M30 18L28 20M20 28L18 30" stroke="#6D28D9" stroke-width="1.8" stroke-linecap="round"/><text x="80" y="46" font-family="Inter, sans-serif" font-size="12" font-weight="700" fill="#4C1D95" text-anchor="middle">Service Task</text></svg>'
      ),
      makeItem(
        'flowchart-bpmn',
        'exclusive-gateway',
        'Exclusive Gateway',
        '排他分支网关',
        96,
        96,
        ['bpmn', 'xor', 'gateway', 'branch', '排他网关', '条件'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 96 96"><polygon points="48,8 84,42 48,76 12,42" fill="#FEFCE8" stroke="#D97706" stroke-width="2.4" stroke-linejoin="round"/><path d="M38 32L58 52M58 32L38 52" stroke="#B45309" stroke-width="3" stroke-linecap="round"/><text x="48" y="90" font-family="Inter, sans-serif" font-size="10" font-weight="700" fill="#92400E" text-anchor="middle">XOR Gateway</text></svg>'
      ),
      makeItem(
        'flowchart-bpmn',
        'timer-event',
        'Timer Event',
        '定时器事件',
        88,
        88,
        ['bpmn', 'timer', 'cron', 'schedule', '定时'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="88" height="88" viewBox="0 0 88 88"><circle cx="44" cy="38" r="25" fill="#FFFBEB" stroke="#F59E0B" stroke-width="2.2"/><circle cx="44" cy="38" r="20" fill="#FFFFFF" stroke="#F59E0B" stroke-width="1.4"/><path d="M44 25V38L53 43" fill="none" stroke="#B45309" stroke-width="2.2" stroke-linecap="round"/><text x="44" y="80" font-family="Inter, sans-serif" font-size="10.5" font-weight="700" fill="#92400E" text-anchor="middle">Timer Event</text></svg>'
      ),
      makeItem(
        'flowchart-bpmn',
        'data-object',
        'Data Object',
        '业务数据对象',
        92,
        96,
        ['bpmn', 'data', 'document', 'payload', '数据对象'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="92" height="96" viewBox="0 0 92 96"><path d="M22 10H56L70 24V72H22V10Z" fill="#F8FAFC" stroke="#475569" stroke-width="2" stroke-linejoin="round"/><path d="M56 10V24H70" fill="#E2E8F0" stroke="#475569" stroke-width="2" stroke-linejoin="round"/><path d="M30 38H62M30 48H62M30 58H50" stroke="#64748B" stroke-width="2" stroke-linecap="round"/><text x="46" y="88" font-family="Inter, sans-serif" font-size="10.5" font-weight="700" fill="#334155" text-anchor="middle">Data Object</text></svg>'
      ),
      makeItem(
        'flowchart-bpmn',
        'end-event',
        'End Event',
        '结束事件',
        84,
        84,
        ['bpmn', 'end', 'terminate', '结束'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="84" height="84" viewBox="0 0 84 84"><circle cx="42" cy="36" r="24" fill="#FEF2F2" stroke="#DC2626" stroke-width="4"/><rect x="34" y="28" width="16" height="16" rx="2" fill="#DC2626"/><text x="42" y="76" font-family="Inter, sans-serif" font-size="10.5" font-weight="700" fill="#991B1B" text-anchor="middle">End Event</text></svg>'
      ),
    ],
  },
  {
    id: 'ui-wireframe',
    title: '界面线框组件',
    description: '桌面浏览器窗口、移动端壳、表单输入卡、模态弹窗与导航栏线框原型模具',
    items: [
      makeItem(
        'ui-wireframe',
        'browser-window',
        'Browser Window',
        '浏览器窗口',
        240,
        160,
        ['browser', 'web', 'window', 'wireframe', '浏览器', '网页'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="240" height="160" viewBox="0 0 240 160"><rect x="3" y="3" width="234" height="154" rx="10" fill="#FFFFFF" stroke="#94A3B8" stroke-width="2"/><rect x="3" y="3" width="234" height="28" rx="10" fill="#F1F5F9" stroke="#94A3B8" stroke-width="1.5"/><circle cx="18" cy="17" r="4" fill="#FCA5A5"/><circle cx="30" cy="17" r="4" fill="#FCD34D"/><circle cx="42" cy="17" r="4" fill="#86EFAC"/><rect x="58" y="10" width="156" height="14" rx="7" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="1"/><rect x="18" y="44" width="64" height="96" rx="6" fill="#F8FAFC" stroke="#E2E8F0" stroke-width="1.5"/><rect x="94" y="44" width="128" height="42" rx="6" fill="#EFF6FF" stroke="#BFDBFE" stroke-width="1.5"/><rect x="94" y="96" width="60" height="44" rx="6" fill="#F8FAFC" stroke="#E2E8F0" stroke-width="1.5"/><rect x="162" y="96" width="60" height="44" rx="6" fill="#F8FAFC" stroke="#E2E8F0" stroke-width="1.5"/></svg>'
      ),
      makeItem(
        'ui-wireframe',
        'mobile-frame',
        'Mobile Frame',
        '移动端壳组件',
        128,
        220,
        ['mobile', 'phone', 'ios', 'android', '手机', '移动端'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="128" height="220" viewBox="0 0 128 220"><rect x="6" y="4" width="116" height="212" rx="20" fill="#FFFFFF" stroke="#475569" stroke-width="2.5"/><rect x="44" y="11" width="40" height="6" rx="3" fill="#CBD5E1"/><rect x="16" y="26" width="96" height="36" rx="6" fill="#EFF6FF" stroke="#BFDBFE" stroke-width="1.2"/><rect x="16" y="70" width="96" height="52" rx="6" fill="#F8FAFC" stroke="#E2E8F0" stroke-width="1.2"/><rect x="16" y="130" width="96" height="52" rx="6" fill="#F8FAFC" stroke="#E2E8F0" stroke-width="1.2"/><rect x="42" y="202" width="44" height="4" rx="2" fill="#94A3B8"/></svg>'
      ),
      makeItem(
        'ui-wireframe',
        'form-input-card',
        'Form Input Card',
        '表单输入卡片',
        200,
        148,
        ['form', 'input', 'login', '表单', '输入框'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="200" height="148" viewBox="0 0 200 148"><rect x="3" y="3" width="194" height="142" rx="10" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="2"/><text x="16" y="24" font-family="Inter, sans-serif" font-size="11" font-weight="700" fill="#0F172A">Form Input Card</text><rect x="16" y="36" width="168" height="24" rx="5" fill="#F8FAFC" stroke="#CBD5E1" stroke-width="1.4"/><rect x="16" y="70" width="168" height="24" rx="5" fill="#F8FAFC" stroke="#CBD5E1" stroke-width="1.4"/><rect x="116" y="108" width="68" height="24" rx="6" fill="#2563EB"/><text x="150" y="124" font-family="Inter, sans-serif" font-size="10" font-weight="700" fill="#FFFFFF" text-anchor="middle">Submit</text></svg>'
      ),
      makeItem(
        'ui-wireframe',
        'modal-dialog',
        'Modal Dialog',
        '模态弹窗组件',
        210,
        140,
        ['modal', 'dialog', 'popup', '弹窗', '对话框'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="210" height="140" viewBox="0 0 210 140"><rect x="4" y="4" width="202" height="132" rx="12" fill="#FFFFFF" stroke="#64748B" stroke-width="2"/><line x1="4" y1="34" x2="206" y2="34" stroke="#E2E8F0" stroke-width="1.5"/><text x="18" y="23" font-family="Inter, sans-serif" font-size="11" font-weight="700" fill="#0F172A">Confirm Action</text><path d="M18 52H176M18 68H148" stroke="#94A3B8" stroke-width="4" stroke-linecap="round"/><rect x="86" y="98" width="50" height="24" rx="6" fill="#F1F5F9" stroke="#CBD5E1"/><rect x="144" y="98" width="50" height="24" rx="6" fill="#2563EB"/></svg>'
      ),
      makeItem(
        'ui-wireframe',
        'chart-placeholder',
        'Chart Placeholder',
        '图表占位卡片',
        200,
        136,
        ['chart', 'analytics', 'kpi', '图表', '看板'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="200" height="136" viewBox="0 0 200 136"><rect x="3" y="3" width="194" height="130" rx="10" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="2"/><text x="16" y="24" font-family="Inter, sans-serif" font-size="11" font-weight="700" fill="#334155">KPI Metric Widget</text><rect x="24" y="76" width="22" height="38" rx="3" fill="#BFDBFE"/><rect x="58" y="56" width="22" height="58" rx="3" fill="#60A5FA"/><rect x="92" y="42" width="22" height="72" rx="3" fill="#2563EB"/><rect x="126" y="64" width="22" height="50" rx="3" fill="#93C5FD"/><path d="M24 68L69 48L103 36L164 52" fill="none" stroke="#7C3AED" stroke-width="2.2" stroke-linecap="round"/></svg>'
      ),
      makeItem(
        'ui-wireframe',
        'navigation-bar',
        'Navigation Bar',
        '顶部导航栏',
        260,
        52,
        ['nav', 'navbar', 'header', 'menu', '导航栏'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="260" height="52" viewBox="0 0 260 52"><rect x="2" y="2" width="256" height="48" rx="10" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="2"/><circle cx="24" cy="26" r="9" fill="#2563EB"/><rect x="46" y="21" width="34" height="10" rx="5" fill="#334155"/><rect x="92" y="22" width="28" height="8" rx="4" fill="#94A3B8"/><rect x="128" y="22" width="28" height="8" rx="4" fill="#94A3B8"/><rect x="164" y="22" width="28" height="8" rx="4" fill="#94A3B8"/><circle cx="236" cy="26" r="10" fill="#E2E8F0" stroke="#94A3B8" stroke-width="1.4"/></svg>'
      ),
    ],
  },
  {
    id: 'status-badges',
    title: '协作与状态徽章',
    description: '产研评审阻塞项、已通过、评审中、风险标记、里程碑与疑问标注贴纸',
    items: [
      makeItem(
        'status-badges',
        'p0-blocker',
        'P0 Blocker',
        'P0 阻塞项',
        124,
        40,
        ['p0', 'blocker', 'urgent', '阻塞', '紧急'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="124" height="40" viewBox="0 0 124 40"><rect x="2" y="2" width="120" height="36" rx="18" fill="#FEF2F2" stroke="#DC2626" stroke-width="2"/><circle cx="22" cy="20" r="8" fill="#DC2626"/><path d="M22 15V21M22 24.5V25" stroke="#FFFFFF" stroke-width="2" stroke-linecap="round"/><text x="72" y="24" font-family="Inter, sans-serif" font-size="12" font-weight="800" fill="#991B1B" text-anchor="middle">P0 Blocker</text></svg>'
      ),
      makeItem(
        'status-badges',
        'approved',
        'Approved',
        '评审已通过',
        124,
        40,
        ['approved', 'pass', 'done', '通过', '已确认'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="124" height="40" viewBox="0 0 124 40"><rect x="2" y="2" width="120" height="36" rx="18" fill="#ECFDF5" stroke="#10B981" stroke-width="2"/><circle cx="22" cy="20" r="8" fill="#10B981"/><path d="M18 20.2L21 23.2L26.5 17.5" fill="none" stroke="#FFFFFF" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/><text x="72" y="24" font-family="Inter, sans-serif" font-size="12" font-weight="800" fill="#065F46" text-anchor="middle">Approved</text></svg>'
      ),
      makeItem(
        'status-badges',
        'in-review',
        'In Review',
        '方案评审中',
        124,
        40,
        ['review', 'wip', 'pending', '评审中', '进行中'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="124" height="40" viewBox="0 0 124 40"><rect x="2" y="2" width="120" height="36" rx="18" fill="#EFF6FF" stroke="#2563EB" stroke-width="2"/><circle cx="22" cy="20" r="8" fill="#2563EB"/><path d="M22 16V20L25 22" fill="none" stroke="#FFFFFF" stroke-width="2" stroke-linecap="round"/><text x="72" y="24" font-family="Inter, sans-serif" font-size="12" font-weight="800" fill="#1E40AF" text-anchor="middle">In Review</text></svg>'
      ),
      makeItem(
        'status-badges',
        'risk-flag',
        'Risk Flag',
        '风险预警',
        120,
        40,
        ['risk', 'flag', 'warning', '风险', '预警'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="120" height="40" viewBox="0 0 120 40"><rect x="2" y="2" width="116" height="36" rx="18" fill="#FFFBEB" stroke="#D97706" stroke-width="2"/><path d="M19 12V28M19 13H29L26.5 17L29 21H19" fill="#F59E0B" stroke="#B45309" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><text x="70" y="24" font-family="Inter, sans-serif" font-size="12" font-weight="800" fill="#92400E" text-anchor="middle">Risk Flag</text></svg>'
      ),
      makeItem(
        'status-badges',
        'milestone',
        'Milestone',
        '关键里程碑',
        124,
        40,
        ['milestone', 'release', 'goal', '里程碑', '节点'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="124" height="40" viewBox="0 0 124 40"><rect x="2" y="2" width="120" height="36" rx="18" fill="#F5F3FF" stroke="#7C3AED" stroke-width="2"/><polygon points="22,12 29,20 22,28 15,20" fill="#7C3AED"/><text x="73" y="24" font-family="Inter, sans-serif" font-size="12" font-weight="800" fill="#5B21B6" text-anchor="middle">Milestone</text></svg>'
      ),
      makeItem(
        'status-badges',
        'question',
        'Question',
        '待确认问题',
        120,
        40,
        ['question', 'tbd', 'discuss', '问题', '待定'],
        '<svg xmlns="http://www.w3.org/2000/svg" width="120" height="40" viewBox="0 0 120 40"><rect x="2" y="2" width="116" height="36" rx="18" fill="#ECFEFF" stroke="#0891B2" stroke-width="2"/><circle cx="22" cy="20" r="8" fill="#0891B2"/><text x="22" y="24" font-family="Inter, sans-serif" font-size="11" font-weight="800" fill="#FFFFFF" text-anchor="middle">?</text><text x="71" y="24" font-family="Inter, sans-serif" font-size="12" font-weight="800" fill="#155E75" text-anchor="middle">Question</text></svg>'
      ),
    ],
  },
];

export function getBoardResourceItem(
  uriOrPackId: string,
  explicitItemId?: string
): IBoardResourceStencilItem | undefined {
  let packId = uriOrPackId;
  let itemId = explicitItemId;

  if (!itemId) {
    const parsed = parseBoardResourceUri(uriOrPackId);
    if (parsed) {
      packId = parsed.packId;
      itemId = parsed.itemId;
    } else if (uriOrPackId.includes('/')) {
      const [p, i] = uriOrPackId.split('/');
      packId = p;
      itemId = i;
    }
  }

  if (!packId || !itemId) return undefined;
  const pack = BOARD_RESOURCE_STENCIL_PACKS.find((p) => p.id === packId);
  return pack?.items.find((item) => item.id === itemId);
}

export function resolveBoardResourceDataUri(uriOrSrc: string): string {
  if (!uriOrSrc) return '';
  if (uriOrSrc.startsWith('#resource=')) {
    const item = getBoardResourceItem(uriOrSrc);
    if (item) {
      return `data:image/svg+xml;utf8,${encodeURIComponent(item.svg)}`;
    }
  }
  return uriOrSrc;
}

export function searchBoardResourceStencils(
  query?: string,
  packId?: BoardResourcePackId | 'all' | string
): IBoardResourceStencilItem[] {
  const normalizedQuery = (query ?? '').trim().toLowerCase();
  const packs =
    packId && packId !== 'all'
      ? BOARD_RESOURCE_STENCIL_PACKS.filter((p) => p.id === packId)
      : BOARD_RESOURCE_STENCIL_PACKS;

  const allItems = packs.flatMap((p) => p.items);
  if (!normalizedQuery) return allItems;

  return allItems.filter(
    (item) =>
      item.name.toLowerCase().includes(normalizedQuery) ||
      item.titleZh.toLowerCase().includes(normalizedQuery) ||
      item.id.toLowerCase().includes(normalizedQuery) ||
      item.keywords.some((kw) => kw.toLowerCase().includes(normalizedQuery))
  );
}

export function instantiateBoardElementFromResource(
  resourceUri: string,
  options?: Partial<IBoardImageElement> & {
    x?: number;
    y?: number;
    width?: number;
    height?: number;
    id?: string;
    frameId?: string;
  }
): IBoardImageElement {
  const item = getBoardResourceItem(resourceUri);
  if (!item) {
    throw new Error(`[UniverBoards] Unknown board resource URI: ${resourceUri}`);
  }

  const canonicalUri = item.uri;
  const dataUri = `data:image/svg+xml;utf8,${encodeURIComponent(item.svg)}`;

  return {
    id: options?.id || `res-${item.id}-${generateRandomId(5)}`,
    type: 'image',
    src: dataUri,
    resourceUri: canonicalUri,
    caption: options?.caption ?? `${item.titleZh} (${item.name})`,
    fit: options?.fit ?? 'contain',
    x: typeof options?.x === 'number' ? options.x : 160,
    y: typeof options?.y === 'number' ? options.y : 140,
    width: typeof options?.width === 'number' ? options.width : item.defaultWidth,
    height: typeof options?.height === 'number' ? options.height : item.defaultHeight,
    ...(options?.frameId ? { frameId: options.frameId } : {}),
    ...(options?.rotation !== undefined ? { rotation: options.rotation } : {}),
    ...(options?.locked !== undefined ? { locked: options.locked } : {}),
    ...(options?.opacity !== undefined ? { opacity: options.opacity } : {}),
    metadata: {
      ...(options?.metadata ?? {}),
      resourceUri: canonicalUri,
      packId: item.packId,
      itemId: item.id,
    },
  };
}

// ============================================================================
// 5 COMPLETE MULTI-FRAME WHOLE-BOARD SCENE TEMPLATES
// ============================================================================

function packElementsIntoBoard(
  name: string,
  elementsList: IBoardElement[],
  partial?: Partial<IBoardUnitData>
): IBoardUnitData {
  const elements: Record<string, IBoardElement> = {};
  const elementOrder: string[] = [];
  const frameOrder: string[] = [];

  for (const el of elementsList) {
    elements[el.id] = el;
    elementOrder.push(el.id);
    if (el.type === 'frame') {
      frameOrder.push(el.id);
    }
  }

  return createDefaultBoardUnitData({
    name,
    viewport: { panX: 40, panY: 36, zoom: 0.68 },
    gridStyle: 'dots',
    backgroundColor: '#F8FAFC',
    snapToGrid: true,
    elements,
    elementOrder,
    frameOrder,
    ...partial,
  });
}

function buildSystemArchitectureTemplate(partial?: Partial<IBoardUnitData>): IBoardUnitData {
  const clientEl = instantiateBoardElementFromResource('#resource=cloud-arch/client-app', {
    id: 'tpl-arch-client',
    x: 96,
    y: 195,
    frameId: 'tpl-frame-ingress',
  });
  const lbEl = instantiateBoardElementFromResource('#resource=cloud-arch/load-balancer', {
    id: 'tpl-arch-lb',
    x: 280,
    y: 195,
    frameId: 'tpl-frame-ingress',
  });
  const gwEl = instantiateBoardElementFromResource('#resource=cloud-arch/api-gateway', {
    id: 'tpl-arch-gw',
    x: 468,
    y: 195,
    frameId: 'tpl-frame-ingress',
  });

  const svcOrder = instantiateBoardElementFromResource('#resource=cloud-arch/microservice', {
    id: 'tpl-arch-svc-order',
    caption: '交易核心服务',
    x: 740,
    y: 130,
    frameId: 'tpl-frame-domain',
  });
  const mqEl = instantiateBoardElementFromResource('#resource=cloud-arch/message-queue', {
    id: 'tpl-arch-mq',
    x: 736,
    y: 280,
    frameId: 'tpl-frame-domain',
  });
  const cacheEl = instantiateBoardElementFromResource('#resource=cloud-arch/cache-cluster', {
    id: 'tpl-arch-cache',
    x: 960,
    y: 130,
    frameId: 'tpl-frame-domain',
  });
  const dbEl = instantiateBoardElementFromResource('#resource=cloud-arch/relational-db', {
    id: 'tpl-arch-db',
    x: 960,
    y: 280,
    frameId: 'tpl-frame-domain',
  });

  const items: IBoardElement[] = [
    {
      id: 'tpl-frame-ingress',
      type: 'frame',
      title: '01 · 接入层与流量网关拓扑',
      x: 60,
      y: 60,
      width: 580,
      height: 380,
      backgroundColor: '#FFFFFF',
      borderColor: '#93C5FD',
    },
    {
      id: 'tpl-frame-domain',
      type: 'frame',
      title: '02 · 核心领域微服务与数据底座',
      x: 690,
      y: 60,
      width: 460,
      height: 380,
      backgroundColor: '#FFFFFF',
      borderColor: '#86EFAC',
    },
    {
      id: 'tpl-frame-sla',
      type: 'frame',
      title: '03 · 容量规划模型与可用性 SLA 指标',
      x: 60,
      y: 490,
      width: 1090,
      height: 260,
      backgroundColor: '#FFFFFF',
      borderColor: '#C4B5FD',
    },
    clientEl,
    lbEl,
    gwEl,
    svcOrder,
    mqEl,
    cacheEl,
    dbEl,
    {
      id: 'tpl-arch-c1',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'tpl-arch-client', port: 'right' },
      to: { elementId: 'tpl-arch-lb', port: 'left' },
      label: 'TLS 1.3',
      stroke: '#2563EB',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 224,
      y: 243,
      width: 56,
      height: 2,
      frameId: 'tpl-frame-ingress',
    },
    {
      id: 'tpl-arch-c2',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'tpl-arch-lb', port: 'right' },
      to: { elementId: 'tpl-arch-gw', port: 'left' },
      label: 'HTTP/2',
      stroke: '#4F46E5',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 408,
      y: 243,
      width: 60,
      height: 2,
      frameId: 'tpl-frame-ingress',
    },
    {
      id: 'tpl-arch-c3',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'tpl-arch-gw', port: 'right' },
      to: { elementId: 'tpl-arch-svc-order', port: 'left' },
      label: 'gRPC',
      stroke: '#16A34A',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 596,
      y: 178,
      width: 144,
      height: 65,
    },
    {
      id: 'tpl-arch-c4',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'tpl-arch-svc-order', port: 'right' },
      to: { elementId: 'tpl-arch-cache', port: 'left' },
      label: '热点读写',
      stroke: '#DC2626',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 868,
      y: 178,
      width: 92,
      height: 2,
      frameId: 'tpl-frame-domain',
    },
    {
      id: 'tpl-arch-c5',
      type: 'connector',
      routeType: 'orthogonal',
      from: { elementId: 'tpl-arch-mq', port: 'right' },
      to: { elementId: 'tpl-arch-db', port: 'left' },
      label: '异步落库',
      stroke: '#0891B2',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 872,
      y: 328,
      width: 88,
      height: 2,
      frameId: 'tpl-frame-domain',
    },
    {
      id: 'tpl-arch-latex',
      type: 'latex',
      latex: 'QPS_{peak} = \\frac{DAU \\times k}{86400} \\approx 45000',
      displayMode: true,
      fontSize: 18,
      color: '#1E293B',
      backgroundColor: '#F8FAFC',
      borderColor: '#CBD5E1',
      x: 96,
      y: 555,
      width: 380,
      height: 110,
      frameId: 'tpl-frame-sla',
    },
    {
      id: 'tpl-arch-table',
      type: 'table',
      title: '核心链路可用性与容量水位基线',
      headers: ['层级组件', '峰值 QPS', '目标延迟', '多活容灾 SLA'],
      rows: [
        ['API 网关集群', '60,000', 'P99 < 15ms', '99.99%'],
        ['交易微服务', '45,000', 'P99 < 45ms', '99.95%'],
        ['分布式主从库', '18,000', 'P99 < 20ms', '99.99%'],
      ],
      headerFill: '#EFF6FF',
      borderColor: '#CBD5E1',
      x: 520,
      y: 545,
      width: 590,
      height: 165,
      frameId: 'tpl-frame-sla',
    },
  ];

  return packElementsIntoBoard('系统架构设计', items, partial);
}

function buildSprintRetroTemplate(partial?: Partial<IBoardUnitData>): IBoardUnitData {
  const badgeDone = instantiateBoardElementFromResource('#resource=status-badges/approved', {
    id: 'retro-badge-good',
    x: 260,
    y: 112,
    frameId: 'retro-frame-good',
  });
  const badgeRisk = instantiateBoardElementFromResource('#resource=status-badges/risk-flag', {
    id: 'retro-badge-improve',
    x: 680,
    y: 112,
    frameId: 'retro-frame-improve',
  });
  const badgeP0 = instantiateBoardElementFromResource('#resource=status-badges/p0-blocker', {
    id: 'retro-badge-action',
    x: 1100,
    y: 112,
    frameId: 'retro-frame-action',
  });

  const items: IBoardElement[] = [
    {
      id: 'retro-frame-good',
      type: 'frame',
      title: '01 · 做得好 (Went Well)',
      x: 60,
      y: 60,
      width: 380,
      height: 480,
      backgroundColor: '#F0FDF4',
      borderColor: '#86EFAC',
    },
    {
      id: 'retro-frame-improve',
      type: 'frame',
      title: '02 · 待改进 (To Improve)',
      x: 480,
      y: 60,
      width: 380,
      height: 480,
      backgroundColor: '#FEFCE8',
      borderColor: '#FDE047',
    },
    {
      id: 'retro-frame-action',
      type: 'frame',
      title: '03 · 行动项 (Action Items)',
      x: 900,
      y: 60,
      width: 380,
      height: 480,
      backgroundColor: '#EFF6FF',
      borderColor: '#93C5FD',
    },
    badgeDone,
    badgeRisk,
    badgeP0,
    {
      id: 'retro-sticky-g1',
      type: 'sticky',
      text: '自动化回归流水线提速 40%，发版零回滚',
      color: 'green',
      author: '研发组',
      votes: ['u1', 'u2', 'u3'],
      x: 96,
      y: 176,
      width: 150,
      height: 140,
      frameId: 'retro-frame-good',
    },
    {
      id: 'retro-sticky-g2',
      type: 'sticky',
      text: '前后端联调契约文档提前冻结，沟通顺畅',
      color: 'mint',
      author: '前端组',
      votes: ['u1', 'u4'],
      x: 262,
      y: 176,
      width: 150,
      height: 140,
      frameId: 'retro-frame-good',
    },
    {
      id: 'retro-sticky-i1',
      type: 'sticky',
      text: '周三临时插入需求导致排期局部挤压',
      color: 'yellow',
      author: '产品组',
      votes: ['u2', 'u3'],
      x: 516,
      y: 176,
      width: 150,
      height: 140,
      frameId: 'retro-frame-improve',
    },
    {
      id: 'retro-sticky-i2',
      type: 'sticky',
      text: '预发环境测试数据初始化脚本偶发超时',
      color: 'orange',
      author: '测试组',
      votes: ['u1'],
      x: 682,
      y: 176,
      width: 150,
      height: 140,
      frameId: 'retro-frame-improve',
    },
    {
      id: 'retro-sticky-a1',
      type: 'sticky',
      text: '建立 Sprint 变更缓冲池机制，锁定核心范围',
      color: 'blue',
      author: '敏捷教练',
      votes: ['u1', 'u2', 'u3', 'u4'],
      x: 936,
      y: 176,
      width: 308,
      height: 120,
      frameId: 'retro-frame-action',
    },
    {
      id: 'retro-chart-burn',
      type: 'chart',
      chartType: 'column',
      title: '近四期迭代故事点达成率',
      categories: ['S21', 'S22', 'S23', 'S24'],
      series: [
        { name: '计划', values: [36, 40, 42, 45], color: '#93C5FD' },
        { name: '完成', values: [35, 39, 44, 46], color: '#2563EB' },
      ],
      x: 936,
      y: 320,
      width: 308,
      height: 190,
      frameId: 'retro-frame-action',
    },
  ];

  return packElementsIntoBoard('敏捷迭代复盘', items, partial);
}

function buildUserStoryMapTemplate(partial?: Partial<IBoardUnitData>): IBoardUnitData {
  const items: IBoardElement[] = [
    {
      id: 'usm-frame-backbone',
      type: 'frame',
      title: '01 · 用户旅程主干 (User Journey Backbone)',
      x: 60,
      y: 60,
      width: 1080,
      height: 250,
      backgroundColor: '#FFFFFF',
      borderColor: '#93C5FD',
    },
    {
      id: 'usm-frame-releases',
      type: 'frame',
      title: '02 · MVP 与后续版本故事切片 (Release Slices)',
      x: 60,
      y: 350,
      width: 1080,
      height: 430,
      backgroundColor: '#FFFFFF',
      borderColor: '#C4B5FD',
    },
    {
      id: 'usm-step-1',
      type: 'shape',
      shapeType: 'roundRect',
      text: '1. 搜索与发现商品',
      fill: '#EFF6FF',
      stroke: '#2563EB',
      strokeWidth: 2,
      textColor: '#1E3A8A',
      x: 110,
      y: 145,
      width: 210,
      height: 64,
      frameId: 'usm-frame-backbone',
    },
    {
      id: 'usm-step-2',
      type: 'shape',
      shapeType: 'roundRect',
      text: '2. 规格比选与加购',
      fill: '#EFF6FF',
      stroke: '#2563EB',
      strokeWidth: 2,
      textColor: '#1E3A8A',
      x: 380,
      y: 145,
      width: 210,
      height: 64,
      frameId: 'usm-frame-backbone',
    },
    {
      id: 'usm-step-3',
      type: 'shape',
      shapeType: 'roundRect',
      text: '3. 优惠结算与支付',
      fill: '#EFF6FF',
      stroke: '#2563EB',
      strokeWidth: 2,
      textColor: '#1E3A8A',
      x: 650,
      y: 145,
      width: 210,
      height: 64,
      frameId: 'usm-frame-backbone',
    },
    {
      id: 'usm-step-4',
      type: 'shape',
      shapeType: 'roundRect',
      text: '4. 履约追踪与评价',
      fill: '#EFF6FF',
      stroke: '#2563EB',
      strokeWidth: 2,
      textColor: '#1E3A8A',
      x: 900,
      y: 145,
      width: 200,
      height: 64,
      frameId: 'usm-frame-backbone',
    },
    {
      id: 'usm-swimlane-slices',
      type: 'swimlane',
      title: '产品发布切片规划泳道',
      orientation: 'horizontal',
      lanes: [
        { id: 'slice-mvp', title: 'MVP 首发闭环', size: 170, color: '#ECFDF5' },
        { id: 'slice-v2', title: 'V1.1 体验增强', size: 170, color: '#F5F3FF' },
      ],
      backgroundColor: '#FFFFFF',
      borderColor: '#94A3B8',
      headerSize: 38,
      x: 90,
      y: 405,
      width: 1020,
      height: 345,
      frameId: 'usm-frame-releases',
    },
    {
      id: 'usm-story-1',
      type: 'sticky',
      text: '关键词检索与类目筛选列表',
      color: 'green',
      votes: ['u1', 'u2'],
      x: 230,
      y: 460,
      width: 175,
      height: 112,
      frameId: 'usm-frame-releases',
    },
    {
      id: 'usm-story-2',
      type: 'sticky',
      text: '购物车库存实时校验与合并',
      color: 'green',
      votes: ['u1'],
      x: 440,
      y: 460,
      width: 175,
      height: 112,
      frameId: 'usm-frame-releases',
    },
    {
      id: 'usm-story-3',
      type: 'sticky',
      text: '主流快捷支付渠道一键收银',
      color: 'green',
      votes: ['u1', 'u2', 'u3'],
      x: 660,
      y: 460,
      width: 175,
      height: 112,
      frameId: 'usm-frame-releases',
    },
    {
      id: 'usm-story-4',
      type: 'sticky',
      text: '个性化智能猜你喜欢推荐流',
      color: 'purple',
      votes: [],
      x: 230,
      y: 620,
      width: 175,
      height: 112,
      frameId: 'usm-frame-releases',
    },
    {
      id: 'usm-story-5',
      type: 'sticky',
      text: '跨店满减券包最优自动组合',
      color: 'purple',
      votes: ['u2'],
      x: 660,
      y: 620,
      width: 175,
      height: 112,
      frameId: 'usm-frame-releases',
    },
  ];

  return packElementsIntoBoard('用户故事地图', items, partial);
}

function buildBusinessModelCanvasTemplate(partial?: Partial<IBoardUnitData>): IBoardUnitData {
  const blockDefs = [
    { id: 'bmc-kp', title: '1. 关键合作伙伴 (Key Partners)', x: 84, y: 120, w: 205, h: 320, color: 'blue', note: '云基础设施厂商、支付清算通道与行业生态集成商' },
    { id: 'bmc-ka', title: '2. 关键业务 (Key Activities)', x: 300, y: 120, w: 205, h: 154, color: 'mint', note: '核心协同引擎研发、企业级安全合规交付' },
    { id: 'bmc-kr', title: '3. 核心资源 (Key Resources)', x: 300, y: 286, w: 205, h: 154, color: 'mint', note: '自研高性能渲染内核与行业场景模板库' },
    { id: 'bmc-vp', title: '4. 价值主张 (Value Propositions)', x: 516, y: 120, w: 220, h: 320, color: 'yellow', note: '文档、表格、白板一体化实时产研共创底座' },
    { id: 'bmc-cr', title: '5. 客户关系 (Customer Relationships)', x: 748, y: 120, w: 205, h: 154, color: 'purple', note: '专属客户成功顾问与开发者社区共建' },
    { id: 'bmc-ch', title: '6. 渠道通路 (Channels)', x: 748, y: 286, w: 205, h: 154, color: 'purple', note: 'SaaS 在线订阅、私有化镜像交付与生态市场' },
    { id: 'bmc-cs', title: '7. 客户细分 (Customer Segments)', x: 964, y: 120, w: 205, h: 320, color: 'green', note: '中大型产研技术团队、金融机构与数字化政企' },
  ] as const;

  const items: IBoardElement[] = [
    {
      id: 'bmc-frame-grid',
      type: 'frame',
      title: '01 · 商业模式九宫格主画布 (Business Model Canvas)',
      x: 60,
      y: 60,
      width: 1135,
      height: 410,
      backgroundColor: '#FFFFFF',
      borderColor: '#93C5FD',
    },
    {
      id: 'bmc-frame-finance',
      type: 'frame',
      title: '02 · 成本结构与收入来源测算 (Cost & Revenue Streams)',
      x: 60,
      y: 500,
      width: 1135,
      height: 250,
      backgroundColor: '#FFFFFF',
      borderColor: '#86EFAC',
    },
  ];

  for (const b of blockDefs) {
    items.push({
      id: b.id,
      type: 'shape',
      shapeType: 'rect',
      text: `${b.title}\n\n${b.note}`,
      fill: '#F8FAFC',
      stroke: '#CBD5E1',
      strokeWidth: 1.6,
      textColor: '#1E293B',
      fontSize: 12,
      x: b.x,
      y: b.y,
      width: b.w,
      height: b.h,
      frameId: 'bmc-frame-grid',
    });
  }

  items.push(
    {
      id: 'bmc-cost',
      type: 'sticky',
      text: '8. 成本结构：核心研发人力、云原生算力集群与企业级驻场支持成本',
      color: 'orange',
      votes: [],
      x: 90,
      y: 560,
      width: 510,
      height: 155,
      frameId: 'bmc-frame-finance',
    },
    {
      id: 'bmc-revenue',
      type: 'sticky',
      text: '9. 收入来源：按席位年度 SaaS 订阅费 + 企业私有化买断授权与增购包',
      color: 'green',
      votes: ['u1', 'u2'],
      x: 645,
      y: 560,
      width: 515,
      height: 155,
      frameId: 'bmc-frame-finance',
    }
  );

  return packElementsIntoBoard('商业模式九宫格画布', items, partial);
}

function buildIncidentFishboneTemplate(partial?: Partial<IBoardUnitData>): IBoardUnitData {
  const blockerBadge = instantiateBoardElementFromResource('#resource=status-badges/p0-blocker', {
    id: 'rca-badge-p0',
    x: 880,
    y: 235,
    frameId: 'rca-frame-fishbone',
  });

  const items: IBoardElement[] = [
    {
      id: 'rca-frame-fishbone',
      type: 'frame',
      title: '01 · 故障鱼骨图根因分析 (Fishbone Root Cause Analysis)',
      x: 60,
      y: 60,
      width: 980,
      height: 420,
      backgroundColor: '#FFFFFF',
      borderColor: '#FCA5A5',
    },
    {
      id: 'rca-frame-remediation',
      type: 'frame',
      title: '02 · 故障时间线与永久改进闭环 (Timeline & CAPA)',
      x: 60,
      y: 520,
      width: 980,
      height: 260,
      backgroundColor: '#FFFFFF',
      borderColor: '#93C5FD',
    },
    {
      id: 'rca-head',
      type: 'shape',
      shapeType: 'hexagon',
      text: '支付回调延迟升高\n(14:05 - 14:22)',
      fill: '#FEF2F2',
      stroke: '#DC2626',
      strokeWidth: 2.2,
      textColor: '#7F1D1D',
      x: 790,
      y: 285,
      width: 210,
      height: 76,
      frameId: 'rca-frame-fishbone',
    },
    blockerBadge,
    {
      id: 'rca-bone-code',
      type: 'shape',
      shapeType: 'roundRect',
      text: '代码变更：批量对账未分页',
      fill: '#EFF6FF',
      stroke: '#2563EB',
      strokeWidth: 1.8,
      textColor: '#1E3A8A',
      x: 140,
      y: 135,
      width: 210,
      height: 54,
      frameId: 'rca-frame-fishbone',
    },
    {
      id: 'rca-bone-db',
      type: 'shape',
      shapeType: 'roundRect',
      text: '数据库：联合索引缺失触发全表扫',
      fill: '#FFF7ED',
      stroke: '#EA580C',
      strokeWidth: 1.8,
      textColor: '#7C2D12',
      x: 430,
      y: 135,
      width: 230,
      height: 54,
      frameId: 'rca-frame-fishbone',
    },
    {
      id: 'rca-bone-infra',
      type: 'shape',
      shapeType: 'roundRect',
      text: '容量隔离：异步任务与核心交易共库',
      fill: '#F5F3FF',
      stroke: '#7C3AED',
      strokeWidth: 1.8,
      textColor: '#4C1D95',
      x: 140,
      y: 380,
      width: 230,
      height: 54,
      frameId: 'rca-frame-fishbone',
    },
    {
      id: 'rca-bone-alert',
      type: 'shape',
      shapeType: 'roundRect',
      text: '可观测性：慢 SQL 阈值告警滞后 5m',
      fill: '#ECFDF5',
      stroke: '#059669',
      strokeWidth: 1.8,
      textColor: '#064E3B',
      x: 440,
      y: 380,
      width: 230,
      height: 54,
      frameId: 'rca-frame-fishbone',
    },
    {
      id: 'rca-conn-1',
      type: 'connector',
      routeType: 'straight',
      from: { elementId: 'rca-bone-code', port: 'bottom' },
      to: { elementId: 'rca-head', port: 'left' },
      stroke: '#475569',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 245,
      y: 189,
      width: 545,
      height: 134,
      frameId: 'rca-frame-fishbone',
    },
    {
      id: 'rca-conn-2',
      type: 'connector',
      routeType: 'straight',
      from: { elementId: 'rca-bone-db', port: 'bottom' },
      to: { elementId: 'rca-head', port: 'left' },
      stroke: '#EA580C',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 545,
      y: 189,
      width: 245,
      height: 134,
      frameId: 'rca-frame-fishbone',
    },
    {
      id: 'rca-conn-3',
      type: 'connector',
      routeType: 'straight',
      from: { elementId: 'rca-bone-infra', port: 'top' },
      to: { elementId: 'rca-head', port: 'left' },
      stroke: '#7C3AED',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 255,
      y: 323,
      width: 535,
      height: 57,
      frameId: 'rca-frame-fishbone',
    },
    {
      id: 'rca-conn-4',
      type: 'connector',
      routeType: 'straight',
      from: { elementId: 'rca-bone-alert', port: 'top' },
      to: { elementId: 'rca-head', port: 'left' },
      stroke: '#059669',
      strokeWidth: 2,
      endMarker: 'arrow',
      x: 555,
      y: 323,
      width: 235,
      height: 57,
      frameId: 'rca-frame-fishbone',
    },
    {
      id: 'rca-capa-table',
      type: 'table',
      title: '故障改进项闭环跟踪表 (CAPA)',
      headers: ['改进措施', '优先级', '责任团队', '截止日期'],
      rows: [
        ['对账任务迁移至只读从库并强制游标分页', 'P0', '账务研发组', '本周五'],
        ['CI 流水线新增慢 SQL 执行计划自动门禁', 'P1', 'DBA 平台组', '下周三'],
        ['核心接口 P99 延迟秒级动态基线告警', 'P1', 'SRE 稳定性组', '下周五'],
      ],
      headerFill: '#FEF2F2',
      borderColor: '#CBD5E1',
      x: 96,
      y: 575,
      width: 900,
      height: 175,
      frameId: 'rca-frame-remediation',
    },
  ];

  return packElementsIntoBoard('故障根因分析画布', items, partial);
}

export const BOARD_SCENE_TEMPLATES: readonly IBoardSceneTemplateMeta[] = [
  {
    id: 'system-architecture',
    title: '系统架构设计',
    category: '产研架构',
    description: '包含接入网关、领域微服务、数据底座与容量公式 SLA 规划的三画框架构蓝图',
    frameCount: 3,
    build: buildSystemArchitectureTemplate,
  },
  {
    id: 'sprint-retro',
    title: '敏捷迭代复盘',
    category: '敏捷工作坊',
    description: '包含「做得好 / 待改进 / 行动项」三画框共创便签池与迭代速率对比图',
    frameCount: 3,
    build: buildSprintRetroTemplate,
  },
  {
    id: 'user-story-map',
    title: '用户故事地图',
    category: '产品规划',
    description: '包含用户旅程主干画框与 MVP / V1.1 跨期发布切片泳道画框',
    frameCount: 2,
    build: buildUserStoryMapTemplate,
  },
  {
    id: 'business-model-canvas',
    title: '商业模式九宫格画布',
    category: '战略商业',
    description: '覆盖价值主张、客户细分、渠道关系、核心资源与成本收入测算九大模块',
    frameCount: 2,
    build: buildBusinessModelCanvasTemplate,
  },
  {
    id: 'incident-fishbone',
    title: '故障根因分析画布',
    category: '稳定性复盘',
    description: '包含鱼骨图多维根因拆解画框与 CAPA 改进项闭环跟踪表画框',
    frameCount: 2,
    build: buildIncidentFishboneTemplate,
  },
];

export function createBoardFromTemplate(
  templateId: BoardSceneTemplateId | string,
  partial?: Partial<IBoardUnitData>
): IBoardUnitData {
  const tpl = BOARD_SCENE_TEMPLATES.find((item) => item.id === templateId);
  if (!tpl) {
    throw new Error(`[UniverBoards] Unknown board scene template: ${templateId}`);
  }
  return tpl.build(partial);
}
