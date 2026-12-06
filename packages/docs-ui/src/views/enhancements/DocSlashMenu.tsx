import {
  DataStreamTreeTokenType,
  type DocumentDataModel,
  ICommandService,
  IUniverInstanceService,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { DocSelectionManagerService } from '@univerjs/docs';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  ConvertTextToTableCommand,
  InsertDocBlockquoteCommand,
  InsertDocCalloutCommand,
  InsertDocChartCommand,
  InsertDocCodeBlockCommand,
  InsertDocFootnoteCommand,
  InsertDocListCommand,
  InsertDocMiniSheetCommand,
  InsertDocSdtCommand,
  InsertDocSmartArtCommand,
  InsertDocTableOfContentsCommand,
  InsertHorizontalDividerCommand,
  ReplaceDocUnitSnapshotCommand,
  SetDocParagraphHeadingCommand,
  spliceDocumentBodySpan,
} from '@yudaocode/univer-docs';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import { IDocsUIFeatureService } from '../../services/docs-ui-feature.service';

export interface ISlashCommandItem {
  id: string;
  badge: string;
  label: string;
  desc: string;
  keywords: string;
  action: () => void;
}

export interface IDocSlashMenuProps {
  open: boolean;
  anchorPos?: { x: number; y: number } | null;
  stripLeadingSlashOnExecute?: boolean;
  onClose: () => void;
}

export const DocSlashMenu: React.FC<IDocSlashMenuProps> = ({
  open,
  anchorPos,
  stripLeadingSlashOnExecute,
  onClose,
}) => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionManagerService = useDependency(DocSelectionManagerService);
  const featureService = useDependency(IDocsUIFeatureService);

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    false,
    [instanceService]
  );

  const [query, setQuery] = useState('');
  const [activeIndex, setActiveIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (open) {
      setQuery('');
      setActiveIndex(0);
      const timer = setTimeout(() => inputRef.current?.focus(), 20);
      return () => clearTimeout(timer);
    }
    return undefined;
  }, [open]);

  const stripLeadingSlashIfPresent = () => {
    if (!stripLeadingSlashOnExecute || !unit) return;
    const snap = unit.getSnapshot();
    const body = snap.body;
    if (!body?.paragraphs?.length) return;
    let curOff = Math.max(0, body.dataStream.length - 2);
    try {
      const activeRange = selectionManagerService.getActiveTextRange();
      if (activeRange && typeof activeRange.startOffset === 'number') {
        curOff = activeRange.startOffset;
      }
    } catch {
      // Headless fallback
    }
    const sortedParas = [...body.paragraphs].sort((a, b) => a.startIndex - b.startIndex);
    const pIdx = sortedParas.findIndex((p) => p.startIndex >= curOff);
    const targetIdx = pIdx >= 0 ? pIdx : sortedParas.length - 1;
    const pStart = targetIdx === 0 ? 0 : sortedParas[targetIdx - 1].startIndex + 1;
    const pEnd = sortedParas[targetIdx].startIndex;
    const paraText = body.dataStream.slice(pStart, pEnd);
    if (paraText.startsWith('/')) {
      const cloned = Tools.deepClone(snap);
      cloned.body = spliceDocumentBodySpan(cloned.body!, pStart, pEnd - 1, '');
      commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId: unit.getUnitId(),
        snapshot: cloned,
      });
    }
  };

  const items: ISlashCommandItem[] = useMemo(() => {
    if (!unit) return [];
    const unitId = unit.getUnitId();

    return [
      {
        id: 'h1',
        badge: 'H1',
        label: '标题 1 (Heading 1)',
        desc: '一级章节大标题 (# )',
        keywords: 'h1 heading1 标题1 一级标题',
        action: () => {
          commandService.syncExecuteCommand(SetDocParagraphHeadingCommand.id, {
            unitId,
            level: 1,
          });
        },
      },
      {
        id: 'h2',
        badge: 'H2',
        label: '标题 2 (Heading 2)',
        desc: '二级分节标题 (## )',
        keywords: 'h2 heading2 标题2 二级标题',
        action: () => {
          commandService.syncExecuteCommand(SetDocParagraphHeadingCommand.id, {
            unitId,
            level: 2,
          });
        },
      },
      {
        id: 'h3',
        badge: 'H3',
        label: '标题 3 (Heading 3)',
        desc: '三级小节标题 (### )',
        keywords: 'h3 heading3 标题3 三级标题',
        action: () => {
          commandService.syncExecuteCommand(SetDocParagraphHeadingCommand.id, {
            unitId,
            level: 3,
          });
        },
      },
      {
        id: 'checklist',
        badge: '[x]',
        label: '待办清单 (Checklist)',
        desc: '可交互勾选任务列表 (- [ ] )',
        keywords: 'todo task checklist 待办 清单 复选',
        action: () => {
          commandService.syncExecuteCommand(InsertDocListCommand.id, {
            unitId,
            spec: { glyphType: 'checkbox', checked: false, text: '待办事项' },
          });
        },
      },
      {
        id: 'callout-info',
        badge: '[i]',
        label: '提示块：信息 (Callout Info)',
        desc: '蓝色高亮提示横幅 (:::info)',
        keywords: 'callout info 提示 信息 说明',
        action: () => {
          commandService.syncExecuteCommand(InsertDocCalloutCommand.id, {
            unitId,
            spec: { preset: 'info', title: '[提示]', text: '在此输入说明信息' },
          });
        },
      },
      {
        id: 'callout-warning',
        badge: '[!]',
        label: '提示块：警告 (Callout Warning)',
        desc: '琥珀色风险注意横幅 (:::warning)',
        keywords: 'callout warning 提示 警告 注意',
        action: () => {
          commandService.syncExecuteCommand(InsertDocCalloutCommand.id, {
            unitId,
            spec: { preset: 'warning', title: '[警告]', text: '请核对此关键条款' },
          });
        },
      },
      {
        id: 'callout-success',
        badge: '[OK]',
        label: '提示块：成功 (Callout Success)',
        desc: '绿色合规通过横幅 (:::success)',
        keywords: 'callout success 提示 成功 合规',
        action: () => {
          commandService.syncExecuteCommand(InsertDocCalloutCommand.id, {
            unitId,
            spec: { preset: 'success', title: '[成功]', text: '合规核验已通过' },
          });
        },
      },
      {
        id: 'callout-danger',
        badge: '[X]',
        label: '提示块：危险 (Callout Danger)',
        desc: '红色高危警示横幅 (:::danger)',
        keywords: 'callout danger 提示 危险 严禁',
        action: () => {
          commandService.syncExecuteCommand(InsertDocCalloutCommand.id, {
            unitId,
            spec: { preset: 'danger', title: '[危险]', text: '高风险条款警示' },
          });
        },
      },
      {
        id: 'blockquote',
        badge: '>',
        label: '引用块 (Blockquote)',
        desc: '左侧竖线缩进引用块 (> )',
        keywords: 'quote blockquote 引用 摘录',
        action: () => {
          commandService.syncExecuteCommand(InsertDocBlockquoteCommand.id, {
            unitId,
            spec: { text: '引用法规或参考条文内容', citation: '条款依据' },
          });
        },
      },
      {
        id: 'code-block',
        badge: '<>',
        label: '代码块 (Code Block)',
        desc: '多语言语法高亮代码块 (```lang)',
        keywords: 'code block 代码 语法高亮 typescript python sql',
        action: () => {
          commandService.syncExecuteCommand(InsertDocCodeBlockCommand.id, {
            unitId,
            language: 'typescript',
            code: 'const verifyTotal = (qty: number, price: number) => qty * price;',
          });
        },
      },
      {
        id: 'chart',
        badge: 'CRT',
        label: '数据图表 (Chart)',
        desc: '原生 Word OOXML 图表 (柱状/折线/饼图/雷达)',
        keywords: 'chart graph 图表 柱状图 折线图 饼图',
        action: () => {
          const chartId = `chart_${Date.now().toString(36)}`;
          commandService.syncExecuteCommand(InsertDocChartCommand.id, {
            unitId,
            spec: {
              id: chartId,
              title: '季度业务统计',
              chartType: 'column',
              categories: ['Q1', 'Q2', 'Q3', 'Q4'],
              series: [{ name: '本期数值', values: [150, 220, 290, 360], color: '#2C53F1' }],
            },
          });
          featureService.openChartEditor(chartId);
        },
      },
      {
        id: 'smartart',
        badge: 'SMT',
        label: '智能结构图示 (SmartArt)',
        desc: '递进流程 / 组织层级 / 闭环循环 / 分组列表 / 四象限矩阵',
        keywords: 'smartart diagram flow hierarchy matrix 智能结构图示 流程图 组织架构 矩阵',
        action: () => {
          const saId = `smartart_${Date.now().toString(36)}`;
          commandService.syncExecuteCommand(InsertDocSmartArtCommand.id, {
            unitId,
            spec: {
              id: saId,
              title: '业务核心结构图示',
              layout: 'process',
              nodes: [
                { id: 'n1', label: '需求立项', subLabel: '目标确认' },
                { id: 'n2', label: '方案评审', subLabel: '合规核验' },
                { id: 'n3', label: '交付验收', subLabel: '归档签署' },
              ],
            },
          });
          featureService.openSmartArtEditor(saId);
        },
      },
      {
        id: 'mini-sheet',
        badge: 'FX',
        label: '内嵌电子表格 (Mini-Sheet)',
        desc: '支持 SUM / AVERAGE / IF / 四则公式实时计算表',
        keywords: 'minisheet sheet spreadsheet 电子表格 计算表 公式',
        action: () => {
          const msId = `ms_${Date.now().toString(36)}`;
          commandService.syncExecuteCommand(InsertDocMiniSheetCommand.id, {
            unitId,
            spec: { id: msId, title: '内嵌计算表' },
          });
          featureService.openMiniSheetEditor(msId);
        },
      },
      {
        id: 'table',
        badge: 'TBL',
        label: '表格 (Table)',
        desc: '插入标准 3x3 结构化数据表格',
        keywords: 'table grid 表格 数据表',
        action: () => {
          commandService.syncExecuteCommand(ConvertTextToTableCommand.id, {
            unitId,
            text: '序号\t事项名称\t金额\n1\t首期交付\t10000\n2\t终验结算\t15000',
            delimiter: DataStreamTreeTokenType.TAB,
          });
        },
      },
      {
        id: 'divider',
        badge: '---',
        label: '分割线 (Divider)',
        desc: '插入水平章节分割线 (---)',
        keywords: 'divider hr line 分割线 水平线',
        action: () => {
          commandService.syncExecuteCommand(InsertHorizontalDividerCommand.id, {
            unitId,
            style: 'single',
          });
        },
      },
      {
        id: 'footnote',
        badge: '[1]',
        label: '脚注 (Footnote)',
        desc: '插入自动编号上标页脚注释',
        keywords: 'footnote note 脚注 尾注 注释',
        action: () => {
          commandService.syncExecuteCommand(InsertDocFootnoteCommand.id, {
            unitId,
            text: '此处填写脚注补充说明。',
          });
        },
      },
      {
        id: 'sdt',
        badge: 'SDT',
        label: '内容控件 (SDT)',
        desc: '插入可绑定数据集的结构化表单域',
        keywords: 'sdt field control 内容控件 表单域',
        action: () => {
          commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
            unitId,
            spec: {
              kind: 'text',
              alias: '填写字段',
              tag: `field_${Date.now().toString(36)}`,
              lock: 'sdtLocked',
            },
          });
        },
      },
      {
        id: 'toc',
        badge: 'TOC',
        label: '目录 (TOC)',
        desc: '根据文档 H1~H3 标题自动生成带页码目录',
        keywords: 'toc outline catalog 目录 大纲',
        action: () => {
          commandService.syncExecuteCommand(InsertDocTableOfContentsCommand.id, {
            unitId,
            spec: { title: '目录', maxLevel: 3 },
          });
        },
      },
    ];
  }, [unit, commandService, featureService]);

  const filteredItems = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return items;
    return items.filter(
      (it) =>
        it.label.toLowerCase().includes(q) ||
        it.desc.toLowerCase().includes(q) ||
        it.keywords.toLowerCase().includes(q)
    );
  }, [items, query]);

  useEffect(() => {
    if (activeIndex >= filteredItems.length) {
      setActiveIndex(0);
    }
  }, [activeIndex, filteredItems.length]);

  if (!open || !unit) return null;

  const executeItem = (item: ISlashCommandItem | undefined) => {
    if (!item) return;
    stripLeadingSlashIfPresent();
    item.action();
    onClose();
  };

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setActiveIndex((prev) =>
        filteredItems.length > 0 ? (prev + 1) % filteredItems.length : 0
      );
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setActiveIndex((prev) =>
        filteredItems.length > 0
          ? (prev - 1 + filteredItems.length) % filteredItems.length
          : 0
      );
    } else if (e.key === 'Enter') {
      e.preventDefault();
      executeItem(filteredItems[activeIndex]);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      onClose();
    }
  };

  const posLeft = anchorPos?.x ?? 260;
  const posTop = anchorPos?.y ?? 140;

  return (
    <div
      data-testid="yudao-slash-menu"
      className="yudao-doc-slash-menu"
      style={{
        left: Math.max(16, Math.min(posLeft, (typeof window !== 'undefined' ? window.innerWidth : 1200) - 320)),
        top: Math.max(56, Math.min(posTop, (typeof window !== 'undefined' ? window.innerHeight : 800) - 380)),
      }}
      onKeyDown={handleKeyDown}
    >
      <div className="yudao-doc-slash-search-wrap">
        <span className="yudao-doc-slash-prefix">/</span>
        <input
          ref={inputRef}
          type="text"
          data-testid="yudao-slash-search-input"
          value={query}
          onChange={(e) => {
            setQuery(e.target.value);
            setActiveIndex(0);
          }}
          placeholder="搜索插入块：标题、提示块、代码块、图表、计算表..."
          className="yudao-doc-slash-search"
        />
        <button
          type="button"
          className="yudao-doc-mini-btn"
          style={{ padding: '1px 6px', fontSize: 10.5 }}
          onClick={onClose}
        >
          Esc
        </button>
      </div>

      <div className="yudao-doc-slash-list">
        {filteredItems.length === 0 ? (
          <div style={{ padding: '12px 10px', fontSize: 11.5, color: '#7d8698', textAlign: 'center' }}>
            无匹配命令
          </div>
        ) : (
          filteredItems.map((item, idx) => (
            <button
              key={item.id}
              type="button"
              data-testid={`yudao-slash-item-${item.id}`}
              className={`yudao-doc-slash-item ${idx === activeIndex ? 'is-active' : ''}`}
              onMouseEnter={() => setActiveIndex(idx)}
              onClick={() => executeItem(item)}
            >
              <span className="yudao-doc-slash-badge">{item.badge}</span>
              <span className="yudao-doc-slash-meta">
                <span className="yudao-doc-slash-label">{item.label}</span>
                <span className="yudao-doc-slash-desc">{item.desc}</span>
              </span>
            </button>
          ))
        )}
      </div>
    </div>
  );
};
