import {
  BooleanNumber,
  CellValueType,
  generateRandomId,
  type ICellData,
  type IStyleData,
  type IWorkbookData,
  LocaleType,
} from '@univerjs/core';
import type { ISheetDatasetField, ISheetDatasetGroup } from '../types/sheet-report';
import { colIndexToLetter } from './sheet-dataset-engine';

/**
 * Offline smart rule/NLP formula generator turning natural-language Chinese/English prompts
 * into Univer/Excel formulas (`=SUM(...)`, `=AVERAGE(...)`, `=CNMONEY(...)`, `=ROUND(...)`, etc.).
 */
export function generateSheetFormulaByPrompt(
  prompt: string,
  options?: { defaultRange?: string; defaultCell?: string }
): string {
  const raw = (prompt ?? '').trim();
  if (!raw) return `=SUM(${options?.defaultRange ?? 'B2:B10'})`;
  if (raw.startsWith('=')) return raw;

  const lower = raw.toLowerCase();

  // Detect explicit A1 range (`B2:B20`), single cell (`F10`), or column mention (`C列`)
  const explicitRange = raw.match(/\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+/)?.[0]?.toUpperCase();
  const singleCells = Array.from(raw.matchAll(/\b([A-Za-z]{1,3}\d+)\b/g)).map((m) =>
    m[1].toUpperCase()
  );
  const colMention = raw.match(/([A-Za-z])\s*列/)?.[1]?.toUpperCase();

  const targetRange =
    explicitRange ??
    (colMention ? `${colMention}2:${colMention}20` : (options?.defaultRange ?? 'B2:B10'));
  const targetCell = singleCells[0] ?? options?.defaultCell ?? 'B2';

  const wantsCnMoney =
    raw.includes('大写') || raw.includes('人民币') || lower.includes('cnmoney');
  const wantsSum =
    raw.includes('求和') ||
    raw.includes('合计') ||
    raw.includes('总计') ||
    raw.includes('汇总') ||
    raw.includes('总和') ||
    lower.includes('sum');
  const wantsAvg =
    raw.includes('平均') || raw.includes('均值') || lower.includes('average') || lower.includes('avg');
  const wantsMax = raw.includes('最大') || raw.includes('最高') || raw.includes('峰值') || lower.includes('max');
  const wantsMin = raw.includes('最小') || raw.includes('最低') || raw.includes('谷值') || lower.includes('min');
  const wantsCountNz = raw.includes('非零') || lower.includes('countnz');
  const wantsCount =
    raw.includes('计数') || raw.includes('行数') || raw.includes('笔数') || lower.includes('count');
  const wantsRound = raw.includes('四舍五入') || raw.includes('两位小数') || lower.includes('round');

  if (wantsCnMoney && (wantsSum || explicitRange)) {
    return `=CNMONEY(SUM(${targetRange}))`;
  }
  if (wantsCnMoney) {
    return `=CNMONEY(${targetCell})`;
  }

  if (raw.includes('同比') || raw.includes('增长率') || raw.includes('环比')) {
    const c1 = singleCells[0] ?? 'B2';
    const c2 = singleCells[1] ?? 'C2';
    return `=ROUND((${c2}-${c1})/${c1}, 4)`;
  }

  if (raw.includes('乘') || (raw.includes('单价') && raw.includes('数量'))) {
    const c1 = singleCells[0] ?? 'B2';
    const c2 = singleCells[1] ?? 'C2';
    return wantsRound ? `=ROUND(${c1}*${c2}, 2)` : `=${c1}*${c2}`;
  }

  let coreFormula = '';
  if (wantsAvg) {
    coreFormula = `AVERAGE(${targetRange})`;
  } else if (wantsMax) {
    coreFormula = `MAX(${targetRange})`;
  } else if (wantsMin) {
    coreFormula = `MIN(${targetRange})`;
  } else if (wantsCountNz) {
    coreFormula = `COUNTNZ(${targetRange})`;
  } else if (wantsCount && !wantsSum) {
    coreFormula = `COUNT(${targetRange})`;
  } else if (raw.includes('如果') || raw.includes('判断是否') || lower.includes('if')) {
    coreFormula = `IF(${targetCell}>=60,"达标","未达标")`;
  } else {
    coreFormula = `SUM(${targetRange})`;
  }

  return wantsRound ? `=ROUND(${coreFormula}, 2)` : `=${coreFormula}`;
}

/**
 * Offline smart rule/NLP workbook template generator turning natural-language prompts
 * (e.g. `"按部门分组统计金额求和并加人民币大写"`) into a ready-to-use `IWorkbookData` template.
 */
export function generateSheetReportByPrompt(
  prompt: string,
  datasets?: ISheetDatasetGroup[]
): IWorkbookData {
  const raw = (prompt ?? '').trim();
  const lower = raw.toLowerCase();

  const wantsCnMoney =
    raw.includes('大写') || raw.includes('人民币') || lower.includes('cnmoney');
  const wantsGroup = raw.includes('分组') || raw.includes('按') || lower.includes('group');
  const wantsAvg = raw.includes('平均') || raw.includes('均值') || lower.includes('avg');
  const wantsMax = raw.includes('最大') || lower.includes('max');
  const wantsCount = raw.includes('计数') || raw.includes('笔数');
  const wantsFill = raw.includes('填报') || raw.includes('录入');
  const aggFn: 'SUM' | 'AVG' | 'MAX' | 'COUNT' = wantsAvg
    ? 'AVG'
    : wantsMax
      ? 'MAX'
      : wantsCount
        ? 'COUNT'
        : 'SUM';

  // Pick dataset & fields if provided, else synthesize clean semantic defaults
  const listGroup =
    datasets?.find((g) => g.isList) ??
    datasets?.find((g) => g.fields.some((f) => f.isListField || f.key.startsWith('#')));
  const listId = listGroup?.id || 'items';

  const normalizeExpr = (f: ISheetDatasetField | undefined, fallbackField: string): string => {
    if (!f) return `#${listId}.${fallbackField}`;
    return f.key.startsWith('#') ? f.key : `#${f.key}`;
  };

  // Detect group dimension label & field from prompt (e.g. `按部门` -> `'部门'` / `'dept'`)
  const dimMatch = raw.match(/按([\u4e00-\u9fa5A-Za-z0-9]{1,8}?)(?:分组|汇总|统计|归类)/);
  const dimLabel = dimMatch?.[1] || (raw.includes('大区') ? '大区' : raw.includes('品类') ? '品类' : '部门');
  const dimFallbackKey =
    dimLabel.includes('部门')
      ? 'dept'
      : dimLabel.includes('大区') || dimLabel.includes('地区')
        ? 'region'
        : dimLabel.includes('品类') || dimLabel.includes('分类')
          ? 'category'
          : 'groupName';

  const valLabel = raw.includes('销量')
    ? '销量'
    : raw.includes('成本')
      ? '成本'
      : raw.includes('数量')
        ? '数量'
        : '金额';
  const valFallbackKey =
    valLabel === '销量' || valLabel === '数量' ? 'qty' : valLabel === '成本' ? 'cost' : 'amount';

  const fields = listGroup?.fields ?? [];
  const matchedDimField = fields.find(
    (f) => f.label.includes(dimLabel) || f.key.toLowerCase().includes(dimFallbackKey)
  );
  const matchedNameField = fields.find(
    (f) =>
      f !== matchedDimField &&
      (f.label.includes('名称') ||
        f.label.includes('项目') ||
        f.label.includes('商品') ||
        f.key.toLowerCase().includes('name'))
  );
  const matchedValField = fields.find(
    (f) =>
      f.label.includes(valLabel) ||
      f.label.includes('金额') ||
      f.key.toLowerCase().includes(valFallbackKey) ||
      typeof f.sampleValue === 'number'
  );

  const dimExpr = normalizeExpr(matchedDimField, dimFallbackKey);
  const itemExpr = normalizeExpr(matchedNameField, 'name');
  const valExpr = normalizeExpr(matchedValField, valFallbackKey);

  const titleStyle: IStyleData = {
    bl: BooleanNumber.TRUE,
    fs: 13,
    ht: 2,
    cl: { rgb: '#1B1C1F' },
    bg: { rgb: '#F3F5FF' },
  };
  const headerStyle: IStyleData = {
    bl: BooleanNumber.TRUE,
    fs: 10,
    ht: 2,
    cl: { rgb: '#FFFFFF' },
    bg: { rgb: '#2C53F1' },
  };
  const cellStyle: IStyleData = {
    fs: 10,
    bd: {
      t: { s: 1, cl: { rgb: '#E3E5EA' } },
      b: { s: 1, cl: { rgb: '#E3E5EA' } },
      l: { s: 1, cl: { rgb: '#E3E5EA' } },
      r: { s: 1, cl: { rgb: '#E3E5EA' } },
    },
  };
  const totalStyle: IStyleData = {
    ...cellStyle,
    bl: BooleanNumber.TRUE,
    bg: { rgb: '#F9FAFB' },
  };

  const valColIdx = 2;
  const valColLetter = colIndexToLetter(valColIdx);
  const subtotalCode = aggFn === 'AVG' ? 1 : aggFn === 'COUNT' ? 2 : aggFn === 'MAX' ? 4 : 9;
  const grandTotalFormula = wantsGroup
    ? `=SUBTOTAL(${subtotalCode},${valColLetter}3:${valColLetter}3)`
    : `=${aggFn === 'AVG' ? 'AVERAGE' : aggFn}(${valColLetter}3:${valColLetter}3)`;

  const cellData: Record<number, Record<number, ICellData>> = {
    0: {
      0: {
        v: raw || `${dimLabel}${valLabel}统计报表`,
        t: CellValueType.STRING,
        s: titleStyle,
      },
      1: { v: '', s: titleStyle },
      2: { v: '', s: titleStyle },
    },
    1: {
      0: { v: dimLabel, t: CellValueType.STRING, s: headerStyle },
      1: { v: matchedNameField?.label || '明细项目', t: CellValueType.STRING, s: headerStyle },
      2: { v: valLabel, t: CellValueType.STRING, s: headerStyle },
    },
    2: {
      0: {
        v: `\${${dimExpr}}`,
        t: CellValueType.STRING,
        s: cellStyle,
        custom: {
          yudaoMeta: {
            expand: 'v',
            ...(wantsGroup ? { group: true } : {}),
            ...(wantsFill
              ? { fillConfig: { editable: true, fieldKey: dimFallbackKey, widget: 'text', required: true } }
              : {}),
          },
        },
      },
      1: {
        v: `\${${itemExpr}}`,
        t: CellValueType.STRING,
        s: cellStyle,
        custom: {
          yudaoMeta: {
            ...(wantsGroup ? { leftParentCell: 'A3' } : {}),
            ...(wantsFill
              ? { fillConfig: { editable: true, fieldKey: 'name', widget: 'text' } }
              : {}),
          },
        },
      },
      2: {
        v: `\${${valExpr}}`,
        t: CellValueType.STRING,
        s: { ...cellStyle, ht: 3 },
        custom: {
          yudaoMeta: {
            ...(wantsGroup ? { subtotal: aggFn } : {}),
            ...(wantsFill
              ? { fillConfig: { editable: true, fieldKey: valFallbackKey, widget: 'money', min: 0 } }
              : {}),
          },
        },
      },
    },
    3: {
      0: { v: '合计', t: CellValueType.STRING, s: totalStyle },
      1: { v: '', t: CellValueType.STRING, s: totalStyle },
      2: {
        f: grandTotalFormula,
        v: 0,
        t: CellValueType.NUMBER,
        s: { ...totalStyle, ht: 3 },
      },
    },
  };

  if (wantsCnMoney) {
    cellData[4] = {
      0: { v: '人民币大写', t: CellValueType.STRING, s: totalStyle },
      1: {
        f: `=CNMONEY(${valColLetter}4)`,
        v: '零元整',
        t: CellValueType.STRING,
        s: totalStyle,
      },
      2: { v: '', t: CellValueType.STRING, s: totalStyle },
    };
  }

  return {
    id: `wb-ai-${generateRandomId(5)}`,
    name: raw.slice(0, 24) || 'AI 智能报表模板',
    appVersion: '1.6.202',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder: ['sheet-1'],
    sheets: {
      'sheet-1': {
        id: 'sheet-1',
        name: '智能生成报表',
        rowCount: 40,
        columnCount: 12,
        columnData: {
          0: { w: 130 },
          1: { w: 160 },
          2: { w: 130 },
        },
        mergeData: [
          { startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 },
          ...(wantsCnMoney ? [{ startRow: 4, endRow: 4, startColumn: 1, endColumn: 2 }] : []),
        ],
        cellData,
      },
    },
  };
}
