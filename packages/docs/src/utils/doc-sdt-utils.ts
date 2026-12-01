import {
  BooleanNumber,
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type ICustomRange,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  type ISdtRangeProperties,
  type ISectionBreak,
  type ITable,
  type ITableCell,
  type ITableRow,
  type ITextRun,
  type ITextStyle,
  NumberUnitType,
  TableAlignmentType,
  TableRowHeightRule,
  TableTextWrapType,
  Tools,
} from '@univerjs/core';
import {
  type DocFieldType,
  type DocSdtControlKind,
  type DocSdtLockPolicy,
  type DocSdtValidatorPreset,
  type DocSdtVisualChrome,
  type DocTrackRevisionStatus,
  type DocTrackRevisionType,
  type DocWorkMode,
  type IDocBookmark,
  type IDocCalloutBlock,
  type IDocCascaderNode,
  type IDocCatalogItem,
  type IDocDocumentStats,
  type IDocFieldDiffItem,
  type IDocFieldEntry,
  type IDocFormValidationIssue,
  type IDocFormValidationResult,
  type IDocQuoteBlock,
  type IDocResolvedSdtControl,
  type IDocRiskAlertItem,
  type IDocSdtControlSpec,
  type IDocSdtHighlightRule,
  type IDocSnapshotDiffResult,
  type IDocTableRowLoopConfig,
  type IDocTableSummary,
  type IDocTemplateMetadata,
  type IDocTrackRevision,
  type IDocVisibilityClause,
  YUDAO_DOCS_TEMPLATE_RESOURCE,
} from '../types/doc-sdt';
import { buildQrOrBarcodeDataUri } from './doc-medical-and-blocks';
import { evaluateDocCascadeRules } from './doc-cascade-and-particles';
import {
  expandRepeatingSectionTemplate,
  recalculateInlineFormulasInPlace,
  resolveTableHeaderRowCount,
  spliceMultiParagraphBodySpan,
} from './doc-v204-enhancements';

export const YUDAO_SDT_STORE_ID = 'yudao-dataset-store';

/**
 * Unicode-safe identifier pattern supporting ASCII, Chinese/CJK characters, digits, underscores, and hyphens.
 */
const IDENT_PART = '[\\p{L}\\p{N}_-]+';
const PATH_PART = '[\\p{L}\\p{N}_.\\[\\]-]+';

const EXPLICIT_LIST_TOKEN_RE = new RegExp(`(?:\\$|#)\\{#(${IDENT_PART})\\.(${PATH_PART})\\}`, 'gu');
const ANY_DATASET_DOT_TOKEN_RE = new RegExp(`(?:\\$|#)\\{(#?)((?:${IDENT_PART}))\\.(${PATH_PART})\\}`, 'gu');
const INLINE_VALUE_TOKEN_RE = new RegExp(`(?:\\$|#)\\{(${PATH_PART})\\}`, 'gu');

export function resolvePathValue(source: Record<string, unknown> | undefined, path?: string): unknown {
  if (!source || !path) return undefined;
  if (Object.prototype.hasOwnProperty.call(source, path)) {
    return source[path];
  }
  const parts = path.replace(/\[(\d+)\]/g, '.$1').split('.').filter(Boolean);
  let cur: unknown = source;
  for (const key of parts) {
    if (cur == null || typeof cur !== 'object') return undefined;
    cur = (cur as Record<string, unknown>)[key];
  }
  return cur;
}

export function readDocTemplateMetadataFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocTemplateMetadata {
  const entry = (snapshot?.resources ?? []).find((r) => r.name === YUDAO_DOCS_TEMPLATE_RESOURCE);
  if (!entry?.data) return {};
  try {
    const parsed = JSON.parse(entry.data) as IDocTemplateMetadata;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

export function writeDocTemplateMetadataToSnapshot<T extends Partial<IDocumentData>>(
  snapshot: T,
  metadata: IDocTemplateMetadata
): T {
  const resources = [...(snapshot.resources ?? [])].filter((r) => r.name !== YUDAO_DOCS_TEMPLATE_RESOURCE);
  const hasContent =
    Boolean(metadata.datasets?.length) ||
    Boolean(metadata.sampleData && Object.keys(metadata.sampleData).length > 0) ||
    Boolean(metadata.tableRowLoops && Object.keys(metadata.tableRowLoops).length > 0) ||
    metadata.trackChangesEnabled !== undefined ||
    Boolean(metadata.trackAuthor) ||
    Boolean(metadata.revisions?.length) ||
    Boolean(metadata.visibilityClauses?.length) ||
    Boolean(metadata.activeRole) ||
    Boolean(metadata.medicalFormulas && Object.keys(metadata.medicalFormulas).length > 0) ||
    Boolean(metadata.codeBlocks?.length) ||
    Boolean(metadata.barcodeBlocks && Object.keys(metadata.barcodeBlocks).length > 0) ||
    Boolean(metadata.callouts?.length) ||
    Boolean(metadata.quotes?.length) ||
    Boolean(metadata.latexFormulas && Object.keys(metadata.latexFormulas).length > 0) ||
    Boolean(metadata.inlineFormulas && Object.keys(metadata.inlineFormulas).length > 0) ||
    Boolean(metadata.docCharts && Object.keys(metadata.docCharts).length > 0) ||
    Boolean(metadata.docShapes && Object.keys(metadata.docShapes).length > 0) ||
    Boolean(metadata.tableRepeatHeaders && Object.keys(metadata.tableRepeatHeaders).length > 0) ||
    Boolean(metadata.repeatingSections && Object.keys(metadata.repeatingSections).length > 0) ||
    Boolean(metadata.bookmarks?.length) ||
    Boolean(metadata.tocConfig) ||
    Boolean(metadata.paragraphBorders && Object.keys(metadata.paragraphBorders).length > 0) ||
    Boolean(metadata.paragraphTabStops && Object.keys(metadata.paragraphTabStops).length > 0) ||
    Boolean(metadata.paragraphPagination && Object.keys(metadata.paragraphPagination).length > 0) ||
    Boolean(metadata.collapsedHeadings?.length) ||
    Boolean(metadata.columnGroupConfig) ||
    Boolean(metadata.sectionBreakTypes && Object.keys(metadata.sectionBreakTypes).length > 0) ||
    Boolean(metadata.printConfig && Object.keys(metadata.printConfig).length > 0) ||
    Boolean(metadata.imageTransforms && Object.keys(metadata.imageTransforms).length > 0) ||
    Boolean(metadata.smartArts && Object.keys(metadata.smartArts).length > 0) ||
    Boolean(metadata.docFields && Object.keys(metadata.docFields).length > 0) ||
    Boolean(metadata.captions?.length) ||
    Boolean(metadata.citationSources?.length) ||
    Boolean(metadata.buildingBlocks?.length) ||
    Boolean(metadata.docAreas?.length) ||
    Boolean(metadata.mainBadge) ||
    Boolean(metadata.labelBadges && Object.keys(metadata.labelBadges).length > 0) ||
    Boolean(metadata.cascadeRules?.length) ||
    Boolean(metadata.cascadeBaselines && Object.keys(metadata.cascadeBaselines).length > 0) ||
    Boolean(metadata.cascadeHeadingBaselines && Object.keys(metadata.cascadeHeadingBaselines).length > 0) ||
    Boolean(metadata.styledSeparators && Object.keys(metadata.styledSeparators).length > 0) ||
    Boolean(metadata.embedBlocks && Object.keys(metadata.embedBlocks).length > 0) ||
    Boolean(metadata.macros && Object.keys(metadata.macros).length > 0) ||
    Boolean(metadata.graffitiStrokes?.length) ||
    Boolean(metadata.sdtExtendedSpecs && Object.keys(metadata.sdtExtendedSpecs).length > 0);

  if (hasContent) {
    resources.push({
      id: YUDAO_DOCS_TEMPLATE_RESOURCE,
      name: YUDAO_DOCS_TEMPLATE_RESOURCE,
      data: JSON.stringify(metadata),
    });
  }
  snapshot.resources = resources;
  return snapshot;
}

export function formatIsoDateByPattern(raw: string, format = 'YYYY-MM-DD'): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  const match = trimmed.match(/^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})/);
  if (!match) return trimmed;
  const [, yyyy, mmRaw, ddRaw] = match;
  const mm = mmRaw.padStart(2, '0');
  const dd = ddRaw.padStart(2, '0');
  if (format === 'YYYY年MM月DD日') {
    return `${yyyy}年${mm}月${dd}日`;
  }
  if (format === 'YYYY/MM/DD') {
    return `${yyyy}/${mm}/${dd}`;
  }
  return `${yyyy}-${mm}-${dd}`;
}

export function parseDateRangePair(raw: string): { startIso: string; endIso: string } | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;
  const m = trimmed.match(
    /^(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?)\s*(?:~|～|至|—|--|,|\s+to\s+)\s*(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?)$/i
  );
  if (!m) return null;
  const startIso = formatIsoDateByPattern(m[1], 'YYYY-MM-DD');
  const endIso = formatIsoDateByPattern(m[2], 'YYYY-MM-DD');
  return { startIso, endIso };
}

export function resolveEffectiveSdtAffixes(
  spec: Pick<IDocSdtControlSpec, 'visualChrome' | 'prefix' | 'postfix'>
): { prefix: string; postfix: string } {
  if (spec.visualChrome === 'brackets') {
    return {
      prefix: spec.prefix !== undefined ? spec.prefix : '【',
      postfix: spec.postfix !== undefined ? spec.postfix : '】',
    };
  }
  return {
    prefix: spec.prefix ?? '',
    postfix: spec.postfix ?? '',
  };
}

export function stripSdtAffixes(
  rawText: string,
  spec: Pick<IDocSdtControlSpec, 'visualChrome' | 'prefix' | 'postfix'>
): string {
  const { prefix, postfix } = resolveEffectiveSdtAffixes(spec);
  let text = rawText;
  if (prefix && text.startsWith(prefix)) {
    text = text.slice(prefix.length);
  }
  if (postfix && text.endsWith(postfix) && text.length >= postfix.length) {
    text = text.slice(0, text.length - postfix.length);
  }
  return text;
}

export function matchSdtHighlightRule(
  rules: IDocSdtHighlightRule[] | undefined,
  textOrValue: string | boolean
): IDocSdtHighlightRule | undefined {
  if (!rules?.length) return undefined;
  const target = String(textOrValue ?? '').trim().toLowerCase();
  if (!target) return undefined;
  return rules.find((rule) => {
    const kw = (rule.keyword || '').trim().toLowerCase();
    return Boolean(kw && target.includes(kw));
  });
}

export function computeSdtVisualStyle(
  kind: DocSdtControlKind,
  lock: DocSdtLockPolicy,
  showingPlaceholder: boolean,
  hasBinding: boolean,
  matchedHighlight?: IDocSdtHighlightRule,
  visualChrome?: DocSdtVisualChrome
): ITextStyle {
  void hasBinding;
  if (!showingPlaceholder && matchedHighlight) {
    const isWarn = matchedHighlight.level === 'warning';
    return {
      bg: { rgb: matchedHighlight.backgroundColor || (isWarn ? '#fef3c7' : '#fee2e2') },
      cl: { rgb: matchedHighlight.textColor || (isWarn ? '#b45309' : '#b91c1c') },
      bl: 1,
    };
  }

  const isReadOnly = lock === 'contentLocked' || lock === 'sdtContentLocked';
  const clRgb = showingPlaceholder
    ? '#7d8698'
    : isReadOnly
      ? '#4e5565'
      : kind === 'checkbox' || kind === 'radio' || kind === 'dropDownList' || kind === 'cascader'
        ? '#2c53f1'
        : '#1b1c1f';
  const bl = 0;

  if (visualChrome === 'underline') {
    return {
      cl: { rgb: clRgb },
      ul: { s: 1 },
      bl,
    };
  }

  if (visualChrome === 'brackets' || visualChrome === 'clean') {
    return {
      cl: { rgb: clRgb },
      bl,
    };
  }

  const bgRgb = isReadOnly ? '#eeeff1' : '#f3f5ff';

  return {
    bg: { rgb: bgRgb },
    cl: { rgb: clRgb },
    bl,
  };
}

export const DEFAULT_CASCADER_OPTIONS: IDocCascaderNode[] = [
  {
    label: '广东省',
    value: 'gd',
    children: [
      {
        label: '深圳市',
        value: 'sz',
        children: [
          { label: '南山区', value: 'ns' },
          { label: '福田区', value: 'ft' },
        ],
      },
      {
        label: '广州市',
        value: 'gz',
        children: [
          { label: '天河区', value: 'th' },
          { label: '越秀区', value: 'yx' },
        ],
      },
    ],
  },
  {
    label: '北京市',
    value: 'bj',
    children: [
      {
        label: '市辖区',
        value: 'bj_city',
        children: [
          { label: '海淀区', value: 'hd' },
          { label: '朝阳区', value: 'cy' },
        ],
      },
    ],
  },
];

export function flattenCascaderLeafItems(
  options: IDocCascaderNode[] | undefined,
  separator = ' / '
): Array<{ displayText: string; value: string }> {
  const tree = options && options.length > 0 ? options : DEFAULT_CASCADER_OPTIONS;
  const out: Array<{ displayText: string; value: string }> = [];
  const walk = (nodes: IDocCascaderNode[], labels: string[], values: string[]) => {
    for (const node of nodes) {
      const nextLabels = [...labels, node.label || node.value];
      const nextValues = [...values, node.value || node.label];
      if (node.children && node.children.length > 0) {
        walk(node.children, nextLabels, nextValues);
      } else {
        out.push({
          displayText: nextLabels.join(separator),
          value: nextValues.join(separator),
        });
      }
    }
  };
  walk(tree, [], []);
  return out;
}

export function resolveCascaderPath(
  options: IDocCascaderNode[] | undefined,
  rawInput: string,
  separator = ' / '
): { labels: string[]; values: string[]; displayText: string; valueText: string } {
  const tree = options && options.length > 0 ? options : DEFAULT_CASCADER_OPTIONS;
  const segs = rawInput
    .split(/\s*\/\s*|\s*>\s*|[,，]/)
    .map((s) => s.trim())
    .filter(Boolean);
  if (segs.length === 0) {
    return { labels: [], values: [], displayText: '', valueText: '' };
  }

  // Single-token leaf/node lookup fallback
  if (segs.length === 1) {
    const topHit = tree.find((n) => n.value === segs[0] || n.label === segs[0]);
    if (!topHit) {
      const dfs = (
        nodes: IDocCascaderNode[],
        labels: string[],
        values: string[]
      ): { labels: string[]; values: string[] } | null => {
        for (const nd of nodes) {
          const nl = [...labels, nd.label || nd.value];
          const nv = [...values, nd.value || nd.label];
          if (nd.value === segs[0] || nd.label === segs[0]) {
            return { labels: nl, values: nv };
          }
          if (nd.children?.length) {
            const sub = dfs(nd.children, nl, nv);
            if (sub) return sub;
          }
        }
        return null;
      };
      const found = dfs(tree, [], []);
      if (found) {
        return {
          labels: found.labels,
          values: found.values,
          displayText: found.labels.join(separator),
          valueText: found.values.join(separator),
        };
      }
    }
  }

  const labels: string[] = [];
  const values: string[] = [];
  let curNodes: IDocCascaderNode[] = tree;
  for (const seg of segs) {
    const hit = curNodes.find((n) => n.value === seg || n.label === seg);
    if (hit) {
      labels.push(hit.label || hit.value);
      values.push(hit.value || hit.label);
      curNodes = hit.children ?? [];
    } else {
      labels.push(seg);
      values.push(seg);
      curNodes = [];
    }
  }

  return {
    labels,
    values,
    displayText: labels.join(separator),
    valueText: values.join(separator),
  };
}

export function formatSdtDisplayText(
  spec: Pick<
    IDocSdtControlSpec,
    | 'kind'
    | 'alias'
    | 'placeholder'
    | 'dateFormat'
    | 'listItems'
    | 'cascaderOptions'
    | 'cascaderSeparator'
    | 'visualChrome'
    | 'prefix'
    | 'postfix'
  >,
  rawValue?: string | boolean
): { text: string; showingPlaceholder: boolean; normalizedValue: string | boolean } {
  const alias = spec.alias || '未命名控件';
  const { prefix: effPrefix, postfix: effPostfix } = resolveEffectiveSdtAffixes(spec);
  const wrapWithAffixes = (coreText: string): string => `${effPrefix}${coreText}${effPostfix}`;

  if (spec.kind === 'checkbox') {
    const checked = rawValue === true || rawValue === 'true' || rawValue === '1' || rawValue === 'checked';
    return {
      text: `${checked ? '☑' : '☐'} ${alias}`,
      showingPlaceholder: false,
      normalizedValue: checked,
    };
  }

  const defaultRadioItems =
    spec.listItems && spec.listItems.length > 0
      ? spec.listItems
      : [
          { displayText: '选项一', value: 'opt_1' },
          { displayText: '选项二', value: 'opt_2' },
        ];

  if (spec.kind === 'radio') {
    const strVal = rawValue == null || typeof rawValue === 'boolean' ? '' : String(rawValue).trim();
    const matched = strVal
      ? defaultRadioItems.find((it) => it.value === strVal || it.displayText === strVal)
      : undefined;
    const text = defaultRadioItems
      .map((it) => `${matched && matched.value === it.value ? '◉' : '○'} ${it.displayText || it.value}`)
      .join('  ');
    return {
      text,
      showingPlaceholder: !matched,
      normalizedValue: matched ? matched.value : '',
    };
  }

  const rawTrimmed = rawValue == null || typeof rawValue === 'boolean' ? '' : String(rawValue).trim();
  const strVal = rawTrimmed ? stripSdtAffixes(rawTrimmed, spec).trim() : '';

  if (spec.kind === 'cascader') {
    const sep = spec.cascaderSeparator ?? ' / ';
    if (!strVal) {
      return {
        text: spec.placeholder || `▾ 请选择${alias}`,
        showingPlaceholder: true,
        normalizedValue: '',
      };
    }
    const resolvedPath = resolveCascaderPath(spec.cascaderOptions, strVal, sep);
    return {
      text: wrapWithAffixes(resolvedPath.displayText),
      showingPlaceholder: false,
      normalizedValue: resolvedPath.valueText,
    };
  }

  if (spec.kind === 'multiSelect') {
    if (!strVal) {
      return {
        text: spec.placeholder || `▾ 请多选${alias}`,
        showingPlaceholder: true,
        normalizedValue: '',
      };
    }
    const tokens = strVal
      .split(/[,，;；|]/)
      .map((s) => s.trim())
      .filter(Boolean);
    const items = spec.listItems ?? [];
    const labels: string[] = [];
    const normValues: string[] = [];
    for (const tok of tokens) {
      const hit = items.find((it) => it.value === tok || it.displayText === tok);
      labels.push(hit?.displayText || tok);
      normValues.push(hit?.value ?? tok);
    }
    return {
      text: wrapWithAffixes(`☑ ${labels.join('、')}`),
      showingPlaceholder: false,
      normalizedValue: normValues.join(','),
    };
  }

  if (!strVal) {
    let placeholder =
      spec.placeholder ||
      (spec.kind === 'dropDownList' || spec.kind === 'comboBox'
        ? `▾ 请选择${alias}`
        : spec.kind === 'date'
          ? `📅 请选择${alias}`
          : spec.kind === 'dateRange'
            ? `📅 请选择${alias}区间`
            : spec.kind === 'number'
              ? `＃ 请输入${alias}`
              : spec.visualChrome === 'underline'
                ? `  请填写${alias}  `
                : spec.visualChrome === 'brackets'
                  ? `${effPrefix}请输入${alias}${effPostfix}`
                  : `【请输入${alias}】`);
    if (
      spec.visualChrome === 'brackets' &&
      spec.placeholder &&
      effPrefix &&
      !placeholder.startsWith(effPrefix)
    ) {
      placeholder = `${effPrefix}${placeholder}${effPostfix}`;
    }
    return {
      text: placeholder,
      showingPlaceholder: true,
      normalizedValue: '',
    };
  }

  if (spec.kind === 'dateRange') {
    const pair = parseDateRangePair(strVal);
    if (pair) {
      const fmt = spec.dateFormat || 'YYYY-MM-DD';
      const fmtStart = formatIsoDateByPattern(pair.startIso, fmt);
      const fmtEnd = formatIsoDateByPattern(pair.endIso, fmt);
      return {
        text: wrapWithAffixes(`${fmtStart} 至 ${fmtEnd}`),
        showingPlaceholder: false,
        normalizedValue: `${pair.startIso} 至 ${pair.endIso}`,
      };
    }
    return {
      text: wrapWithAffixes(strVal),
      showingPlaceholder: false,
      normalizedValue: strVal,
    };
  }

  if (spec.kind === 'date') {
    const formatted = formatIsoDateByPattern(strVal, spec.dateFormat || 'YYYY-MM-DD');
    return {
      text: wrapWithAffixes(formatted),
      showingPlaceholder: false,
      normalizedValue: strVal.slice(0, 10),
    };
  }

  if (spec.kind === 'dropDownList' || spec.kind === 'comboBox') {
    const matched = (spec.listItems ?? []).find(
      (item) => item.value === strVal || item.displayText === strVal
    );
    return {
      text: wrapWithAffixes(matched?.displayText || strVal),
      showingPlaceholder: false,
      normalizedValue: matched?.value ?? strVal,
    };
  }

  return {
    text: wrapWithAffixes(strVal),
    showingPlaceholder: false,
    normalizedValue: strVal,
  };
}

export function buildSdtPropertiesFromSpec(
  spec: Partial<IDocSdtControlSpec>,
  showingPlaceholder: boolean,
  normalizedValue: string | boolean
): ISdtRangeProperties & Record<string, unknown> {
  const kind: DocSdtControlKind = spec.kind ?? 'text';
  const alias = spec.alias ?? '文本控件';
  const tag = spec.tag ?? `field_${generateRandomId(4)}`;
  const lock: DocSdtLockPolicy = spec.lock ?? 'sdtLocked';
  const bindingPath = spec.bindingPath?.trim() || undefined;

  const props: ISdtRangeProperties & Record<string, unknown> = {
    kind: (['radio', 'multiSelect', 'cascader', 'number', 'dateRange', 'repeatingSection'].includes(kind)
      ? kind === 'cascader'
        ? 'dropDownList'
        : 'text'
      : kind) as ISdtRangeProperties['kind'],
    yudaoKind: kind,
    placement: 'inline',
    alias,
    tag,
    lock,
    showingPlaceholder,
    placeholder: spec.placeholder || `【请输入${alias}】`,
    required: Boolean(spec.required),
    bindingPath,
    sdtValue: normalizedValue,
    ...(spec.conceptId ? { conceptId: spec.conceptId } : {}),
    ...(spec.deletable !== undefined ? { deletable: spec.deletable } : {}),
    ...(spec.cascaderOptions?.length ? { cascaderOptions: Tools.deepClone(spec.cascaderOptions) } : {}),
    ...(spec.cascaderSeparator !== undefined ? { cascaderSeparator: spec.cascaderSeparator } : {}),
    ...(spec.highlightRules?.length ? { highlightRules: Tools.deepClone(spec.highlightRules) } : {}),
    ...(spec.visibleIf ? { visibleIf: spec.visibleIf } : {}),
    ...(spec.computedExpr ? { computedExpr: spec.computedExpr } : {}),
    ...(typeof spec.min === 'number' ? { min: spec.min } : {}),
    ...(typeof spec.max === 'number' ? { max: spec.max } : {}),
    ...(spec.zoneLock ? { zoneLock: spec.zoneLock } : {}),
    ...(spec.visualChrome ? { visualChrome: spec.visualChrome } : {}),
    ...(spec.prefix !== undefined ? { prefix: spec.prefix } : {}),
    ...(spec.postfix !== undefined ? { postfix: spec.postfix } : {}),
    ...(spec.validatorPreset ? { validatorPreset: spec.validatorPreset } : {}),
    ...(spec.validatorPattern ? { validatorPattern: spec.validatorPattern } : {}),
    ...(spec.validatorMessage ? { validatorMessage: spec.validatorMessage } : {}),
    ...(spec.editableRoles?.length ? { editableRoles: [...spec.editableRoles] } : {}),
    ...(spec.templateText !== undefined ? { templateText: spec.templateText } : {}),
  };

  if (bindingPath) {
    props.dataBinding = {
      storeItemID: YUDAO_SDT_STORE_ID,
      xpath: bindingPath,
    };
  }

  if (kind === 'checkbox') {
    props.checkbox = {
      checked: Boolean(normalizedValue),
    };
  } else if (kind === 'date' || kind === 'dateRange') {
    props.date = {
      fullDate: typeof normalizedValue === 'string' && normalizedValue ? normalizedValue : undefined,
      format: spec.dateFormat || 'YYYY-MM-DD',
    };
  } else if (kind === 'cascader') {
    const resolvedOpts =
      spec.cascaderOptions && spec.cascaderOptions.length > 0
        ? spec.cascaderOptions
        : DEFAULT_CASCADER_OPTIONS;
    props.cascaderOptions = Tools.deepClone(resolvedOpts);
    props.listItems = flattenCascaderLeafItems(resolvedOpts, spec.cascaderSeparator ?? ' / ');
  } else if (kind === 'dropDownList' || kind === 'comboBox' || kind === 'radio' || kind === 'multiSelect') {
    props.listItems =
      spec.listItems && spec.listItems.length > 0
        ? spec.listItems
        : [
            { displayText: '选项一', value: 'opt_1' },
            { displayText: '选项二', value: 'opt_2' },
          ];
  }

  return props;
}

export function parseSdtRangeToResolved(
  body: IDocumentBody,
  range: ICustomRange
): IDocResolvedSdtControl | null {
  if (range.rangeType !== CustomRangeType.SDT) return null;
  const props = (range.properties ?? {}) as Partial<ISdtRangeProperties> & Record<string, unknown>;
  const kind = ((props.yudaoKind ?? props.kind) as DocSdtControlKind) || 'text';
  const alias = String(props.alias || props.tag || '控件');
  const tag = String(props.tag || range.rangeId);
  const lock = (props.lock as DocSdtLockPolicy) || 'unlocked';
  const bindingPath =
    (typeof props.bindingPath === 'string' && props.bindingPath) ||
    props.dataBinding?.xpath ||
    undefined;
  const showingPlaceholder = Boolean(props.showingPlaceholder);
  const visualChrome = props.visualChrome as DocSdtVisualChrome | undefined;
  const prefix = typeof props.prefix === 'string' ? props.prefix : undefined;
  const postfix = typeof props.postfix === 'string' ? props.postfix : undefined;
  const validatorPreset = props.validatorPreset as DocSdtValidatorPreset | undefined;
  const validatorPattern = typeof props.validatorPattern === 'string' ? props.validatorPattern : undefined;
  const validatorMessage = typeof props.validatorMessage === 'string' ? props.validatorMessage : undefined;
  const editableRoles = Array.isArray(props.editableRoles)
    ? (props.editableRoles as string[]).filter((r) => typeof r === 'string' && r.trim().length > 0)
    : undefined;

  const displayText = body.dataStream
    .slice(range.startIndex, range.endIndex + 1)
    .replace(/[\r\n\u0000-\u001F]/g, '');
  const coreDisplayText = stripSdtAffixes(displayText, { visualChrome, prefix, postfix });

  let value: string | boolean = '';
  if (kind === 'checkbox') {
    value = Boolean(props.checkbox?.checked || displayText.startsWith('☑'));
  } else if (showingPlaceholder) {
    value = '';
  } else if (kind === 'radio') {
    if (typeof props.sdtValue === 'string' && props.sdtValue) {
      value = props.sdtValue;
    } else {
      const m = displayText.match(/◉\s*([^\s○◉]+)/);
      const hit = m ? (props.listItems ?? []).find((it) => it.displayText === m[1] || it.value === m[1]) : undefined;
      value = hit?.value ?? (m?.[1] || '');
    }
  } else if (kind === 'cascader') {
    if (typeof props.sdtValue === 'string' && props.sdtValue) {
      value = props.sdtValue;
    } else {
      const sep = typeof props.cascaderSeparator === 'string' ? props.cascaderSeparator : ' / ';
      const resolvedPath = resolveCascaderPath(
        Array.isArray(props.cascaderOptions) ? (props.cascaderOptions as IDocCascaderNode[]) : undefined,
        coreDisplayText,
        sep
      );
      value = resolvedPath.valueText || coreDisplayText;
    }
  } else if (kind === 'multiSelect') {
    if (typeof props.sdtValue === 'string' && props.sdtValue) {
      value = props.sdtValue;
    } else {
      const stripped = coreDisplayText.replace(/^☑\s*/, '');
      const parts = stripped.split(/[、,，]/).map((s) => s.trim()).filter(Boolean);
      value = parts
        .map((lbl) => (props.listItems ?? []).find((it) => it.displayText === lbl)?.value ?? lbl)
        .join(',');
    }
  } else if (kind === 'dateRange') {
    value =
      (typeof props.sdtValue === 'string' && props.sdtValue) ||
      props.date?.fullDate ||
      coreDisplayText;
  } else if (kind === 'date') {
    value = props.date?.fullDate || coreDisplayText;
  } else if (kind === 'dropDownList' || kind === 'comboBox') {
    const matched = (props.listItems ?? []).find((it) => it.displayText === coreDisplayText);
    value = matched?.value ?? coreDisplayText;
  } else {
    value = coreDisplayText;
  }

  const highlightRules = Array.isArray(props.highlightRules)
    ? (props.highlightRules as IDocSdtHighlightRule[])
    : undefined;
  const matchedHighlight = !showingPlaceholder
    ? matchSdtHighlightRule(highlightRules, `${displayText} ${String(value)}`)
    : undefined;

  return {
    id: range.rangeId,
    kind,
    alias,
    tag,
    ...(typeof props.conceptId === 'string' && props.conceptId ? { conceptId: props.conceptId } : {}),
    ...(typeof props.deletable === 'boolean' ? { deletable: props.deletable } : {}),
    ...(Array.isArray(props.cascaderOptions)
      ? { cascaderOptions: Tools.deepClone(props.cascaderOptions as IDocCascaderNode[]) }
      : {}),
    ...(typeof props.cascaderSeparator === 'string'
      ? { cascaderSeparator: props.cascaderSeparator }
      : {}),
    placeholder: props.placeholder,
    bindingPath,
    required: Boolean(props.required),
    lock,
    checked: kind === 'checkbox' ? Boolean(value) : undefined,
    dateFormat: props.date?.format || 'YYYY-MM-DD',
    listItems: props.listItems,
    highlightRules,
    visibleIf: typeof props.visibleIf === 'string' ? props.visibleIf : undefined,
    computedExpr: typeof props.computedExpr === 'string' ? props.computedExpr : undefined,
    min: typeof props.min === 'number' ? props.min : undefined,
    max: typeof props.max === 'number' ? props.max : undefined,
    zoneLock: props.zoneLock as IDocSdtControlSpec['zoneLock'],
    visualChrome,
    prefix,
    postfix,
    validatorPreset,
    validatorPattern,
    validatorMessage,
    editableRoles,
    templateText: typeof props.templateText === 'string' ? props.templateText : undefined,
    startIndex: range.startIndex,
    endIndex: range.endIndex,
    displayText,
    value,
    showingPlaceholder,
    matchedHighlight,
  };
}

/**
 * Evaluates role-scoped co-signing edit permission in `'form'` mode:
 * when `activeRole` is set in `'form'` mode, only controls with empty/undefined `editableRoles`
 * or `editableRoles` including `activeRole` may be edited.
 */
export function canRoleEditSdtControl(
  ctrl: Pick<IDocSdtControlSpec, 'editableRoles'>,
  mode: DocWorkMode,
  activeRole?: string
): boolean {
  if (mode === 'view') return false;
  if (mode !== 'form') return true;
  const cleanRole = activeRole?.trim();
  if (!cleanRole) return true;
  if (!ctrl.editableRoles || ctrl.editableRoles.length === 0) return true;
  return ctrl.editableRoles.includes(cleanRole);
}

const VALIDATOR_PRESET_REGEX: Record<Exclude<DocSdtValidatorPreset, 'regex'>, { re: RegExp; defaultLabel: string }> = {
  idCard: {
    re: /^(?:[1-9]\d{5}(?:18|19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx]|[1-9]\d{7}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3})$/,
    defaultLabel: '身份证号格式不正确（需为18位或15位合法身份证号）',
  },
  mobile: {
    re: /^(?:\+?86[-\s]?)?1[3-9]\d{9}$/,
    defaultLabel: '手机号格式不正确（需为中国大陆11位手机号）',
  },
  creditCode: {
    re: /^[0-9A-HJ-NPQRTUWXY]{2}\d{6}[0-9A-HJ-NPQRTUWXY]{10}$/i,
    defaultLabel: '统一社会信用代码格式不正确（需为18位信用代码）',
  },
  email: {
    re: /^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$/,
    defaultLabel: '电子邮箱格式不正确',
  },
  postalCode: {
    re: /^\d{6}$/,
    defaultLabel: '邮政编码格式不正确（需为6位数字）',
  },
};

export function validateSdtValueBySpec(
  ctrl: Pick<IDocSdtControlSpec, 'alias' | 'validatorPreset' | 'validatorPattern' | 'validatorMessage'>,
  rawValue: string
): string | null {
  const val = rawValue.trim();
  if (!val) return null;

  if (ctrl.validatorPreset && ctrl.validatorPreset !== 'regex') {
    const presetCfg = VALIDATOR_PRESET_REGEX[ctrl.validatorPreset];
    if (presetCfg && !presetCfg.re.test(val)) {
      return ctrl.validatorMessage || `「${ctrl.alias}」${presetCfg.defaultLabel}`;
    }
  }

  if (ctrl.validatorPattern?.trim()) {
    try {
      const customRe = new RegExp(ctrl.validatorPattern.trim());
      if (!customRe.test(val)) {
        return ctrl.validatorMessage || `「${ctrl.alias}」格式不符合校验规则 (${ctrl.validatorPattern})`;
      }
    } catch {
      return `「${ctrl.alias}」自定义校验正则语法有误`;
    }
  }

  return null;
}

export function listDocSdtControls(snapshot: IDocumentData | null | undefined): IDocResolvedSdtControl[] {
  const body = snapshot?.body;
  if (!body?.customRanges?.length) return [];
  const result: IDocResolvedSdtControl[] = [];
  for (const range of body.customRanges) {
    const parsed = parseSdtRangeToResolved(body, range);
    if (parsed) result.push(parsed);
  }
  return result.sort((a, b) => a.startIndex - b.startIndex);
}

export function extractDocFormValues(snapshot: IDocumentData | null | undefined): Record<string, string | boolean> {
  const controls = listDocSdtControls(snapshot);
  const out: Record<string, string | boolean> = {};
  for (const ctrl of controls) {
    const key = ctrl.tag || ctrl.bindingPath || ctrl.id;
    out[key] = ctrl.value;
  }
  return out;
}

export function validateDocForm(snapshot: IDocumentData | null | undefined): IDocFormValidationResult {
  const effectiveSnap =
    snapshot && snapshot.body && readDocTemplateMetadataFromSnapshot(snapshot).cascadeRules?.length
      ? evaluateDocCascadeRules(snapshot).snapshot
      : snapshot;
  const controls = listDocSdtControls(effectiveSnap);
  const values = extractDocFormValues(effectiveSnap);
  const issues: IDocFormValidationIssue[] = [];
  const riskAlerts: IDocRiskAlertItem[] = [];

  for (const ctrl of controls) {
    const isEmpty =
      ctrl.kind === 'checkbox'
        ? ctrl.value !== true
        : ctrl.showingPlaceholder || String(ctrl.value).trim() === '';

    if (ctrl.required && isEmpty) {
      issues.push({
        controlId: ctrl.id,
        alias: ctrl.alias,
        tag: ctrl.tag,
        message: `必填项「${ctrl.alias}」尚未填写`,
      });
    }

    if (ctrl.kind === 'number' && !isEmpty) {
      const num = Number(String(ctrl.value).replace(/,/g, '').trim());
      if (Number.isNaN(num)) {
        issues.push({
          controlId: ctrl.id,
          alias: ctrl.alias,
          tag: ctrl.tag,
          message: `数值项「${ctrl.alias}」必须为有效数字`,
        });
      } else {
        if (typeof ctrl.min === 'number' && num < ctrl.min) {
          issues.push({
            controlId: ctrl.id,
            alias: ctrl.alias,
            tag: ctrl.tag,
            message: `数值项「${ctrl.alias}」不能小于 ${ctrl.min}`,
          });
        }
        if (typeof ctrl.max === 'number' && num > ctrl.max) {
          issues.push({
            controlId: ctrl.id,
            alias: ctrl.alias,
            tag: ctrl.tag,
            message: `数值项「${ctrl.alias}」不能大于 ${ctrl.max}`,
          });
        }
      }
    }

    if (ctrl.kind === 'dateRange' && !isEmpty) {
      const pair = parseDateRangePair(String(ctrl.value));
      if (pair && pair.startIso > pair.endIso) {
        issues.push({
          controlId: ctrl.id,
          alias: ctrl.alias,
          tag: ctrl.tag,
          message: ctrl.validatorMessage || `日期区间「${ctrl.alias}」结束日期不能早于开始日期`,
        });
      }
    }

    if (!isEmpty && typeof ctrl.value === 'string') {
      const fmtError = validateSdtValueBySpec(ctrl, ctrl.value);
      if (fmtError) {
        issues.push({
          controlId: ctrl.id,
          alias: ctrl.alias,
          tag: ctrl.tag,
          message: fmtError,
        });
      }
    }

    if (ctrl.matchedHighlight) {
      riskAlerts.push({
        controlId: ctrl.id,
        alias: ctrl.alias,
        tag: ctrl.tag,
        keyword: ctrl.matchedHighlight.keyword,
        level: ctrl.matchedHighlight.level ?? 'danger',
        message:
          ctrl.matchedHighlight.message ||
          `风控告警：「${ctrl.alias}」触发敏感词「${ctrl.matchedHighlight.keyword}」`,
        value: String(ctrl.displayText || ctrl.value),
      });
    }
  }

  return {
    valid: issues.length === 0,
    issues,
    riskAlerts,
    values,
  };
}

/**
 * Replaces `[start, endInclusive]` inside `body` with `replacementText`, accurately shifting
 * all paragraph, sectionBreak, textRun, customRange, customBlock, and table indices.
 */
export function spliceDocumentBodySpan(
  sourceBody: IDocumentBody,
  start: number,
  endInclusive: number,
  replacementText: string,
  options?: {
    targetRangeId?: string;
    updatedRangeProperties?: Record<string, unknown>;
    textStyle?: ITextStyle;
  }
): IDocumentBody {
  const body = Tools.deepClone(sourceBody);
  const oldLen = endInclusive >= start ? endInclusive - start + 1 : 0;
  const newLen = replacementText.length;
  const delta = newLen - oldLen;

  body.dataStream =
    body.dataStream.slice(0, start) +
    replacementText +
    body.dataStream.slice(start + oldLen);

  if (body.paragraphs) {
    body.paragraphs = body.paragraphs.map((p) => ({
      ...p,
      startIndex: p.startIndex >= start + oldLen ? p.startIndex + delta : p.startIndex,
    }));
  }

  if (body.sectionBreaks) {
    body.sectionBreaks = body.sectionBreaks.map((s) => ({
      ...s,
      startIndex: s.startIndex >= start + oldLen ? s.startIndex + delta : s.startIndex,
    }));
  }

  if (body.customBlocks) {
    body.customBlocks = body.customBlocks.map((b) => ({
      ...b,
      startIndex: b.startIndex >= start + oldLen ? b.startIndex + delta : b.startIndex,
    }));
  }

  if (body.tables) {
    body.tables = body.tables.map((t) => ({
      ...t,
      startIndex: t.startIndex >= start + oldLen ? t.startIndex + delta : t.startIndex,
      endIndex: t.endIndex > start ? t.endIndex + delta : t.endIndex,
    }));
  }

  if (body.customRanges) {
    body.customRanges = body.customRanges.map((r) => {
      if (options?.targetRangeId && r.rangeId === options.targetRangeId) {
        return {
          ...r,
          startIndex: start,
          endIndex: start + Math.max(0, newLen - 1),
          properties: options.updatedRangeProperties ?? r.properties,
        };
      }
      if (r.startIndex >= start + oldLen) {
        return {
          ...r,
          startIndex: r.startIndex + delta,
          endIndex: r.endIndex + delta,
        };
      }
      if (
        oldLen > 0
          ? r.startIndex <= start && r.endIndex >= endInclusive
          : start > r.startIndex && start <= r.endIndex
      ) {
        return {
          ...r,
          endIndex: r.endIndex + delta,
        };
      }
      return r;
    });
  }

  const shiftedRuns: ITextRun[] = [];
  for (const run of body.textRuns ?? []) {
    if (run.ed <= start) {
      shiftedRuns.push(run);
    } else if (run.st >= start + oldLen) {
      shiftedRuns.push({
        ...run,
        st: run.st + delta,
        ed: run.ed + delta,
      });
    } else {
      if (run.st < start) {
        shiftedRuns.push({
          ...run,
          ed: start,
        });
      }
      if (!options?.textStyle && newLen > 0) {
        shiftedRuns.push({
          ...run,
          st: start,
          ed: start + newLen,
        });
      }
      if (run.ed > start + oldLen) {
        shiftedRuns.push({
          ...run,
          st: start + newLen,
          ed: run.ed + delta,
        });
      }
    }
  }

  if (options?.textStyle && newLen > 0) {
    shiftedRuns.push({
      st: start,
      ed: start + newLen,
      ts: options.textStyle,
    });
  }

  shiftedRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
  body.textRuns = shiftedRuns.filter((r) => r.ed > r.st);

  return body;
}

/**
 * Inserts a new `CustomRangeType.SDT` control at `rawOffset` in `sourceBody`.
 */
export function insertSdtControlIntoBody(
  sourceBody: IDocumentBody,
  rawOffset: number,
  spec: Partial<IDocSdtControlSpec>,
  initialValue?: string | boolean
): { body: IDocumentBody; controlId: string; endOffset: number } {
  const maxInsertOffset = Math.max(0, sourceBody.dataStream.length - 2);
  let insertAt = Math.min(Math.max(0, rawOffset), maxInsertOffset);

  for (const existing of sourceBody.customRanges ?? []) {
    if (insertAt > existing.startIndex && insertAt <= existing.endIndex) {
      insertAt = Math.min(existing.endIndex + 1, maxInsertOffset);
    }
  }

  const controlId = spec.id || `sdt_${generateRandomId(6)}`;
  const kind: DocSdtControlKind = spec.kind ?? 'text';
  const alias = spec.alias ?? '文本控件';
  const lock: DocSdtLockPolicy = spec.lock ?? 'sdtLocked';

  const { text, showingPlaceholder, normalizedValue } = formatSdtDisplayText(
    {
      kind,
      alias,
      placeholder: spec.placeholder,
      dateFormat: spec.dateFormat,
      listItems: spec.listItems,
      cascaderOptions: spec.cascaderOptions,
      cascaderSeparator: spec.cascaderSeparator,
      visualChrome: spec.visualChrome,
      prefix: spec.prefix,
      postfix: spec.postfix,
    },
    initialValue
  );

  const properties = buildSdtPropertiesFromSpec(
    { ...spec, id: controlId, kind, alias, lock },
    showingPlaceholder,
    normalizedValue
  );
  const matchedHighlight = !showingPlaceholder
    ? matchSdtHighlightRule(spec.highlightRules, `${text} ${String(normalizedValue)}`)
    : undefined;
  const style = computeSdtVisualStyle(
    kind,
    lock,
    showingPlaceholder,
    Boolean(spec.bindingPath),
    matchedHighlight,
    spec.visualChrome
  );

  const nextBody = spliceDocumentBodySpan(sourceBody, insertAt, insertAt - 1, text, {
    textStyle: style,
  });

  if (!nextBody.customRanges) {
    nextBody.customRanges = [];
  }
  nextBody.customRanges.push({
    rangeId: controlId,
    rangeType: CustomRangeType.SDT,
    startIndex: insertAt,
    endIndex: insertAt + text.length - 1,
    wholeEntity: kind === 'checkbox' || kind === 'radio',
    properties,
  });
  nextBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  return {
    body: nextBody,
    controlId,
    endOffset: insertAt + text.length,
  };
}

interface IParsedTableCellSpan {
  cellStart: number;
  cellEndInclusive: number;
  contentStart: number;
  /** End index right before trailing `\r\n` inside the cell */
  textEndExclusive: number;
  rawText: string;
}

interface IParsedTableRowSpan {
  rowIndex: number;
  rowStart: number;
  rowEndInclusive: number;
  cells: IParsedTableCellSpan[];
}

export function parseTableRowsInStream(
  dataStream: string,
  tableStartIndex: number,
  tableEndExclusive: number
): IParsedTableRowSpan[] {
  const rows: IParsedTableRowSpan[] = [];
  let tableDepth = 0;
  let rowDepth = 0;
  let cellDepth = 0;
  let curRowStart = -1;
  let curCellStart = -1;
  let curCells: IParsedTableCellSpan[] = [];

  const limit = Math.min(dataStream.length, tableEndExclusive);
  for (let i = tableStartIndex; i < limit; i++) {
    const ch = dataStream[i];
    if (ch === DataStreamTreeTokenType.TABLE_START) {
      tableDepth++;
    } else if (ch === DataStreamTreeTokenType.TABLE_END) {
      tableDepth--;
      if (tableDepth <= 0) break;
    } else if (tableDepth === 1) {
      if (ch === DataStreamTreeTokenType.TABLE_ROW_START) {
        rowDepth++;
        if (rowDepth === 1) {
          curRowStart = i;
          curCells = [];
        }
      } else if (ch === DataStreamTreeTokenType.TABLE_ROW_END) {
        if (rowDepth === 1 && curRowStart >= 0) {
          rows.push({
            rowIndex: rows.length,
            rowStart: curRowStart,
            rowEndInclusive: i,
            cells: curCells,
          });
          curRowStart = -1;
        }
        rowDepth = Math.max(0, rowDepth - 1);
      } else if (rowDepth === 1) {
        if (ch === DataStreamTreeTokenType.TABLE_CELL_START) {
          cellDepth++;
          if (cellDepth === 1) {
            curCellStart = i;
          }
        } else if (ch === DataStreamTreeTokenType.TABLE_CELL_END) {
          if (cellDepth === 1 && curCellStart >= 0) {
            const inner = dataStream.slice(curCellStart + 1, i);
            let trailLen = 0;
            if (inner.endsWith('\r\n')) trailLen = 2;
            else if (inner.endsWith('\r') || inner.endsWith('\n')) trailLen = 1;
            const textEndExclusive = i - trailLen;
            curCells.push({
              cellStart: curCellStart,
              cellEndInclusive: i,
              contentStart: curCellStart + 1,
              textEndExclusive,
              rawText: dataStream.slice(curCellStart + 1, textEndExclusive),
            });
            curCellStart = -1;
          }
          cellDepth = Math.max(0, cellDepth - 1);
        }
      }
    }
  }
  return rows;
}

/**
 * Inspects all Univer `1.6.2` tables in `snapshot` and resolves row-level loop configurations.
 */
export function listDocTables(snapshot: Partial<IDocumentData> | null | undefined): IDocTableSummary[] {
  const body = snapshot?.body;
  if (!body?.tables?.length) return [];
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const loops = meta.tableRowLoops ?? {};

  return body.tables.map((tbl) => {
    const parsedRows = parseTableRowsInStream(body.dataStream, tbl.startIndex, tbl.endIndex);
    const tblDef = snapshot?.tableSource?.[tbl.tableId];
    const colCount =
      tblDef?.tableColumns?.length ||
      Math.max(0, ...parsedRows.map((r) => r.cells.length));
    const headerRowCount = resolveTableHeaderRowCount(snapshot, tbl.tableId);
    const repeatHeaderRow = headerRowCount > 0;

    return {
      tableId: tbl.tableId,
      startIndex: tbl.startIndex,
      endIndex: tbl.endIndex,
      rowCount: parsedRows.length,
      colCount,
      repeatHeaderRow,
      headerRowCount,
      rows: parsedRows.map((r) => ({
        rowIndex: r.rowIndex,
        cellTexts: r.cells.map((c) => c.rawText.replace(/[\r\n\u0000-\u001F]/g, '')),
        loopConfig: loops[`${tbl.tableId}:${r.rowIndex}`],
      })),
    };
  });
}

function replaceRowCellTokens(
  rawCellText: string,
  listKey: string,
  itemObj: Record<string, unknown> | null,
  rowSeqIndex: number,
  rootData: Record<string, unknown>
): string {
  return rawCellText.replace(ANY_DATASET_DOT_TOKEN_RE, (full, _hash, setKey: string, fieldPath: string) => {
    if (setKey === listKey) {
      if (!itemObj) return '';
      if (fieldPath === '_index') return String(rowSeqIndex + 1);
      const val = resolvePathValue(itemObj, fieldPath);
      return val == null ? '' : String(val);
    }
    const rootVal = resolvePathValue(rootData, `${setKey}.${fieldPath}`);
    if (rootVal !== undefined && rootVal !== null && typeof rootVal !== 'object') {
      return String(rootVal);
    }
    return full;
  });
}

/**
 * Expands detail table rows (`body.tables` + `snapshot.tableSource`) in-place on `nextSnapshot`
 * with full support for `0 / 1 / N` rows, `repeatHeaderRow` (`tblHeader`), merged cell metadata,
 * and both `${#items.field}` and AJ-style `#{set.field}` (including Chinese & hyphenated keys).
 */
function expandDocTableRowLoopsInPlace(
  nextSnapshot: IDocumentData,
  data: Record<string, unknown>,
  explicitLoops?: Record<string, IDocTableRowLoopConfig>
): void {
  const body = nextSnapshot.body;
  if (!body?.tables?.length) return;

  const snapMeta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const loopMap: Record<string, IDocTableRowLoopConfig> = {
    ...(snapMeta.tableRowLoops ?? {}),
    ...(explicitLoops ?? {}),
  };

  // Process tables from bottom to top so earlier table offsets remain unaffected
  for (let tIdx = body.tables.length - 1; tIdx >= 0; tIdx--) {
    const tblRef = body.tables[tIdx];
    const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
    if (parsedRows.length === 0) continue;

    const tblSource: ITable | undefined = nextSnapshot.tableSource?.[tblRef.tableId];

    // Process rows from bottom to top within this table
    for (let rIdx = parsedRows.length - 1; rIdx >= 0; rIdx--) {
      const rowSpan = parsedRows[rIdx];
      const explicitCfg = loopMap[`${tblRef.tableId}:${rIdx}`];

      let detectedListKey = explicitCfg?.listKey ?? '';
      if (!detectedListKey) {
        const joinedCells = rowSpan.cells.map((c) => c.rawText).join(' ');
        EXPLICIT_LIST_TOKEN_RE.lastIndex = 0;
        const explicitMatch = EXPLICIT_LIST_TOKEN_RE.exec(joinedCells);
        if (explicitMatch) {
          detectedListKey = explicitMatch[1];
        } else {
          ANY_DATASET_DOT_TOKEN_RE.lastIndex = 0;
          let tokMatch: RegExpExecArray | null;
          while ((tokMatch = ANY_DATASET_DOT_TOKEN_RE.exec(joinedCells)) !== null) {
            const candidateSet = tokMatch[2];
            if (Array.isArray(data[candidateSet])) {
              detectedListKey = candidateSet;
              break;
            }
          }
        }
      }

      if (!detectedListKey) continue;

      const rawItems = data[detectedListKey];
      const items: Array<Record<string, unknown>> = Array.isArray(rawItems)
        ? (rawItems as Array<Record<string, unknown>>)
        : [];
      const emptyStrategy = explicitCfg?.emptyStrategy ?? 'keep-blank';
      const repeatHeader = explicitCfg?.repeatHeaderRow ?? true;

      if (repeatHeader && tblSource?.tableRows?.[0] && rIdx > 0) {
        tblSource.tableRows[0] = {
          ...tblSource.tableRows[0],
          isFirstRow: BooleanNumber.TRUE,
          repeatHeaderRow: BooleanNumber.TRUE,
        };
      }

      // Case A: 0 items + 'remove' (when table has at least 1 other row so table stays valid)
      if (items.length === 0 && emptyStrategy === 'remove' && parsedRows.length > 1) {
        const removeStart = rowSpan.rowStart;
        const removeEnd = rowSpan.rowEndInclusive;
        const removedLen = removeEnd - removeStart + 1;

        body.dataStream =
          body.dataStream.slice(0, removeStart) + body.dataStream.slice(removeEnd + 1);
        body.paragraphs = (body.paragraphs ?? [])
          .filter((p) => p.startIndex < removeStart || p.startIndex > removeEnd)
          .map((p) => ({
            ...p,
            startIndex: p.startIndex > removeEnd ? p.startIndex - removedLen : p.startIndex,
          }));
        body.sectionBreaks = (body.sectionBreaks ?? [])
          .filter((s) => s.startIndex < removeStart || s.startIndex > removeEnd)
          .map((s) => ({
            ...s,
            startIndex: s.startIndex > removeEnd ? s.startIndex - removedLen : s.startIndex,
          }));
        body.customBlocks = (body.customBlocks ?? [])
          .filter((b) => b.startIndex < removeStart || b.startIndex > removeEnd)
          .map((b) => ({
            ...b,
            startIndex: b.startIndex > removeEnd ? b.startIndex - removedLen : b.startIndex,
          }));
        body.customRanges = (body.customRanges ?? [])
          .filter((r) => r.endIndex < removeStart || r.startIndex > removeEnd)
          .map((r) =>
            r.startIndex > removeEnd
              ? { ...r, startIndex: r.startIndex - removedLen, endIndex: r.endIndex - removedLen }
              : r
          );
        body.textRuns = (body.textRuns ?? [])
          .filter((tr) => tr.ed <= removeStart || tr.st > removeEnd)
          .map((tr) =>
            tr.st > removeEnd ? { ...tr, st: tr.st - removedLen, ed: tr.ed - removedLen } : tr
          );
        body.tables = body.tables.map((t, idx) => {
          if (idx === tIdx) return { ...t, endIndex: t.endIndex - removedLen };
          if (t.startIndex >= removeEnd) {
            return { ...t, startIndex: t.startIndex - removedLen, endIndex: t.endIndex - removedLen };
          }
          return t;
        });
        if (tblSource?.tableRows?.[rIdx]) {
          tblSource.tableRows.splice(rIdx, 1);
        }
        continue;
      }

      // Case B: 0 items ('keep-blank' / 'placeholder') OR 1..N items
      const effectiveRows: Array<Record<string, unknown> | null> =
        items.length > 0 ? items : [null];

      // Capture representative cell styles from original row
      const cellStyles = rowSpan.cells.map((cell) => {
        const hitRun = (body.textRuns ?? []).find(
          (tr) => tr.st <= cell.contentStart && tr.ed > cell.contentStart
        );
        return hitRun?.ts;
      });
      const templateCellParas = rowSpan.cells.map((cell) =>
        (body.paragraphs ?? []).find(
          (p) => p.startIndex >= cell.contentStart && p.startIndex < cell.cellEndInclusive
        )
      );

      let builtStream = '';
      const builtParas: IParagraph[] = [];
      const builtSections: ISectionBreak[] = [];
      const builtRuns: ITextRun[] = [];
      const baseInsertOffset = rowSpan.rowStart;

      effectiveRows.forEach((itemObj, cloneIdx) => {
        builtStream += DataStreamTreeTokenType.TABLE_ROW_START;
        rowSpan.cells.forEach((cell, cIdx) => {
          builtStream += DataStreamTreeTokenType.TABLE_CELL_START;
          const cellTextStart = baseInsertOffset + builtStream.length;
          let cellText: string;
          if (itemObj === null && emptyStrategy === 'placeholder') {
            cellText = cIdx === 0 ? explicitCfg?.emptyPlaceholderText || '暂无明细数据' : '';
          } else {
            cellText = replaceRowCellTokens(cell.rawText, detectedListKey, itemObj, cloneIdx, data);
          }

          builtStream += cellText;
          const cellTextEnd = baseInsertOffset + builtStream.length;
          if (cellStyles[cIdx] && cellTextEnd > cellTextStart) {
            builtRuns.push({
              st: cellTextStart,
              ed: cellTextEnd,
              ts: Tools.deepClone(cellStyles[cIdx]!),
            });
          }

          // Preserve exact Paragraph (`\r`) + SectionBreak (`\n`) sentinels per cell
          const pOffset = baseInsertOffset + builtStream.length;
          builtStream += DataStreamTreeTokenType.PARAGRAPH;
          const tplPara = templateCellParas[cIdx];
          builtParas.push({
            ...(tplPara ? Tools.deepClone(tplPara) : {}),
            paragraphId:
              cloneIdx === 0 && tplPara?.paragraphId
                ? tplPara.paragraphId
                : `p_tr_${generateRandomId(6)}`,
            startIndex: pOffset,
          });

          const sOffset = baseInsertOffset + builtStream.length;
          builtStream += DataStreamTreeTokenType.SECTION_BREAK;
          builtSections.push({
            sectionId: `s_tr_${generateRandomId(6)}`,
            startIndex: sOffset,
          });

          builtStream += DataStreamTreeTokenType.TABLE_CELL_END;
        });
        builtStream += DataStreamTreeTokenType.TABLE_ROW_END;
      });

      const oldStart = rowSpan.rowStart;
      const oldEnd = rowSpan.rowEndInclusive;
      const oldLen = oldEnd - oldStart + 1;
      const delta = builtStream.length - oldLen;

      body.dataStream =
        body.dataStream.slice(0, oldStart) + builtStream + body.dataStream.slice(oldEnd + 1);

      body.paragraphs = [
        ...(body.paragraphs ?? []).filter((p) => p.startIndex < oldStart),
        ...builtParas,
        ...(body.paragraphs ?? [])
          .filter((p) => p.startIndex > oldEnd)
          .map((p) => ({ ...p, startIndex: p.startIndex + delta })),
      ].sort((a, b) => a.startIndex - b.startIndex);

      body.sectionBreaks = [
        ...(body.sectionBreaks ?? []).filter((s) => s.startIndex < oldStart),
        ...builtSections,
        ...(body.sectionBreaks ?? [])
          .filter((s) => s.startIndex > oldEnd)
          .map((s) => ({ ...s, startIndex: s.startIndex + delta })),
      ].sort((a, b) => a.startIndex - b.startIndex);

      body.customBlocks = (body.customBlocks ?? []).map((b) =>
        b.startIndex > oldEnd ? { ...b, startIndex: b.startIndex + delta } : b
      );

      body.customRanges = (body.customRanges ?? [])
        .filter((r) => r.endIndex < oldStart || r.startIndex > oldEnd)
        .map((r) =>
          r.startIndex > oldEnd
            ? { ...r, startIndex: r.startIndex + delta, endIndex: r.endIndex + delta }
            : r
        );

      const nextRuns: ITextRun[] = [];
      for (const tr of body.textRuns ?? []) {
        if (tr.ed <= oldStart) {
          nextRuns.push(tr);
        } else if (tr.st > oldEnd) {
          nextRuns.push({ ...tr, st: tr.st + delta, ed: tr.ed + delta });
        } else if (tr.st < oldStart) {
          nextRuns.push({ ...tr, ed: oldStart });
        }
      }
      nextRuns.push(...builtRuns);
      nextRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
      body.textRuns = nextRuns.filter((r) => r.ed > r.st);

      body.tables = body.tables.map((t, idx) => {
        if (idx === tIdx) return { ...t, endIndex: t.endIndex + delta };
        if (t.startIndex > oldEnd) {
          return { ...t, startIndex: t.startIndex + delta, endIndex: t.endIndex + delta };
        }
        return t;
      });

      if (tblSource?.tableRows?.[rIdx]) {
        const tplRow = tblSource.tableRows[rIdx];
        const clonedRowDefs: ITableRow[] = effectiveRows.map(() => {
          const cloned = Tools.deepClone(tplRow);
          cloned.isFirstRow = BooleanNumber.FALSE;
          cloned.repeatHeaderRow = BooleanNumber.FALSE;
          return cloned;
        });
        tblSource.tableRows.splice(rIdx, 1, ...clonedRowDefs);
      }
    }
  }
}

export function evaluateVisibleIfCondition(expr: string, data: Record<string, unknown>): boolean {
  const trimmed = expr.trim();
  if (!trimmed) return true;

  if (trimmed.includes('||')) {
    return trimmed.split('||').some((part) => evaluateVisibleIfCondition(part, data));
  }
  if (trimmed.includes('&&')) {
    return trimmed.split('&&').every((part) => evaluateVisibleIfCondition(part, data));
  }

  const cmpMatch = trimmed.match(/^(.+?)\s*(===|!==|==|!=|>=|<=|>|<)\s*(.+)$/);
  if (cmpMatch) {
    const [, rawLeft, op, rawRight] = cmpMatch;
    const rawKey = rawLeft.trim();
    const leftVal = resolvePathValue(data, rawKey);
    const displayMap = (data.__displayMap ?? {}) as Record<string, string>;
    const altDisplay = displayMap[rawKey];
    const rightClean = rawRight.trim().replace(/^['"]|['"]$/g, '');
    if (op === '==' || op === '===' || op === '!=' || op === '!==') {
      const leftStr =
        leftVal !== undefined
          ? leftVal == null
            ? ''
            : String(leftVal).trim()
          : String(evalNumericDocExpression(rawKey, data) ?? '').trim();
      const matched =
        leftStr === rightClean || (typeof altDisplay === 'string' && altDisplay.trim() === rightClean);
      return op === '==' || op === '===' ? matched : !matched;
    }
    const leftNum =
      leftVal !== undefined
        ? Number(String(leftVal ?? '').replace(/[¥￥$,，\s]/g, ''))
        : (evalNumericDocExpression(rawKey, data) ?? Number.NaN);
    const rightResolved = resolvePathValue(data, rightClean);
    const rightNum =
      rightResolved !== undefined
        ? Number(String(rightResolved ?? '').replace(/[¥￥$,，\s]/g, ''))
        : Number.isFinite(Number(rightClean.replace(/[¥￥$,，\s]/g, '')))
          ? Number(rightClean.replace(/[¥￥$,，\s]/g, ''))
          : (evalNumericDocExpression(rightClean, data) ?? Number.NaN);
    if (Number.isNaN(leftNum) || Number.isNaN(rightNum)) return true;
    if (op === '>=') return leftNum >= rightNum;
    if (op === '<=') return leftNum <= rightNum;
    if (op === '>') return leftNum > rightNum;
    if (op === '<') return leftNum < rightNum;
  }

  if (trimmed.startsWith('!')) {
    const v = resolvePathValue(data, trimmed.slice(1).trim());
    return !v || v === 'false' || v === '0';
  }
  const v = resolvePathValue(data, trimmed);
  return Boolean(v && v !== 'false' && v !== '0');
}

/**
 * Compiles and fills all dataset-bound SDT controls, table detail row loops, paragraph loops,
 * conditional `visibleIf` clauses, in-table formulas, and `${field.path}` / `#{field.path}` expressions in `snapshot`.
 */
export function fillDatasetIntoDocSnapshot(
  snapshot: IDocumentData,
  data: Record<string, unknown>,
  options?: {
    tableRowLoops?: Record<string, IDocTableRowLoopConfig>;
    /** Optional output array receiving `[start, end)` character spans of dynamically resolved `${...}` / `#{...}` values */
    dynamicFieldSpansOut?: Array<{ start: number; end: number }>;
  }
): IDocumentData {
  const nextSnapshot = Tools.deepClone(snapshot);
  if (!nextSnapshot.body) return nextSnapshot;

  // 1. Expand table row loops first (`#{set.field}` / `${#items.field}` inside table rows)
  expandDocTableRowLoopsInPlace(nextSnapshot, data, options?.tableRowLoops);

  // 2. Fill all bound SDT controls (and prune hidden `visibleIf` controls)
  const controls = listDocSdtControls(nextSnapshot);
  let workingBody = nextSnapshot.body;

  for (const ctrl of controls) {
    const currentRange = workingBody.customRanges?.find((r) => r.rangeId === ctrl.id);
    if (!currentRange) continue;

    if (ctrl.visibleIf && !evaluateVisibleIfCondition(ctrl.visibleIf, data)) {
      workingBody = spliceDocumentBodySpan(
        workingBody,
        currentRange.startIndex,
        currentRange.endIndex,
        ''
      );
      workingBody.customRanges = (workingBody.customRanges ?? []).filter((r) => r.rangeId !== ctrl.id);
      continue;
    }

    const key = ctrl.bindingPath || ctrl.tag;
    const resolved = resolvePathValue(data, key) ?? data[ctrl.tag];
    if (resolved === undefined) continue;

    if (ctrl.kind === 'repeatingSection' && Array.isArray(resolved)) {
      const metaSnap = readDocTemplateMetadataFromSnapshot(nextSnapshot);
      const repSpec = metaSnap.repeatingSections?.[ctrl.id];
      const tplText = ctrl.templateText || repSpec?.templateText || ctrl.displayText;
      const expanded = expandRepeatingSectionTemplate(
        tplText,
        key,
        resolved,
        data,
        repSpec?.emptyText ?? ''
      );
      const nextProps = buildSdtPropertiesFromSpec(
        { ...ctrl, templateText: tplText },
        expanded.length === 0,
        expanded
      );
      const style = computeSdtVisualStyle(
        ctrl.kind,
        ctrl.lock,
        false,
        true,
        undefined,
        ctrl.visualChrome
      );
      workingBody = spliceMultiParagraphBodySpan(
        workingBody,
        currentRange.startIndex,
        currentRange.endIndex,
        expanded,
        {
          targetRangeId: ctrl.id,
          updatedRangeProperties: nextProps,
          textStyle: style,
        }
      );
      continue;
    }

    const rawVal =
      typeof resolved === 'boolean'
        ? resolved
        : Array.isArray(resolved)
          ? resolved.join(',')
          : resolved == null
            ? ''
            : String(resolved);

    const { text, showingPlaceholder, normalizedValue } = formatSdtDisplayText(ctrl, rawVal);
    const nextProps = buildSdtPropertiesFromSpec(ctrl, showingPlaceholder, normalizedValue);
    const matchedHighlight = !showingPlaceholder
      ? matchSdtHighlightRule(ctrl.highlightRules, `${text} ${String(normalizedValue)}`)
      : undefined;
    const style = computeSdtVisualStyle(
      ctrl.kind,
      ctrl.lock,
      showingPlaceholder,
      Boolean(ctrl.bindingPath),
      matchedHighlight,
      ctrl.visualChrome
    );

    workingBody = spliceDocumentBodySpan(
      workingBody,
      currentRange.startIndex,
      currentRange.endIndex,
      text,
      {
        targetRangeId: ctrl.id,
        updatedRangeProperties: nextProps,
        textStyle: style,
      }
    );
  }

  // 3. Expand top-level dynamic list paragraphs (`${#items.field}` or `#{#items.field}`) outside tables
  const tableRanges = () => workingBody.tables ?? [];
  const isInsideTable = (offset: number) =>
    tableRanges().some((t) => offset >= t.startIndex && offset < t.endIndex);

  let listGuard = 0;
  while (listGuard++ < 500) {
    const paras = workingBody.paragraphs ?? [];
    let matchedParaIdx = -1;
    let listKey = '';
    for (let pIdx = 0; pIdx < paras.length; pIdx++) {
      const pEnd = paras[pIdx].startIndex;
      if (isInsideTable(pEnd)) continue;
      const pStart = pIdx === 0 ? 0 : paras[pIdx - 1].startIndex + 1;
      const slice = workingBody.dataStream.slice(pStart, pEnd);
      EXPLICIT_LIST_TOKEN_RE.lastIndex = 0;
      const m = EXPLICIT_LIST_TOKEN_RE.exec(slice);
      if (m) {
        matchedParaIdx = pIdx;
        listKey = m[1];
        break;
      }
    }
    if (matchedParaIdx < 0) break;

    const pStart = matchedParaIdx === 0 ? 0 : paras[matchedParaIdx - 1].startIndex + 1;
    const pEnd = paras[matchedParaIdx].startIndex;
    const rawLine = workingBody.dataStream.slice(pStart, pEnd);
    const rawArr = data[listKey];
    const items: Array<Record<string, unknown>> = Array.isArray(rawArr)
      ? (rawArr as Array<Record<string, unknown>>)
      : [];

    const expandedLines = (items.length > 0 ? items : [{}]).map((itemObj, idx) =>
      rawLine.replace(EXPLICIT_LIST_TOKEN_RE, (_full, lKey: string, subKey: string) => {
        if (lKey !== listKey) return '';
        if (subKey === '_index') return String(idx + 1);
        const v = resolvePathValue(itemObj, subKey);
        return v == null ? '' : String(v);
      })
    );

    const replacementBlock = expandedLines.join('\r');
    const origStyle = workingBody.textRuns?.find((r) => r.st <= pStart && r.ed > pStart)?.ts;
    workingBody = spliceDocumentBodySpan(workingBody, pStart, pEnd - 1, replacementBlock, {
      textStyle: origStyle,
    });

    if (expandedLines.length > 1 && workingBody.paragraphs) {
      const newParaEntries: typeof workingBody.paragraphs = [];
      let cursor = pStart;
      const templatePara = workingBody.paragraphs[matchedParaIdx];
      expandedLines.forEach((line, k) => {
        const crPos = cursor + line.length;
        newParaEntries.push({
          ...Tools.deepClone(templatePara),
          paragraphId: k === 0 ? templatePara.paragraphId : `p_loop_${generateRandomId(5)}`,
          startIndex: crPos,
        });
        cursor = crPos + 1;
      });
      workingBody.paragraphs.splice(matchedParaIdx, 1, ...newParaEntries);
    }
  }

  // 4. Fill inline `${path.to.value}` & `#{path.to.value}` placeholders (including inside headers/footers!)
  const dynamicBodySpans: Array<{ start: number; end: number }> = [];
  const replaceInlineTokensInBody = (
    targetBody: IDocumentBody,
    trackSpans = false
  ): IDocumentBody => {
    INLINE_VALUE_TOKEN_RE.lastIndex = 0;
    let match: RegExpExecArray | null;
    const replacements: Array<{ start: number; endInclusive: number; text: string }> = [];
    while ((match = INLINE_VALUE_TOKEN_RE.exec(targetBody.dataStream)) !== null) {
      const expr = match[1];
      if (expr.startsWith('#')) continue;
      const val = resolvePathValue(data, expr);
      if (val !== undefined && val !== null && typeof val !== 'object') {
        replacements.push({
          start: match.index,
          endInclusive: match.index + match[0].length - 1,
          text: String(val),
        });
      }
    }
    let updated = targetBody;
    for (let i = replacements.length - 1; i >= 0; i--) {
      const rep = replacements[i];
      const oldLen = rep.endInclusive - rep.start + 1;
      const delta = rep.text.length - oldLen;
      updated = spliceDocumentBodySpan(updated, rep.start, rep.endInclusive, rep.text);
      if (trackSpans) {
        for (let k = 0; k < dynamicBodySpans.length; k++) {
          dynamicBodySpans[k] = {
            start: dynamicBodySpans[k].start + delta,
            end: dynamicBodySpans[k].end + delta,
          };
        }
        if (rep.text.length > 0) {
          dynamicBodySpans.push({ start: rep.start, end: rep.start + rep.text.length });
        }
      }
    }
    return updated;
  };

  workingBody = replaceInlineTokensInBody(workingBody, Boolean(options?.dynamicFieldSpansOut));
  if (options?.dynamicFieldSpansOut) {
    dynamicBodySpans.sort((a, b) => a.start - b.start);
    options.dynamicFieldSpansOut.push(...dynamicBodySpans);
  }
  nextSnapshot.body = workingBody;

  if (nextSnapshot.headers) {
    for (const hdr of Object.values(nextSnapshot.headers)) {
      if (hdr?.body) hdr.body = replaceInlineTokensInBody(hdr.body);
    }
  }
  if (nextSnapshot.footers) {
    for (const ftr of Object.values(nextSnapshot.footers)) {
      if (ftr?.body) ftr.body = replaceInlineTokensInBody(ftr.body);
    }
  }

  // 5. Evaluate declarative cascade rules (`IDocCascadeRule`), reactive SDT `computedExpr` controls, inline data formulas (`IDocInlineFormula`), & Word in-table formulas (`=SUM(ABOVE)`, `=C2*D2`, `=CNMONEY(...)`)
  const cascadeOutcome = evaluateDocCascadeRules(nextSnapshot, data);
  if (cascadeOutcome.changed) {
    nextSnapshot.body = cascadeOutcome.snapshot.body;
    nextSnapshot.tableSource = cascadeOutcome.snapshot.tableSource;
    nextSnapshot.resources = cascadeOutcome.snapshot.resources;
  }
  evaluateComputedSdtControlsInPlace(nextSnapshot, data);
  recalculateInlineFormulasInPlace(nextSnapshot, data);
  evaluateDocTableFormulasInPlace(nextSnapshot);

  // 6. Refresh dataset-bound QR / Code128 barcode inline drawings
  const snapMeta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  if (snapMeta.barcodeBlocks && nextSnapshot.drawings) {
    for (const [blockId, entry] of Object.entries(snapMeta.barcodeBlocks)) {
      const drw = (nextSnapshot.drawings as Record<string, any>)[blockId];
      if (drw && entry?.spec) {
        drw.source = buildQrOrBarcodeDataUri(entry.spec, data);
      }
    }
  }

  return nextSnapshot;
}

export type DocBuilderSegment =
  | string
  | {
      text: string;
      style?: ITextStyle;
      trackRevision?: {
        id?: string;
        type: DocTrackRevisionType;
        author?: string;
        createdAt?: string;
        status?: DocTrackRevisionStatus;
      };
    }
  | {
      sdt: Partial<IDocSdtControlSpec> & { alias: string };
      value?: string | boolean;
    }
  | {
      noteRef: {
        noteId: string;
        noteType: 'footnote' | 'endnote';
        label?: string;
      };
    }
  | {
      pageBreak: true;
    }
  | {
      bookmarkStart: {
        wId: string;
        name: string;
      };
    }
  | {
      bookmarkEnd: {
        wId: string;
      };
    }
  | {
      tab: true;
    }
  | {
      docField: {
        id?: string;
        fieldType: DocFieldType;
        instructionArgs?: string;
        instrText: string;
        value: string;
      };
    };

export interface IDocBuilderParagraphInput {
  kind?: 'paragraph';
  segments: DocBuilderSegment[];
  paragraphStyle?: Record<string, unknown>;
  callout?: IDocCalloutBlock;
  quote?: IDocQuoteBlock;
}

export interface IDocBuilderTableCellInput {
  text: string;
  style?: ITextStyle;
  colSpan?: number;
  rowSpan?: number;
  backgroundRgb?: string;
}

export interface IDocBuilderTableInput {
  kind: 'table';
  tableId?: string;
  columnWidthsPt?: number[];
  repeatHeaderRow?: boolean;
  headerRowCount?: number;
  rows: Array<Array<string | IDocBuilderTableCellInput>>;
  rowLoop?: Omit<IDocTableRowLoopConfig, 'tableId'>;
}

export type DocBuilderBlockInput = IDocBuilderParagraphInput | IDocBuilderTableInput;

function makeDefaultCellBorder() {
  return {
    color: { rgb: '#cbd5e1' },
    width: { v: 1, u: NumberUnitType.POINT },
  };
}

/**
 * Clean programmatic builder for creating valid Univer `1.6.2` `IDocumentData` templates with
 * styled paragraphs, native `CustomRangeType.SDT` controls, page breaks, and Univer tables.
 */
export function buildStructuredDocData(params: {
  id?: string;
  title: string;
  paragraphs?: IDocBuilderParagraphInput[];
  blocks?: DocBuilderBlockInput[];
  pageWidthPt?: number;
  pageHeightPt?: number;
  disabled?: boolean;
}): IDocumentData {
  let dataStream = '';
  const paragraphs: IParagraph[] = [];
  const sectionBreaks: ISectionBreak[] = [];
  const textRuns: ITextRun[] = [];
  const customRanges: ICustomRange[] = [];
  const tables: NonNullable<IDocumentBody['tables']> = [];
  const tableSource: Record<string, ITable> = {};
  const rowLoopMeta: Record<string, IDocTableRowLoopConfig> = {};
  const repeatHeaderMeta: Record<string, number> = {};
  const builtRevisions: IDocTrackRevision[] = [];
  const openBookmarks = new Map<string, { name: string; startOffset: number }>();
  const builtBookmarks: IDocBookmark[] = [];
  const builtCallouts: IDocCalloutBlock[] = [];
  const builtQuotes: IDocQuoteBlock[] = [];
  const builtDocFields: Record<string, IDocFieldEntry> = {};

  const blocks: DocBuilderBlockInput[] = params.blocks ?? params.paragraphs ?? [{ segments: [''] }];

  const appendParagraphSegments = (para: IDocBuilderParagraphInput) => {
    const paraStartOffset = dataStream.length;
    for (const seg of para.segments) {
      if (typeof seg === 'string') {
        dataStream += seg;
      } else if ('pageBreak' in seg && seg.pageBreak) {
        dataStream += DataStreamTreeTokenType.PAGE_BREAK;
      } else if ('tab' in seg && seg.tab) {
        dataStream += DataStreamTreeTokenType.TAB;
      } else if ('docField' in seg) {
        const fldId = seg.docField.id || `fld_${generateRandomId(6)}`;
        const valStr = seg.docField.value || '1';
        const st = dataStream.length;
        dataStream += valStr;
        const ed = dataStream.length;
        const entry: IDocFieldEntry = {
          id: fldId,
          fieldType: seg.docField.fieldType,
          ...(seg.docField.instructionArgs ? { instructionArgs: seg.docField.instructionArgs } : {}),
          instrText: seg.docField.instrText,
          value: valStr,
          startIndex: st,
          endIndex: ed - 1,
        };
        textRuns.push({
          st,
          ed,
          ts: { cl: { rgb: '#2C53F1' }, bg: { rgb: '#F3F5FF' } },
        });
        customRanges.push({
          rangeId: fldId,
          rangeType: CustomRangeType.CUSTOM,
          startIndex: st,
          endIndex: ed - 1,
          properties: {
            yudaoBlockKind: 'docField',
            field: Tools.deepClone(entry),
          },
        });
        builtDocFields[fldId] = entry;
      } else if ('bookmarkStart' in seg) {
        openBookmarks.set(seg.bookmarkStart.wId, {
          name: seg.bookmarkStart.name,
          startOffset: dataStream.length,
        });
      } else if ('bookmarkEnd' in seg) {
        const opened = openBookmarks.get(seg.bookmarkEnd.wId);
        if (opened) {
          openBookmarks.delete(seg.bookmarkEnd.wId);
          if (opened.name && opened.name !== '_GoBack') {
            const endOffset = dataStream.length;
            const bmId = `bm_${generateRandomId(6)}`;
            const collapsed = endOffset === opened.startOffset;
            customRanges.push({
              rangeId: bmId,
              rangeType: CustomRangeType.BOOKMARK,
              startIndex: opened.startOffset,
              endIndex: collapsed ? opened.startOffset : endOffset - 1,
              properties: {
                yudaoBlockKind: 'bookmark',
                bookmarkId: bmId,
                bookmarkName: opened.name,
                collapsed,
              },
            });
            builtBookmarks.push({
              id: bmId,
              name: opened.name,
              startOffset: opened.startOffset,
              endOffset,
            });
          }
        }
      } else if ('noteRef' in seg) {
        const marker = seg.noteRef.label || '[*]';
        const st = dataStream.length;
        dataStream += marker;
        const ed = dataStream.length;
        textRuns.push({
          st,
          ed,
          ts: { fs: 8, cl: { rgb: '#2563eb' }, ul: { s: 1 } },
        });
        customRanges.push({
          rangeId: `note_ref_${seg.noteRef.noteId}_${generateRandomId(4)}`,
          rangeType:
            seg.noteRef.noteType === 'endnote'
              ? CustomRangeType.ENDNOTE
              : CustomRangeType.FOOTNOTE,
          startIndex: st,
          endIndex: ed - 1,
          wholeEntity: true,
          properties: {
            noteId: seg.noteRef.noteId,
          },
        });
      } else if ('text' in seg) {
        const st = dataStream.length;
        dataStream += seg.text;
        const ed = dataStream.length;
        if (seg.style && seg.text.length > 0) {
          textRuns.push({ st, ed, ts: seg.style });
        }
        if (seg.trackRevision && ed > st) {
          builtRevisions.push({
            id: seg.trackRevision.id || `rev_${generateRandomId(6)}`,
            type: seg.trackRevision.type,
            author: seg.trackRevision.author || '审阅人',
            createdAt: seg.trackRevision.createdAt || new Date().toISOString(),
            startIndex: st,
            endIndex: ed,
            text: seg.text,
            status: seg.trackRevision.status ?? 'pending',
          });
        }
      } else if ('sdt' in seg) {
        const spec = seg.sdt;
        const kind: DocSdtControlKind = spec.kind ?? 'text';
        const lock: DocSdtLockPolicy = spec.lock ?? 'sdtLocked';
        const controlId = spec.id || `sdt_${generateRandomId(6)}`;
        const { text, showingPlaceholder, normalizedValue } = formatSdtDisplayText(
          {
            kind,
            alias: spec.alias,
            placeholder: spec.placeholder,
            dateFormat: spec.dateFormat,
            listItems: spec.listItems,
            cascaderOptions: spec.cascaderOptions,
            cascaderSeparator: spec.cascaderSeparator,
            visualChrome: spec.visualChrome,
            prefix: spec.prefix,
            postfix: spec.postfix,
          },
          seg.value
        );
        const st = dataStream.length;
        dataStream += text;
        const ed = dataStream.length;
        const matchedHighlight = !showingPlaceholder
          ? matchSdtHighlightRule(spec.highlightRules, `${text} ${String(normalizedValue)}`)
          : undefined;
        textRuns.push({
          st,
          ed,
          ts: computeSdtVisualStyle(
            kind,
            lock,
            showingPlaceholder,
            Boolean(spec.bindingPath),
            matchedHighlight,
            spec.visualChrome
          ),
        });
        customRanges.push({
          rangeId: controlId,
          rangeType: CustomRangeType.SDT,
          startIndex: st,
          endIndex: ed - 1,
          wholeEntity: kind === 'checkbox' || kind === 'radio',
          properties: buildSdtPropertiesFromSpec(
            { ...spec, id: controlId, kind, lock },
            showingPlaceholder,
            normalizedValue
          ),
        });
      }
    }

    const pIdx = dataStream.length;
    if (para.callout && pIdx > paraStartOffset) {
      const cBlock: IDocCalloutBlock = {
        ...para.callout,
        startIndex: paraStartOffset,
        endIndex: pIdx - 1,
      };
      customRanges.push({
        rangeId: cBlock.id,
        rangeType: CustomRangeType.CUSTOM,
        startIndex: paraStartOffset,
        endIndex: pIdx - 1,
        properties: {
          yudaoBlockKind: 'callout',
          callout: Tools.deepClone(cBlock),
        },
      });
      builtCallouts.push(cBlock);
    } else if (para.quote && pIdx > paraStartOffset) {
      const qBlock: IDocQuoteBlock = {
        ...para.quote,
        startIndex: paraStartOffset,
        endIndex: pIdx - 1,
      };
      customRanges.push({
        rangeId: qBlock.id,
        rangeType: CustomRangeType.CUSTOM,
        startIndex: paraStartOffset,
        endIndex: pIdx - 1,
        properties: {
          yudaoBlockKind: 'quote',
          quote: Tools.deepClone(qBlock),
        },
      });
      builtQuotes.push(qBlock);
    }
    dataStream += DataStreamTreeTokenType.PARAGRAPH;
    paragraphs.push({
      startIndex: pIdx,
      paragraphId: `p_${generateRandomId(6)}`,
      ...(para.paragraphStyle ? { paragraphStyle: para.paragraphStyle as any } : {}),
    });
  };

  for (const block of blocks) {
    if (block.kind === 'table') {
      const tableId = block.tableId || `tbl_${generateRandomId(6)}`;
      const colCount = Math.max(1, ...block.rows.map((r) => r.length));
      const defaultColW = Math.floor(460 / colCount);
      const colWidths = Array.from({ length: colCount }, (_, i) => block.columnWidthsPt?.[i] ?? defaultColW);

      const tblStart = dataStream.length;
      dataStream += DataStreamTreeTokenType.TABLE_START;

      const tableRows: ITableRow[] = [];
      block.rows.forEach((rowCells, rIdx) => {
        dataStream += DataStreamTreeTokenType.TABLE_ROW_START;
        const cellDefs: ITableCell[] = [];
        for (let cIdx = 0; cIdx < rowCells.length; cIdx++) {
          const rawCell = rowCells[cIdx];
          const cellObj: IDocBuilderTableCellInput =
            typeof rawCell === 'string' ? { text: rawCell } : rawCell;
          dataStream += DataStreamTreeTokenType.TABLE_CELL_START;
          const st = dataStream.length;
          dataStream += cellObj.text;
          const ed = dataStream.length;
          if (cellObj.style && ed > st) {
            textRuns.push({ st, ed, ts: cellObj.style });
          }
          const pIdx = dataStream.length;
          dataStream += DataStreamTreeTokenType.PARAGRAPH;
          paragraphs.push({
            startIndex: pIdx,
            paragraphId: `p_tc_${generateRandomId(6)}`,
          });
          const sIdx = dataStream.length;
          dataStream += DataStreamTreeTokenType.SECTION_BREAK;
          sectionBreaks.push({
            startIndex: sIdx,
            sectionId: `s_tc_${generateRandomId(6)}`,
          });
          dataStream += DataStreamTreeTokenType.TABLE_CELL_END;

          const border = makeDefaultCellBorder();
          cellDefs.push({
            margin: {
              start: { v: 8, u: NumberUnitType.POINT },
              end: { v: 8, u: NumberUnitType.POINT },
              top: { v: 4, u: NumberUnitType.POINT },
              bottom: { v: 4, u: NumberUnitType.POINT },
            },
            rowSpan: cellObj.rowSpan ?? 1,
            columnSpan: cellObj.colSpan ?? 1,
            ...(cellObj.backgroundRgb ? { backgroundColor: { rgb: cellObj.backgroundRgb } } : {}),
            borderTop: border,
            borderBottom: border,
            borderLeft: border,
            borderRight: border,
          });
        }
        const effectiveHdrCount =
          typeof block.headerRowCount === 'number'
            ? Math.max(0, block.headerRowCount)
            : block.repeatHeaderRow === false
              ? 0
              : 1;
        if (typeof block.headerRowCount === 'number' && block.headerRowCount > 0) {
          repeatHeaderMeta[tableId] = block.headerRowCount;
        }
        dataStream += DataStreamTreeTokenType.TABLE_ROW_END;
        tableRows.push({
          tableCells: cellDefs,
          trHeight: {
            val: { v: 24, u: NumberUnitType.POINT },
            hRule: TableRowHeightRule.AT_LEAST,
          },
          isFirstRow: rIdx === 0 ? BooleanNumber.TRUE : BooleanNumber.FALSE,
          repeatHeaderRow: rIdx < effectiveHdrCount ? BooleanNumber.TRUE : BooleanNumber.FALSE,
        });
      });

      dataStream += DataStreamTreeTokenType.TABLE_END;
      const tblEndExclusive = dataStream.length;

      tables.push({
        tableId,
        startIndex: tblStart,
        endIndex: tblEndExclusive,
      });

      tableSource[tableId] = {
        tableId,
        tableRows,
        tableColumns: colWidths.map((w) => ({
          size: { width: { v: w, u: NumberUnitType.POINT }, type: 0 as any },
        })),
        align: TableAlignmentType.START,
        indent: { v: 0, u: NumberUnitType.POINT },
        textWrap: TableTextWrapType.NONE,
        position: {
          positionH: { relativeFrom: 0 as any, posOffset: 0 },
          positionV: { relativeFrom: 0 as any, posOffset: 0 },
        },
        dist: { distT: 0, distB: 0, distL: 0, distR: 0 },
        size: {
          width: {
            v: colWidths.reduce((a, b) => a + b, 0),
            u: NumberUnitType.POINT,
          },
          type: 0 as any,
        },
      };

      if (block.rowLoop) {
        rowLoopMeta[`${tableId}:${block.rowLoop.rowIndex}`] = {
          tableId,
          ...block.rowLoop,
        };
      }
    } else {
      appendParagraphSegments(block);
    }
  }

  // Univer requires at least one top-level trailing paragraph before the trailing document sectionBreak
  if (paragraphs.length === 0 || (tables.length > 0 && tables[tables.length - 1].endIndex === dataStream.length)) {
    const pIdx = dataStream.length;
    dataStream += DataStreamTreeTokenType.PARAGRAPH;
    paragraphs.push({
      startIndex: pIdx,
      paragraphId: `p_${generateRandomId(6)}`,
    });
  }

  const sectionIdx = dataStream.length;
  dataStream += DataStreamTreeTokenType.SECTION_BREAK;
  sectionBreaks.push({
    startIndex: sectionIdx,
    sectionId: `s_${generateRandomId(6)}`,
  });

  const docData: IDocumentData = {
    id: params.id || `doc-${generateRandomId(6)}`,
    title: params.title,
    ...(params.disabled ? { disabled: true } : {}),
    ...(Object.keys(tableSource).length > 0 ? { tableSource } : {}),
    body: {
      dataStream,
      paragraphs,
      sectionBreaks,
      textRuns,
      customRanges,
      ...(tables.length > 0 ? { tables } : {}),
    },
    documentStyle: {
      pageSize: {
        width: params.pageWidthPt ?? 595.28,
        height: params.pageHeightPt ?? 841.89,
      },
      marginTop: 56,
      marginBottom: 56,
      marginLeft: 64,
      marginRight: 64,
    },
  };

  if (
    Object.keys(rowLoopMeta).length > 0 ||
    Object.keys(repeatHeaderMeta).length > 0 ||
    builtRevisions.length > 0 ||
    builtBookmarks.length > 0 ||
    builtCallouts.length > 0 ||
    builtQuotes.length > 0 ||
    Object.keys(builtDocFields).length > 0
  ) {
    writeDocTemplateMetadataToSnapshot(docData, {
      ...(Object.keys(rowLoopMeta).length > 0 ? { tableRowLoops: rowLoopMeta } : {}),
      ...(Object.keys(repeatHeaderMeta).length > 0 ? { tableRepeatHeaders: repeatHeaderMeta } : {}),
      ...(builtBookmarks.length > 0 ? { bookmarks: builtBookmarks } : {}),
      ...(builtCallouts.length > 0 ? { callouts: builtCallouts } : {}),
      ...(builtQuotes.length > 0 ? { quotes: builtQuotes } : {}),
      ...(Object.keys(builtDocFields).length > 0 ? { docFields: builtDocFields } : {}),
      ...(builtRevisions.length > 0
        ? {
            trackChangesEnabled: true,
            trackAuthor: builtRevisions[0].author,
            revisions: builtRevisions,
          }
        : {}),
    });
  }

  return docData;
}

/**
 * Extracts clickable H1~H6 document outline catalog (`getCatalog()`).
 * Recognizes Univer `NamedStyleType` headings, styled title paragraphs, and Chinese contract headings (`一、`, `第一条`, `1.1`).
 */
export function extractDocCatalog(snapshot: Partial<IDocumentData> | null | undefined): IDocCatalogItem[] {
  const body = snapshot?.body;
  if (!body?.paragraphs?.length) return [];
  const stream = body.dataStream ?? '';
  const tables = body.tables ?? [];
  const isInsideTable = (offset: number) =>
    tables.some((t) => offset >= t.startIndex && offset < t.endIndex);

  const sortedParas = [...body.paragraphs].sort((a, b) => a.startIndex - b.startIndex);
  const catalog: IDocCatalogItem[] = [];

  for (let i = 0; i < sortedParas.length; i++) {
    const para = sortedParas[i];
    const pEnd = para.startIndex;
    if (isInsideTable(pEnd)) continue;
    const pStart = i === 0 ? 0 : sortedParas[i - 1].startIndex + 1;
    const cleanText = stream
      .slice(pStart, pEnd)
      .replace(/[\r\n\u0000-\u001F]/g, '')
      .trim();
    if (!cleanText || cleanText.length > 80) continue;

    let level: 1 | 2 | 3 | 4 | 5 | 6 | null = null;
    const namedType = Number((para.paragraphStyle as Record<string, unknown> | undefined)?.namedStyleType ?? 0);
    if (namedType >= 2 && namedType <= 7) {
      level = Math.min(6, namedType - 1) as 1 | 2 | 3 | 4 | 5 | 6;
    } else if (namedType === 1) {
      level = 1;
    } else {
      const hitRun = (body.textRuns ?? []).find((r) => r.st <= pStart && r.ed > pStart);
      const fs = hitRun?.ts?.fs ?? 11;
      const isBold = hitRun?.ts?.bl === 1;
      if (i === 0 && fs >= 15 && isBold) {
        level = 1;
      } else if (/^[一二三四五六七八九十百]+[、.．]\s*\S+/.test(cleanText)) {
        level = 1;
      } else if (/^第[一二三四五六七八九十百零\d]+[章节篇]\s*\S+/.test(cleanText)) {
        level = 1;
      } else if (/^第[一二三四五六七八九十百零\d]+条[\s：:]?\S*/.test(cleanText)) {
        level = 2;
      } else if (/^\d+\.\d+\.\d+\s+\S+/.test(cleanText)) {
        level = 3;
      } else if (/^\d+\.\d+\s+\S+/.test(cleanText)) {
        level = 2;
      } else if (isBold && fs >= 14 && cleanText.length <= 36) {
        level = 2;
      }
    }

    if (level) {
      catalog.push({
        level,
        title: cleanText,
        startIndex: pStart,
        endIndex: pEnd,
        paragraphId: para.paragraphId,
      });
    }
  }

  return catalog;
}

export { extractDocCatalog as getDocumentOutline };

/**
 * Converts numeric RMB amount into standard Chinese financial uppercase (`壹拾贰万伍仟捌佰元整`).
 */
export function numberToChineseUpperMoney(amount: number): string {
  if (!Number.isFinite(amount)) return '零元整';
  const negative = amount < 0;
  let n = Math.abs(Math.round(amount * 100) / 100);
  if (n === 0) return '零元整';

  const digits = ['零', '壹', '贰', '叁', '肆', '伍', '陆', '柒', '捌', '玖'];
  const units = [
    ['元', '万', '亿'],
    ['', '拾', '佰', '仟'],
  ];
  const fractionUnits = ['角', '分'];

  let fractionStr = '';
  const cents = Math.round((n - Math.floor(n)) * 100);
  const jiao = Math.floor(cents / 10);
  const fen = cents % 10;
  if (jiao === 0 && fen === 0) {
    fractionStr = '整';
  } else {
    if (jiao > 0) fractionStr += digits[jiao] + fractionUnits[0];
    if (jiao === 0 && fen > 0 && Math.floor(n) > 0) fractionStr += '零';
    if (fen > 0) fractionStr += digits[fen] + fractionUnits[1];
  }

  n = Math.floor(n);
  let intStr = '';
  for (let i = 0; i < units[0].length && n > 0; i++) {
    let part = '';
    for (let j = 0; j < units[1].length && n > 0; j++) {
      part = digits[n % 10] + units[1][j] + part;
      n = Math.floor(n / 10);
    }
    part = part.replace(/(零.)*零$/, '').replace(/^$/, '零');
    intStr = part + units[0][i] + intStr;
  }

  const normalized = (
    intStr
      .replace(/(零.)*零元/, '元')
      .replace(/(零.)+/g, '零')
      .replace(/^元$/, '') + fractionStr
  ).replace(/^整$/, '零元整');

  return (negative ? '负' : '') + normalized;
}

function evalSafeArithmeticTokens(expr: string): number | null {
  const s = expr.replace(/\s+/g, '');
  if (!s || /[^0-9.+\-*/()]/.test(s)) return null;
  let pos = 0;

  const parseFactor = (): number | null => {
    if (s[pos] === '+') {
      pos++;
      return parseFactor();
    }
    if (s[pos] === '-') {
      pos++;
      const v = parseFactor();
      return v === null ? null : -v;
    }
    if (s[pos] === '(') {
      pos++;
      const inner = parseAddSub();
      if (inner === null || s[pos] !== ')') return null;
      pos++;
      return inner;
    }
    const start = pos;
    while (pos < s.length && ((s[pos] >= '0' && s[pos] <= '9') || s[pos] === '.')) pos++;
    if (pos === start) return null;
    const num = Number(s.slice(start, pos));
    return Number.isFinite(num) ? num : null;
  };

  const parseMulDiv = (): number | null => {
    let left = parseFactor();
    if (left === null) return null;
    while (pos < s.length && (s[pos] === '*' || s[pos] === '/')) {
      const op = s[pos++];
      const right = parseFactor();
      if (right === null) return null;
      if (op === '*') left *= right;
      else {
        if (right === 0) return null;
        left /= right;
      }
    }
    return left;
  };

  const parseAddSub = (): number | null => {
    let left = parseMulDiv();
    if (left === null) return null;
    while (pos < s.length && (s[pos] === '+' || s[pos] === '-')) {
      const op = s[pos++];
      const right = parseMulDiv();
      if (right === null) return null;
      left = op === '+' ? left + right : left - right;
    }
    return left;
  };

  const out = parseAddSub();
  if (out === null || pos !== s.length || !Number.isFinite(out)) return null;
  return Math.round(out * 10000) / 10000;
}

function parseCellNumber(raw: string): number | null {
  const cleaned = raw.replace(/[¥￥$,，\s]/g, '').trim();
  if (!cleaned) return null;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : null;
}

function colLettersToIndex(letters: string): number {
  let idx = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    idx = idx * 26 + (upper.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function evaluateSingleTableFormula(
  rawFormula: string,
  rIdx: number,
  cIdx: number,
  gridTexts: string[][]
): string | null {
  const expr = rawFormula.trim().slice(1).trim();
  if (!expr) return null;

  const collectDirectionNums = (dir: 'ABOVE' | 'LEFT'): number[] => {
    const nums: number[] = [];
    if (dir === 'ABOVE') {
      for (let r = 0; r < rIdx; r++) {
        const v = parseCellNumber(gridTexts[r]?.[cIdx] ?? '');
        if (v !== null) nums.push(v);
      }
    } else {
      for (let c = 0; c < cIdx; c++) {
        const v = parseCellNumber(gridTexts[rIdx]?.[c] ?? '');
        if (v !== null) nums.push(v);
      }
    }
    return nums;
  };

  const collectRangeNums = (startCol: number, startRow: number, endCol: number, endRow: number): number[] => {
    const nums: number[] = [];
    for (let r = Math.min(startRow, endRow); r <= Math.max(startRow, endRow); r++) {
      for (let c = Math.min(startCol, endCol); c <= Math.max(startCol, endCol); c++) {
        if (r === rIdx && c === cIdx) continue;
        const v = parseCellNumber(gridTexts[r]?.[c] ?? '');
        if (v !== null) nums.push(v);
      }
    }
    return nums;
  };

  const resolveAggNumbers = (fnArg: string): number[] | null => {
    const up = fnArg.trim().toUpperCase();
    if (up === 'ABOVE' || up === 'LEFT') {
      return collectDirectionNums(up);
    }
    const rangeMatch = up.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
    if (rangeMatch) {
      return collectRangeNums(
        colLettersToIndex(rangeMatch[1]),
        Number(rangeMatch[2]) - 1,
        colLettersToIndex(rangeMatch[3]),
        Number(rangeMatch[4]) - 1
      );
    }
    return null;
  };

  const cnMoneyMatch = expr.match(/^CNMONEY\((.+)\)$/i);
  if (cnMoneyMatch) {
    const inner = cnMoneyMatch[1].trim();
    const directNum = parseCellNumber(inner);
    if (directNum !== null) return numberToChineseUpperMoney(directNum);
    const subEval = evaluateSingleTableFormula(`=${inner}`, rIdx, cIdx, gridTexts);
    if (subEval !== null) {
      const parsed = parseCellNumber(subEval);
      if (parsed !== null) return numberToChineseUpperMoney(parsed);
    }
    return null;
  }

  const aggMatch = expr.match(/^(SUM|AVERAGE|AVG|MAX|MIN|COUNT)\(([^)]+)\)$/i);
  if (aggMatch) {
    const fn = aggMatch[1].toUpperCase();
    const nums = resolveAggNumbers(aggMatch[2]);
    if (!nums) return null;
    if (fn === 'COUNT') return String(nums.length);
    if (nums.length === 0) return '0';
    if (fn === 'SUM') return String(Math.round(nums.reduce((a, b) => a + b, 0) * 100) / 100);
    if (fn === 'AVERAGE' || fn === 'AVG') {
      return String(Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 100) / 100);
    }
    if (fn === 'MAX') return String(Math.max(...nums));
    if (fn === 'MIN') return String(Math.min(...nums));
  }

  // Cell arithmetic expression, e.g. `=C2*D2` or `=(C2*D2)*1.13`
  const substituted = expr.replace(/\b([A-Za-z]{1,2})(\d{1,3})\b/g, (_m, colL: string, rowS: string) => {
    const c = colLettersToIndex(colL);
    const r = Number(rowS) - 1;
    const v = parseCellNumber(gridTexts[r]?.[c] ?? '');
    return v === null ? '0' : String(v);
  });
  const val = evalSafeArithmeticTokens(substituted);
  return val === null ? null : String(Math.round(val * 100) / 100);
}

function evaluateDocTableFormulasInPlace(snapshot: IDocumentData): boolean {
  const body = snapshot.body;
  if (!body?.tables?.length) return false;
  let mutated = false;

  for (let tIdx = body.tables.length - 1; tIdx >= 0; tIdx--) {
    const tbl = body.tables[tIdx];
    const parsedRows = parseTableRowsInStream(body.dataStream, tbl.startIndex, tbl.endIndex);
    if (!parsedRows.length) continue;

    const gridTexts: string[][] = parsedRows.map((r) =>
      r.cells.map((c) => c.rawText.replace(/[\r\n\u0000-\u001F]/g, '').trim())
    );
    const updates: Array<{ r: number; c: number; text: string }> = [];

    for (let r = 0; r < parsedRows.length; r++) {
      for (let c = 0; c < parsedRows[r].cells.length; c++) {
        const raw = gridTexts[r][c];
        if (!raw.startsWith('=')) continue;
        const computed = evaluateSingleTableFormula(raw, r, c, gridTexts);
        if (computed !== null) {
          gridTexts[r][c] = computed;
          updates.push({ r, c, text: computed });
        }
      }
    }

    // Apply from bottom-right cell to top-left cell so earlier stream offsets remain valid
    for (let uIdx = updates.length - 1; uIdx >= 0; uIdx--) {
      const u = updates[uIdx];
      const cellSpan = parsedRows[u.r].cells[u.c];
      const hitStyle = snapshot.body!.textRuns?.find(
        (tr) => tr.st <= cellSpan.contentStart && tr.ed > cellSpan.contentStart
      )?.ts;
      snapshot.body = spliceDocumentBodySpan(
        snapshot.body!,
        cellSpan.contentStart,
        cellSpan.textEndExclusive - 1,
        u.text,
        { textStyle: hitStyle }
      );
      mutated = true;
    }
  }

  return mutated;
}

/**
 * Evaluates all Word in-table formulas (`=SUM(ABOVE)`, `=SUM(LEFT)`, `=C2*D2`, `=CNMONEY(...)`)
 * across `snapshot.body.tables` (Word table formula specification).
 */
export function evaluateDocTableFormulas(snapshot: IDocumentData): IDocumentData {
  const cloned = Tools.deepClone(snapshot);
  evaluateDocTableFormulasInPlace(cloned);
  return cloned;
}

export const DOC_TRACK_INSERT_STYLE: ITextStyle = {
  cl: { rgb: '#15803d' },
  ul: { s: 1 },
  bg: { rgb: '#dcfce7' },
};

export const DOC_TRACK_DELETE_STYLE: ITextStyle = {
  cl: { rgb: '#dc2626' },
  st: { s: 1 },
  bg: { rgb: '#ffe4e6' },
};

/**
 * Replaces or clears `ITextStyle` on `[start, endExclusive)` without mutating `dataStream` or block offsets.
 */
export function applyTextStyleToBodySpan(
  sourceBody: IDocumentBody,
  start: number,
  endExclusive: number,
  nextStyle: ITextStyle | null
): IDocumentBody {
  const body = Tools.deepClone(sourceBody);
  if (endExclusive <= start) return body;

  const updatedRuns: ITextRun[] = [];
  for (const run of body.textRuns ?? []) {
    if (run.ed <= start || run.st >= endExclusive) {
      updatedRuns.push(run);
      continue;
    }
    if (run.st < start) {
      updatedRuns.push({
        ...run,
        ed: start,
      });
    }
    if (run.ed > endExclusive) {
      updatedRuns.push({
        ...run,
        st: endExclusive,
      });
    }
  }

  if (nextStyle) {
    updatedRuns.push({
      st: start,
      ed: endExclusive,
      ts: Tools.deepClone(nextStyle),
    });
  }

  updatedRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
  body.textRuns = updatedRuns.filter((r) => r.ed > r.st);
  return body;
}

/**
 * Shifts recorded track-change revision character spans when `[start, start + removedLen)` is replaced by `insertedLen` chars.
 */
export function shiftTrackRevisions(
  revisions: IDocTrackRevision[],
  start: number,
  removedLen: number,
  insertedLen: number,
  excludeRevisionId?: string
): IDocTrackRevision[] {
  const delta = insertedLen - removedLen;
  if (delta === 0) return revisions.map((r) => ({ ...r }));

  return revisions.map((rev) => {
    if (rev.id === excludeRevisionId || rev.status === 'rejected' && rev.type === 'insert') {
      return { ...rev };
    }
    if (rev.status === 'accepted' && rev.type === 'delete') {
      return { ...rev };
    }
    if (rev.startIndex >= start + removedLen) {
      return {
        ...rev,
        startIndex: Math.max(0, rev.startIndex + delta),
        endIndex: Math.max(0, rev.endIndex + delta),
      };
    }
    if (rev.endIndex <= start) {
      return { ...rev };
    }
    if (rev.startIndex < start && rev.endIndex > start) {
      const nextEnd = Math.max(rev.startIndex, rev.endIndex + delta);
      return {
        ...rev,
        endIndex: nextEnd,
      };
    }
    return { ...rev };
  });
}

/**
 * Records a pending `'insert'` or `'delete'` track-changes revision on `snapshot` and applies
 * Word-style inline visual markup (green underline `#15803d` for insert; red strikethrough `#dc2626` for delete).
 */
export function recordDocTrackRevisionOnSnapshot(
  snapshot: IDocumentData,
  params: {
    type: DocTrackRevisionType;
    text?: string;
    index?: number;
    endIndex?: number;
    author?: string;
    revisionId?: string;
    createdAt?: string;
  },
  metadataOverride?: IDocTemplateMetadata
): {
  snapshot: IDocumentData;
  metadata: IDocTemplateMetadata;
  revision: IDocTrackRevision | null;
} {
  const nextSnapshot = Tools.deepClone(snapshot);
  const prevMeta = Tools.deepClone(metadataOverride ?? readDocTemplateMetadataFromSnapshot(nextSnapshot));
  if (!nextSnapshot.body) {
    return { snapshot: nextSnapshot, metadata: prevMeta, revision: null };
  }

  let body = nextSnapshot.body;
  const maxBodyOffset = Math.max(0, body.dataStream.length - 2);
  const author = params.author?.trim() || prevMeta.trackAuthor || '法务审阅';
  const createdAt = params.createdAt || new Date().toISOString();
  const revisionId = params.revisionId || `rev_${generateRandomId(6)}`;
  let revisions = [...(prevMeta.revisions ?? [])];

  if (params.type === 'insert') {
    const insText = params.text ?? '';
    if (!insText) {
      return { snapshot: nextSnapshot, metadata: prevMeta, revision: null };
    }
    const insertAt = Math.min(Math.max(0, params.index ?? maxBodyOffset), maxBodyOffset);
    body = insText.includes('\r')
      ? spliceMultiParagraphBodySpan(body, insertAt, insertAt - 1, insText, {
          textStyle: DOC_TRACK_INSERT_STYLE,
        })
      : spliceDocumentBodySpan(body, insertAt, insertAt - 1, insText, {
          textStyle: DOC_TRACK_INSERT_STYLE,
        });
    revisions = shiftTrackRevisions(revisions, insertAt, 0, insText.length, revisionId);
    const rev: IDocTrackRevision = {
      id: revisionId,
      type: 'insert',
      author,
      createdAt,
      startIndex: insertAt,
      endIndex: insertAt + insText.length,
      text: insText,
      status: 'pending',
    };
    revisions.push(rev);
    const nextMeta: IDocTemplateMetadata = {
      ...prevMeta,
      trackAuthor: prevMeta.trackAuthor || author,
      revisions,
    };
    nextSnapshot.body = body;
    writeDocTemplateMetadataToSnapshot(nextSnapshot, nextMeta);
    return { snapshot: nextSnapshot, metadata: nextMeta, revision: rev };
  }

  // `type === 'delete'`: keep deleted text visible inline with red strikethrough + rose background
  let delStart: number;
  let delEnd: number;
  let delText: string;

  if (typeof params.index === 'number' && typeof params.endIndex === 'number' && params.endIndex > params.index) {
    delStart = Math.max(0, params.index);
    delEnd = Math.min(maxBodyOffset, params.endIndex);
    delText = params.text || body.dataStream.slice(delStart, delEnd).replace(/[\r\n\u0000-\u001F]/g, '');
    if (!delText || delEnd <= delStart) {
      return { snapshot: nextSnapshot, metadata: prevMeta, revision: null };
    }
    body = applyTextStyleToBodySpan(body, delStart, delEnd, DOC_TRACK_DELETE_STYLE);
  } else {
    const requestedText = params.text ?? '';
    if (!requestedText) {
      return { snapshot: nextSnapshot, metadata: prevMeta, revision: null };
    }
    const candidateIdx =
      typeof params.index === 'number'
        ? Math.min(Math.max(0, params.index), maxBodyOffset)
        : body.dataStream.indexOf(requestedText);

    if (
      candidateIdx >= 0 &&
      body.dataStream.slice(candidateIdx, candidateIdx + requestedText.length) === requestedText
    ) {
      delStart = candidateIdx;
      delEnd = candidateIdx + requestedText.length;
      delText = requestedText;
      body = applyTextStyleToBodySpan(body, delStart, delEnd, DOC_TRACK_DELETE_STYLE);
    } else {
      const insertAt = Math.min(Math.max(0, params.index ?? maxBodyOffset), maxBodyOffset);
      body = spliceDocumentBodySpan(body, insertAt, insertAt - 1, requestedText, {
        textStyle: DOC_TRACK_DELETE_STYLE,
      });
      revisions = shiftTrackRevisions(revisions, insertAt, 0, requestedText.length, revisionId);
      delStart = insertAt;
      delEnd = insertAt + requestedText.length;
      delText = requestedText;
    }
  }

  const rev: IDocTrackRevision = {
    id: revisionId,
    type: 'delete',
    author,
    createdAt,
    startIndex: delStart,
    endIndex: delEnd,
    text: delText,
    status: 'pending',
  };
  revisions.push(rev);
  const nextMeta: IDocTemplateMetadata = {
    ...prevMeta,
    trackAuthor: prevMeta.trackAuthor || author,
    revisions,
  };
  nextSnapshot.body = body;
  writeDocTemplateMetadataToSnapshot(nextSnapshot, nextMeta);
  return { snapshot: nextSnapshot, metadata: nextMeta, revision: rev };
}

/**
 * Accepts or rejects one or all pending revisions on `snapshot`, accurately updating body spans and subsequent offsets.
 */
export function resolveDocTrackRevisionOnSnapshot(
  snapshot: IDocumentData,
  params: {
    revisionId?: string;
    action: 'accept' | 'reject';
    all?: boolean;
  },
  metadataOverride?: IDocTemplateMetadata
): {
  snapshot: IDocumentData;
  metadata: IDocTemplateMetadata;
  resolvedCount: number;
} {
  const nextSnapshot = Tools.deepClone(snapshot);
  const prevMeta = Tools.deepClone(metadataOverride ?? readDocTemplateMetadataFromSnapshot(nextSnapshot));
  if (!nextSnapshot.body) {
    return { snapshot: nextSnapshot, metadata: prevMeta, resolvedCount: 0 };
  }

  let body = nextSnapshot.body;
  let revisions = [...(prevMeta.revisions ?? [])];
  const targetIds = params.all
    ? revisions.filter((r) => r.status === 'pending').map((r) => r.id)
    : params.revisionId
      ? [params.revisionId]
      : [];

  let resolvedCount = 0;

  for (const targetId of targetIds) {
    const idx = revisions.findIndex((r) => r.id === targetId && r.status === 'pending');
    if (idx < 0) continue;
    const rev = revisions[idx];
    const maxBodyOffset = Math.max(0, body.dataStream.length - 2);
    let spanStart = Math.min(Math.max(0, rev.startIndex), maxBodyOffset);
    let spanEnd = Math.min(Math.max(spanStart, rev.endIndex), maxBodyOffset);

    // Fallback text alignment if user edited text earlier in the document without tracked shifts
    if (rev.text && body.dataStream.slice(spanStart, spanEnd) !== rev.text) {
      const found = body.dataStream.indexOf(rev.text);
      if (found >= 0 && found + rev.text.length <= maxBodyOffset) {
        spanStart = found;
        spanEnd = found + rev.text.length;
      }
    }

    const spanLen = Math.max(0, spanEnd - spanStart);
    const shouldPhysicallyRemove =
      (rev.type === 'insert' && params.action === 'reject') ||
      (rev.type === 'delete' && params.action === 'accept');

    if (shouldPhysicallyRemove && spanLen > 0) {
      body = spliceDocumentBodySpan(body, spanStart, spanEnd - 1, '');
      revisions = shiftTrackRevisions(revisions, spanStart, spanLen, 0, rev.id);
      revisions = revisions.map((r) =>
        r.id === rev.id
          ? {
              ...r,
              startIndex: spanStart,
              endIndex: spanStart,
              status: params.action === 'accept' ? 'accepted' : 'rejected',
            }
          : r
      );
    } else {
      if (spanLen > 0) {
        body = applyTextStyleToBodySpan(body, spanStart, spanEnd, null);
      }
      revisions = revisions.map((r) =>
        r.id === rev.id
          ? {
              ...r,
              startIndex: spanStart,
              endIndex: spanEnd,
              status: params.action === 'accept' ? 'accepted' : 'rejected',
            }
          : r
      );
    }

    resolvedCount++;
  }

  const nextMeta: IDocTemplateMetadata = {
    ...prevMeta,
    revisions,
  };
  nextSnapshot.body = body;
  writeDocTemplateMetadataToSnapshot(nextSnapshot, nextMeta);
  return { snapshot: nextSnapshot, metadata: nextMeta, resolvedCount };
}

function toSafeExprNumber(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  if (typeof val === 'boolean') return val ? 1 : 0;
  if (typeof val === 'string') {
    const cleaned = val.replace(/[¥￥$,，\s]/g, '').trim();
    if (!cleaned) return 0;
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : 0;
  }
  return 0;
}

function splitTopLevelCommaArgs(inner: string): string[] {
  const args: string[] = [];
  let depth = 0;
  let cur = '';
  for (let i = 0; i < inner.length; i++) {
    const ch = inner[i];
    if (ch === '(') {
      depth++;
      cur += ch;
    } else if (ch === ')') {
      depth = Math.max(0, depth - 1);
      cur += ch;
    } else if (ch === ',' && depth === 0) {
      args.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  if (cur.trim() || args.length > 0) {
    args.push(cur.trim());
  }
  return args;
}

function evalNumericDocExpression(raw: string, values: Record<string, unknown>): number | null {
  const src = raw.trim();
  if (!src) return null;

  let built = '';
  let i = 0;

  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if ('+-*/()'.includes(ch)) {
      built += ch;
      i++;
      continue;
    }
    // Numeric literal
    if ((ch >= '0' && ch <= '9') || ch === '.') {
      const numStart = i;
      while (i < src.length && ((src[i] >= '0' && src[i] <= '9') || src[i] === '.')) {
        i++;
      }
      built += src.slice(numStart, i);
      continue;
    }
    // Identifier or function call
    if (/[a-zA-Z_\u4e00-\u9fa5]/.test(ch)) {
      const idStart = i;
      while (i < src.length && /[a-zA-Z0-9_.\u4e00-\u9fa5]/.test(src[i])) {
        i++;
      }
      const ident = src.slice(idStart, i);
      let k = i;
      while (k < src.length && /\s/.test(src[k])) k++;

      if (src[k] === '(') {
        // Find matching closing paren
        let depth = 1;
        let p = k + 1;
        while (p < src.length && depth > 0) {
          if (src[p] === '(') depth++;
          else if (src[p] === ')') depth--;
          p++;
        }
        if (depth !== 0) return null;
        const innerStr = src.slice(k + 1, p - 1);
        i = p;

        const fnUpper = ident.toUpperCase();
        const rawArgs = splitTopLevelCommaArgs(innerStr).filter(Boolean);
        if (fnUpper === 'IF') {
          if (rawArgs.length < 2) return null;
          const condOk = evaluateVisibleIfCondition(rawArgs[0], values);
          const chosenArg = condOk ? rawArgs[1] : (rawArgs[2] ?? '0');
          const chosenVal = evalNumericDocExpression(chosenArg, values);
          if (chosenVal === null) return null;
          built += chosenVal < 0 ? `(${chosenVal})` : String(chosenVal);
          continue;
        }

        if (fnUpper === 'ABS') {
          if (rawArgs.length === 0) return null;
          const xVal = evalNumericDocExpression(rawArgs[0], values);
          if (xVal === null) return null;
          built += String(Math.abs(xVal));
          continue;
        }

        if (fnUpper === 'ROUND') {
          if (rawArgs.length === 0) return null;
          const xVal = evalNumericDocExpression(rawArgs[0], values);
          if (xVal === null) return null;
          const digitsVal = rawArgs[1] ? evalNumericDocExpression(rawArgs[1], values) : 2;
          const digits = Math.max(0, Math.min(8, Math.round(digitsVal ?? 2)));
          const factor = 10 ** digits;
          const rounded = Math.round((xVal + Number.EPSILON) * factor) / factor;
          built += rounded < 0 ? `(${rounded})` : String(rounded);
          continue;
        }

        const evaluatedNums: number[] = [];
        for (const arg of rawArgs) {
          const directVal = resolvePathValue(values, arg);
          if (Array.isArray(directVal)) {
            for (const el of directVal) {
              evaluatedNums.push(toSafeExprNumber(el));
            }
          } else {
            const v = evalNumericDocExpression(arg, values);
            if (v === null) return null;
            evaluatedNums.push(v);
          }
        }

        let fnResult = 0;
        if (fnUpper === 'SUM') {
          fnResult = evaluatedNums.reduce((a, b) => a + b, 0);
        } else if (fnUpper === 'AVG' || fnUpper === 'AVERAGE') {
          fnResult =
            evaluatedNums.length > 0
              ? evaluatedNums.reduce((a, b) => a + b, 0) / evaluatedNums.length
              : 0;
        } else if (fnUpper === 'MIN') {
          fnResult = evaluatedNums.length > 0 ? Math.min(...evaluatedNums) : 0;
        } else if (fnUpper === 'MAX') {
          fnResult = evaluatedNums.length > 0 ? Math.max(...evaluatedNums) : 0;
        } else if (fnUpper === 'COUNT') {
          fnResult = evaluatedNums.length;
        } else {
          return null;
        }

        built += fnResult < 0 ? `(${fnResult})` : String(fnResult);
        continue;
      }

      const resolved = resolvePathValue(values, ident) ?? values[ident];
      const numVal = toSafeExprNumber(resolved);
      built += numVal < 0 ? `(${numVal})` : String(numVal);
      continue;
    }

    return null;
  }

  return evalSafeArithmeticTokens(built);
}

/**
 * CSP-safe pure-TS document expression evaluator supporting arithmetic (`+ - * / ()`),
 * field keys (`price * qty`), `SUM(...)`, `ROUND(x, n)`, `AVG(...)`, `MIN(...)`, `MAX(...)`, and `CNMONEY(x)`.
 */
export function evaluateSafeDocExpression(
  rawExpr: string,
  values: Record<string, unknown>
): string | null {
  const expr = rawExpr.trim().replace(/^=/, '').trim();
  if (!expr) return null;

  const cnMatch = expr.match(/^CNMONEY\s*\(([\s\S]+)\)$/i);
  if (cnMatch) {
    const inner = cnMatch[1].trim();
    const numVal = evalNumericDocExpression(inner, values);
    if (numVal === null) return null;
    return numberToChineseUpperMoney(numVal);
  }

  const ifMatch = expr.match(/^IF\s*\(([\s\S]+)\)$/i);
  if (ifMatch) {
    const args = splitTopLevelCommaArgs(ifMatch[1]);
    if (args.length >= 2) {
      const condOk = evaluateVisibleIfCondition(args[0], values);
      const branch = (condOk ? args[1] : (args[2] ?? '0')).trim();
      if ((branch.startsWith("'") && branch.endsWith("'")) || (branch.startsWith('"') && branch.endsWith('"'))) {
        return branch.slice(1, -1);
      }
      const subEval = evaluateSafeDocExpression(branch, values);
      return subEval ?? branch;
    }
  }

  const val = evalNumericDocExpression(expr, values);
  if (val === null || !Number.isFinite(val)) return null;
  const rounded4 = Math.round((val + Number.EPSILON) * 10000) / 10000;
  return String(Number(rounded4.toFixed(4)));
}

export function buildLiveDocFormContext(
  snapshot: IDocumentData,
  extraData?: Record<string, unknown>
): Record<string, unknown> {
  const controls = listDocSdtControls(snapshot);
  const displayMap: Record<string, string> = {};
  const ctx: Record<string, unknown> = {
    ...(extraData ? Tools.deepClone(extraData) : {}),
  };

  const assignDotted = (target: Record<string, unknown>, path: string, val: unknown) => {
    target[path] = val;
    if (!path.includes('.')) return;
    const parts = path.split('.').filter(Boolean);
    let cur: Record<string, unknown> = target;
    for (let i = 0; i < parts.length - 1; i++) {
      const k = parts[i];
      if (cur[k] == null || typeof cur[k] !== 'object') {
        cur[k] = {};
      }
      cur = cur[k] as Record<string, unknown>;
    }
    cur[parts[parts.length - 1]] = val;
  };

  for (const ctrl of controls) {
    if (ctrl.tag) {
      ctx[ctrl.tag] = ctrl.value;
      displayMap[ctrl.tag] = ctrl.displayText;
    }
    if (ctrl.alias && ctx[ctrl.alias] === undefined) {
      ctx[ctrl.alias] = ctrl.value;
      displayMap[ctrl.alias] = ctrl.displayText;
    }
    if (ctrl.bindingPath) {
      assignDotted(ctx, ctrl.bindingPath, ctrl.value);
      displayMap[ctrl.bindingPath] = ctrl.displayText;
    }
    ctx[ctrl.id] = ctrl.value;
    displayMap[ctrl.id] = ctrl.displayText;
  }

  ctx.__displayMap = displayMap;
  return ctx;
}

/**
 * Evaluates all SDT controls that define `computedExpr` in topological/multi-pass fixed-point order,
 * updating their SDT value, display text, and risk highlight styling in-place on `snapshot`.
 */
export function evaluateComputedSdtControlsInPlace(
  snapshot: IDocumentData,
  extraData?: Record<string, unknown>
): boolean {
  if (!snapshot.body) return false;
  const initialControls = listDocSdtControls(snapshot).filter((c) => Boolean(c.computedExpr?.trim()));
  if (initialControls.length === 0) return false;

  const maxPasses = initialControls.length + 1;
  let anyMutated = false;

  for (let pass = 0; pass < maxPasses; pass++) {
    let passChanged = false;
    const currentComputed = listDocSdtControls(snapshot).filter((c) => Boolean(c.computedExpr?.trim()));

    for (const ctrl of currentComputed) {
      const liveBody = snapshot.body!;
      const targetRange = liveBody.customRanges?.find(
        (r) => r.rangeId === ctrl.id && r.rangeType === CustomRangeType.SDT
      );
      if (!targetRange || !ctrl.computedExpr) continue;

      const ctx = buildLiveDocFormContext(snapshot, extraData);
      const computedVal = evaluateSafeDocExpression(ctrl.computedExpr, ctx);
      if (computedVal === null) continue;

      const latestResolved = parseSdtRangeToResolved(liveBody, targetRange);
      if (!latestResolved) continue;

      const { text, showingPlaceholder, normalizedValue } = formatSdtDisplayText(
        latestResolved,
        computedVal
      );

      if (
        !latestResolved.showingPlaceholder &&
        String(latestResolved.value) === String(normalizedValue) &&
        latestResolved.displayText === text
      ) {
        continue;
      }

      const nextProps = buildSdtPropertiesFromSpec(latestResolved, showingPlaceholder, normalizedValue);
      const matchedHighlight = !showingPlaceholder
        ? matchSdtHighlightRule(latestResolved.highlightRules, `${text} ${String(normalizedValue)}`)
        : undefined;
      const style = computeSdtVisualStyle(
        latestResolved.kind,
        latestResolved.lock,
        showingPlaceholder,
        Boolean(latestResolved.bindingPath),
        matchedHighlight,
        latestResolved.visualChrome
      );

      const oldLen = targetRange.endIndex - targetRange.startIndex + 1;
      snapshot.body = spliceDocumentBodySpan(
        liveBody,
        targetRange.startIndex,
        targetRange.endIndex,
        text,
        {
          targetRangeId: latestResolved.id,
          updatedRangeProperties: nextProps,
          textStyle: style,
        }
      );

      const meta = readDocTemplateMetadataFromSnapshot(snapshot);
      if (meta.revisions?.length && text.length !== oldLen) {
        meta.revisions = shiftTrackRevisions(
          meta.revisions,
          targetRange.startIndex,
          oldLen,
          text.length
        );
        writeDocTemplateMetadataToSnapshot(snapshot, meta);
      }

      passChanged = true;
      anyMutated = true;
    }

    if (!passChanged) break;
  }

  return anyMutated;
}

export function evaluateComputedSdtControls(
  snapshot: IDocumentData,
  extraData?: Record<string, unknown>
): IDocumentData {
  const cloned = Tools.deepClone(snapshot);
  evaluateComputedSdtControlsInPlace(cloned, extraData);
  return cloned;
}

export function toControlSpecSnapshot(ctrl: IDocResolvedSdtControl): IDocSdtControlSpec {
  return {
    id: ctrl.id,
    kind: ctrl.kind,
    alias: ctrl.alias,
    tag: ctrl.tag,
    ...(ctrl.conceptId ? { conceptId: ctrl.conceptId } : {}),
    ...(ctrl.deletable !== undefined ? { deletable: ctrl.deletable } : {}),
    ...(ctrl.cascaderOptions?.length ? { cascaderOptions: Tools.deepClone(ctrl.cascaderOptions) } : {}),
    ...(ctrl.cascaderSeparator !== undefined ? { cascaderSeparator: ctrl.cascaderSeparator } : {}),
    placeholder: ctrl.placeholder,
    bindingPath: ctrl.bindingPath,
    required: ctrl.required,
    lock: ctrl.lock,
    checked: ctrl.checked,
    dateFormat: ctrl.dateFormat,
    listItems: ctrl.listItems ? Tools.deepClone(ctrl.listItems) : undefined,
    highlightRules: ctrl.highlightRules ? Tools.deepClone(ctrl.highlightRules) : undefined,
    visibleIf: ctrl.visibleIf,
    computedExpr: ctrl.computedExpr,
    min: ctrl.min,
    max: ctrl.max,
    zoneLock: ctrl.zoneLock,
    visualChrome: ctrl.visualChrome,
    prefix: ctrl.prefix,
    postfix: ctrl.postfix,
    validatorPreset: ctrl.validatorPreset,
    validatorPattern: ctrl.validatorPattern,
    validatorMessage: ctrl.validatorMessage,
    editableRoles: ctrl.editableRoles ? [...ctrl.editableRoles] : undefined,
  };
}

/**
 * Evaluates live reactive `visibleIf` clauses (`IDocVisibilityClause[]` + SDT controls with `visibleIf`),
 * hiding non-matching clauses while backing up `cachedTemplateText` and restoring hidden clauses back into
 * the document body whenever the controlling condition becomes true again!
 */
export function evaluateLiveVisibilityClauses(
  snapshot: IDocumentData,
  metadataOverride?: IDocTemplateMetadata
): {
  snapshot: IDocumentData;
  metadata: IDocTemplateMetadata;
  changed: boolean;
} {
  const nextSnapshot = Tools.deepClone(snapshot);
  const meta = Tools.deepClone(metadataOverride ?? readDocTemplateMetadataFromSnapshot(nextSnapshot));
  if (!nextSnapshot.body) {
    return { snapshot: nextSnapshot, metadata: meta, changed: false };
  }

  const clauses: IDocVisibilityClause[] = [...(meta.visibilityClauses ?? [])];
  const liveControls = listDocSdtControls(nextSnapshot);

  // Auto-discover any SDT control in the body with `visibleIf` and sync its latest template backup
  liveControls.forEach((ctrl, idx) => {
    if (!ctrl.visibleIf?.trim()) return;
    const prevCtrl = idx > 0 ? liveControls[idx - 1] : undefined;
    const existing = clauses.find(
      (c) => c.controlId === ctrl.id || c.id === `clause_sdt_${ctrl.id}`
    );
    if (existing) {
      existing.visibleIf = ctrl.visibleIf;
      existing.cachedTemplateText = ctrl.displayText;
      existing.cachedSdtSpec = toControlSpecSnapshot(ctrl);
      existing.cachedSdtValue = ctrl.showingPlaceholder ? '' : ctrl.value;
      existing.anchorOffset = ctrl.startIndex;
      if (!existing.afterControlId && prevCtrl) {
        existing.afterControlId = prevCtrl.id;
      }
      existing.currentlyVisible = true;
    } else {
      clauses.push({
        id: `clause_sdt_${ctrl.id}`,
        controlId: ctrl.id,
        visibleIf: ctrl.visibleIf,
        cachedTemplateText: ctrl.displayText,
        cachedSdtSpec: toControlSpecSnapshot(ctrl),
        cachedSdtValue: ctrl.showingPlaceholder ? '' : ctrl.value,
        anchorOffset: ctrl.startIndex,
        afterControlId: prevCtrl?.id,
        currentlyVisible: true,
      });
    }
  });

  // Initialize `currentlyVisible` & `anchorOffset` for explicit text/paragraph clauses
  for (const clause of clauses) {
    if (!clause.controlId && clause.cachedTemplateText && clause.currentlyVisible === undefined) {
      const idx = nextSnapshot.body.dataStream.indexOf(clause.cachedTemplateText);
      clause.currentlyVisible = idx >= 0;
      if (idx >= 0 && clause.anchorOffset === undefined) {
        clause.anchorOffset = idx;
      }
    }
  }

  if (clauses.length === 0) {
    return { snapshot: nextSnapshot, metadata: meta, changed: false };
  }

  const ctx = buildLiveDocFormContext(nextSnapshot, meta.sampleData);
  let workingBody = nextSnapshot.body;
  let changed = false;

  for (const clause of clauses) {
    const shouldShow = evaluateVisibleIfCondition(clause.visibleIf, ctx);

    if (!shouldShow) {
      if (clause.controlId) {
        const range = workingBody.customRanges?.find(
          (r) => r.rangeId === clause.controlId && r.rangeType === CustomRangeType.SDT
        );
        if (range) {
          const resolved = parseSdtRangeToResolved(workingBody, range);
          if (resolved) {
            clause.cachedTemplateText = resolved.displayText;
            clause.cachedSdtSpec = toControlSpecSnapshot(resolved);
            clause.cachedSdtValue = resolved.showingPlaceholder ? '' : resolved.value;
          }
          clause.anchorOffset = range.startIndex;
          workingBody = spliceDocumentBodySpan(workingBody, range.startIndex, range.endIndex, '');
          workingBody.customRanges = (workingBody.customRanges ?? []).filter(
            (r) => r.rangeId !== clause.controlId
          );
          clause.currentlyVisible = false;
          changed = true;
        }
      } else if (clause.cachedTemplateText) {
        const cleanTpl = clause.cachedTemplateText.replace(/[\r\n]/g, '');
        if (cleanTpl) {
          const foundIdx = workingBody.dataStream.indexOf(cleanTpl);
          if (foundIdx >= 0) {
            clause.anchorOffset = foundIdx;
            workingBody = spliceDocumentBodySpan(
              workingBody,
              foundIdx,
              foundIdx + cleanTpl.length - 1,
              ''
            );
            clause.currentlyVisible = false;
            changed = true;
          }
        }
      }
    } else if (clause.currentlyVisible === false) {
      const maxInsertOffset = Math.max(0, workingBody.dataStream.length - 2);
      if (clause.controlId && clause.cachedSdtSpec) {
        const alreadyExists = workingBody.customRanges?.some((r) => r.rangeId === clause.controlId);
        if (!alreadyExists) {
          let restoreAt = Math.min(Math.max(0, clause.anchorOffset ?? maxInsertOffset), maxInsertOffset);
          if (clause.afterControlId) {
            const afterRange = workingBody.customRanges?.find(
              (r) => r.rangeId === clause.afterControlId
            );
            if (afterRange && restoreAt <= afterRange.endIndex) {
              restoreAt = Math.min(afterRange.endIndex + 1, maxInsertOffset);
            }
          }
          const inserted = insertSdtControlIntoBody(
            workingBody,
            restoreAt,
            { ...clause.cachedSdtSpec, id: clause.controlId },
            clause.cachedSdtValue
          );
          workingBody = inserted.body;
          clause.currentlyVisible = true;
          changed = true;
        }
      } else if (clause.cachedTemplateText) {
        const cleanTpl = clause.cachedTemplateText.replace(/[\r\n]/g, '');
        if (cleanTpl && !workingBody.dataStream.includes(cleanTpl)) {
          let restoreAt = Math.min(Math.max(0, clause.anchorOffset ?? maxInsertOffset), maxInsertOffset);
          for (const existing of workingBody.customRanges ?? []) {
            if (restoreAt > existing.startIndex && restoreAt <= existing.endIndex) {
              restoreAt = Math.min(existing.endIndex + 1, maxInsertOffset);
            }
          }
          workingBody = spliceDocumentBodySpan(workingBody, restoreAt, restoreAt - 1, cleanTpl);
          clause.currentlyVisible = true;
          changed = true;
        }
      }
    }
  }

  nextSnapshot.body = workingBody;
  const nextMeta: IDocTemplateMetadata = {
    ...meta,
    visibilityClauses: clauses,
  };
  writeDocTemplateMetadataToSnapshot(nextSnapshot, nextMeta);

  if (changed) {
    evaluateComputedSdtControlsInPlace(nextSnapshot, nextMeta.sampleData);
  }

  return { snapshot: nextSnapshot, metadata: nextMeta, changed };
}

/**
 * Computes real-time document statistics & SDT form completion metrics.
 * Note: `completionRate` is a normalized ratio in `[0, 1]` (`1` when `sdtRequiredCount === 0`).
 */
export function getDocumentStats(snapshot: Partial<IDocumentData> | null | undefined): IDocDocumentStats {
  const body = snapshot?.body;
  const rawStream = body?.dataStream ?? '';
  const cleanText = rawStream.replace(/[\r\n\u0000-\u001F]/g, '');
  const charCount = Array.from(cleanText).length;
  const nonWhitespaceStr = cleanText.replace(/\s+/g, '');
  const nonWhitespaceCharCount = Array.from(nonWhitespaceStr).length;

  const cjkMatches = cleanText.match(/[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]/g);
  const cjkCharCount = cjkMatches ? cjkMatches.length : 0;
  const latinWords = cleanText
    .replace(/[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]/g, ' ')
    .match(/[A-Za-z0-9]+(?:['’-][A-Za-z0-9]+)*/g);
  const wordCount = cjkCharCount + (latinWords ? latinWords.length : 0);

  const paragraphCount = body?.paragraphs?.length ?? 0;
  const tableCount = body?.tables?.length ?? 0;

  const controls = listDocSdtControls(snapshot as IDocumentData | null | undefined);
  const sdtTotalCount = controls.length;
  const requiredControls = controls.filter((c) => c.required);
  const sdtRequiredCount = requiredControls.length;
  const sdtFilledRequiredCount = requiredControls.filter((c) =>
    c.kind === 'checkbox'
      ? c.value === true
      : !c.showingPlaceholder && String(c.value ?? '').trim() !== ''
  ).length;

  const completionRate =
    sdtRequiredCount === 0
      ? 1
      : Math.round((sdtFilledRequiredCount / sdtRequiredCount) * 10000) / 10000;

  return {
    charCount,
    nonWhitespaceCharCount,
    cjkCharCount,
    wordCount,
    paragraphCount,
    tableCount,
    sdtTotalCount,
    sdtRequiredCount,
    sdtFilledRequiredCount,
    completionRate,
  };
}

function computeTextEditLengths(beforeText: string, afterText: string): {
  addedLength: number;
  removedLength: number;
} {
  if (beforeText === afterText) {
    return { addedLength: 0, removedLength: 0 };
  }
  const a = Array.from(beforeText);
  const b = Array.from(afterText);

  let prefix = 0;
  const minLen = Math.min(a.length, b.length);
  while (prefix < minLen && a[prefix] === b[prefix]) {
    prefix++;
  }

  let suffix = 0;
  while (
    suffix < a.length - prefix &&
    suffix < b.length - prefix &&
    a[a.length - 1 - suffix] === b[b.length - 1 - suffix]
  ) {
    suffix++;
  }

  const midA = a.slice(prefix, a.length - suffix);
  const midB = b.slice(prefix, b.length - suffix);

  if (midA.length === 0) {
    return { addedLength: midB.length, removedLength: 0 };
  }
  if (midB.length === 0) {
    return { addedLength: 0, removedLength: midA.length };
  }

  // Exact LCS on middle window up to 1500x1500 codepoints; linear fallback for huge documents
  if (midA.length * midB.length <= 2_250_000) {
    const m = midB.length;
    let prev = new Uint32Array(m + 1);
    let curr = new Uint32Array(m + 1);
    for (let i = 0; i < midA.length; i++) {
      const ca = midA[i];
      for (let j = 0; j < m; j++) {
        if (ca === midB[j]) {
          curr[j + 1] = prev[j] + 1;
        } else {
          curr[j + 1] = prev[j + 1] >= curr[j] ? prev[j + 1] : curr[j];
        }
      }
      const tmp = prev;
      prev = curr;
      curr = tmp;
      curr.fill(0);
    }
    const lcsLen = prev[m];
    return {
      addedLength: midB.length - lcsLen,
      removedLength: midA.length - lcsLen,
    };
  }

  return {
    addedLength: midB.length,
    removedLength: midA.length,
  };
}

/**
 * Compares two `IDocumentData` snapshots, returning structured SDT form field diffs
 * (`fieldDiffs`) plus exact plain-text insertion/deletion character counts (`textChanged`, `addedLength`, `removedLength`).
 */
export function diffDocSnapshots(
  beforeSnapshot: Partial<IDocumentData> | null | undefined,
  afterSnapshot: Partial<IDocumentData> | null | undefined
): IDocSnapshotDiffResult {
  const beforeControls = listDocSdtControls(beforeSnapshot as IDocumentData | null | undefined);
  const afterControls = listDocSdtControls(afterSnapshot as IDocumentData | null | undefined);

  const beforeMap = new Map<string, IDocResolvedSdtControl>();
  const orderedKeys: string[] = [];
  for (const ctrl of beforeControls) {
    const key = ctrl.tag || ctrl.bindingPath || ctrl.id;
    if (!beforeMap.has(key)) {
      beforeMap.set(key, ctrl);
      orderedKeys.push(key);
    }
  }

  const afterMap = new Map<string, IDocResolvedSdtControl>();
  for (const ctrl of afterControls) {
    const key = ctrl.tag || ctrl.bindingPath || ctrl.id;
    if (!afterMap.has(key)) {
      afterMap.set(key, ctrl);
      if (!beforeMap.has(key)) {
        orderedKeys.push(key);
      }
    }
  }

  const fieldDiffs: IDocFieldDiffItem[] = [];
  for (const key of orderedKeys) {
    const bCtrl = beforeMap.get(key);
    const aCtrl = afterMap.get(key);
    const beforeValue = bCtrl ? bCtrl.value : undefined;
    const afterValue = aCtrl ? aCtrl.value : undefined;
    if (beforeValue !== afterValue) {
      fieldDiffs.push({
        key,
        alias: (aCtrl ?? bCtrl)!.alias,
        beforeValue,
        afterValue,
      });
    }
  }

  const beforeText = (beforeSnapshot?.body?.dataStream ?? '').replace(/[\r\n\u0000-\u001F]/g, '');
  const afterText = (afterSnapshot?.body?.dataStream ?? '').replace(/[\r\n\u0000-\u001F]/g, '');
  const textChanged = beforeText !== afterText;
  const { addedLength, removedLength } = computeTextEditLengths(beforeText, afterText);

  return {
    fieldDiffs,
    textChanged,
    addedLength,
    removedLength,
  };
}
