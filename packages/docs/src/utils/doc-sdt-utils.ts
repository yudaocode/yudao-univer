import {
  BooleanNumber,
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type ICustomRange,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  type ISdtCustomRange,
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
  type DocInlinePlaceholderSyntax,
  type DocSdtControlKind,
  type DocSdtLockPolicy,
  type DocSdtValidatorPreset,
  type DocSdtVisualChrome,
  DocTemplateProtocolError,
  type DocTrackRevisionStatus,
  type DocTrackRevisionType,
  type DocWorkMode,
  type IDocBookmark,
  type IDocCalloutBlock,
  type IDocCaptionEntry,
  type IDocCascaderNode,
  type IDocCatalogItem,
  type IDocCellBorderEdgeSpec,
  type IDocCommentReply,
  type IDocCommentThread,
  type IDocCrossReference,
  type IDocDocumentStats,
  type IDocEmbeddedChart,
  type IDocEmbeddedCodeBlockEntry,
  type IDocFieldDiffItem,
  type IDocFieldEntry,
  type IDocFormValidationIssue,
  type IDocFormValidationResult,
  type IDocInlinePlaceholderMatch,
  type IDocLineNumberingConfig,
  type IDocMiniSheet,
  type IDocNoteEntry,
  type IDocParsedBindingKey,
  type IDocPermissionConfig,
  type IDocQuoteBlock,
  type IDocResolvedSdtControl,
  type IDocRiskAlertItem,
  type IDocSdtControlSpec,
  type IDocSdtHighlightRule,
  type IDocSdtOptionItem,
  type IDocSmartArtSpec,
  type IDocSnapshotDiffResult,
  type IDocTableCellBorders,
  type IDocTableCellProperties,
  type IDocTableRowLoop,
  type IDocTableRowLoopConfig,
  type IDocTableSummary,
  type IDocTemplateBindingEntry,
  type IDocTemplateMetadata,
  type IDocTemplateSummary,
  type IDocTrackRevision,
  type IDocVisibilityClause,
  DOC_DRAWING_PLUGIN_RESOURCE,
  YUDAO_DOCS_CALLOUTS,
  YUDAO_DOCS_CAPTIONS,
  YUDAO_DOCS_CHARTS,
  YUDAO_DOCS_CODE_BLOCKS,
  YUDAO_DOCS_CROSS_REFS,
  YUDAO_DOCS_FOOTNOTES,
  YUDAO_DOCS_LINE_NUMBERING,
  YUDAO_DOCS_MINI_SHEETS,
  YUDAO_DOCS_PERMISSION_CONFIG_RESOURCE,
  YUDAO_DOCS_REVISIONS,
  YUDAO_DOCS_SMARTART,
  YUDAO_DOCS_TEMPLATE_RESOURCE,
} from '../types/doc-sdt';
import { buildQrOrBarcodeDataUri, encodeUtf8Base64DataUri } from './doc-medical-and-blocks';
import { evaluateCascadeCondition, evaluateDocCascadeRules } from './doc-cascade-and-particles';
import { computeAuthorInitials, sanitizeDocHyperlinkUrl } from './doc-round3-enhancements';
import {
  estimateDocOffsetPageNumber,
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
const EXPLICIT_NESTED_LIST_TOKEN_RE = new RegExp(`(?:\\$|#)\\{#(${PATH_PART})\\}`, 'gu');
const ANY_CELL_TOKEN_RE = new RegExp(`(?:\\$|#)\\{(#?)(${PATH_PART})\\}`, 'gu');
export const INLINE_VALUE_TOKEN_RE = new RegExp(`(?:\\$|#)\\{(#?${PATH_PART})\\}`, 'gu');

export function parseDocBindingKey(rawKey: string): IDocParsedBindingKey {
  const trimmed = typeof rawKey === 'string' ? rawKey.trim() : '';
  let inner = trimmed;
  const wrappedMatch = inner.match(/^(?:\$|#)\{([\s\S]*)\}$/);
  if (wrappedMatch) {
    inner = wrappedMatch[1]!.trim();
  }
  inner = inner.replace(/^#/, '').trim();
  const dotIdx = inner.indexOf('.');
  if (dotIdx > 0 && dotIdx < inner.length - 1) {
    const datasetCode = inner.slice(0, dotIdx).replace(/\[\d+\]$/, '').trim();
    const fieldPath = inner.slice(dotIdx + 1).trim();
    return {
      rawKey: trimmed,
      ...(datasetCode ? { datasetCode } : {}),
      fieldPath,
    };
  }
  return {
    rawKey: trimmed,
    fieldPath: inner,
  };
}

/**
 * Stateless inline placeholder scanner (`${...}` / `#{...}`) that constructs a fresh RegExp
 * instance per invocation so callers never experience shared `lastIndex` cursor bugs.
 */
export function extractDocInlinePlaceholders(
  text: string,
  syntax: DocInlinePlaceholderSyntax = 'both'
): IDocInlinePlaceholderMatch[] {
  if (typeof text !== 'string' || text.length === 0) return [];
  const sigilGroup =
    syntax === 'dollar' ? '(\\$)' : syntax === 'hash' ? '(#)' : '(\\$|#)';
  const re = new RegExp(`${sigilGroup}\\{(#?${PATH_PART})\\}`, 'gu');
  const matches: IDocInlinePlaceholderMatch[] = [];
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const sigil = m[1] === '#' ? 'hash' : 'dollar';
    const rawKey = m[2]!;
    const parsed = parseDocBindingKey(rawKey);
    matches.push({
      token: m[0]!,
      rawKey,
      syntax: sigil,
      index: m.index,
      ...(parsed.datasetCode ? { datasetCode: parsed.datasetCode } : {}),
      fieldPath: parsed.fieldPath,
    });
  }
  return matches;
}

export function extractDocFieldInstruction(
  range: Pick<ICustomRange, 'properties'> | null | undefined
): string | undefined {
  const props = (range?.properties ?? undefined) as Record<string, any> | undefined;
  if (!props) return undefined;
  if (typeof props.fieldInstr === 'string' && props.fieldInstr.trim().length > 0) {
    return props.fieldInstr.trim();
  }
  if (props.yudaoBlockKind === 'docField' || props.field != null) {
    const fallback = props.instrText ?? props.field?.instrText ?? props.field?.fieldType;
    if (typeof fallback === 'string' && fallback.trim().length > 0) {
      return fallback.trim();
    }
  }
  return undefined;
}

export function isDynamicPageFieldInstruction(instr?: string | null): boolean {
  if (!instr || typeof instr !== 'string') return false;
  const firstToken = (instr.trim().replace(/^\\+/, '').split(/[\s\\]+/)[0] || '').toUpperCase();
  return (
    firstToken === 'PAGE' ||
    firstToken === 'NUMPAGES' ||
    firstToken === 'SECTIONPAGES' ||
    firstToken === 'PAGEREF'
  );
}

export function resolvePathValue(source: Record<string, unknown> | undefined, path?: string): unknown {
  if (!source || !path) return undefined;
  if (!path.includes('.') && !path.includes('[')) {
    return Object.prototype.hasOwnProperty.call(source, path) ? source[path] : undefined;
  }
  const parts = path.replace(/\[(\d+)\]/g, '.$1').split('.').filter(Boolean);
  let cur: unknown = source;
  for (const key of parts) {
    if (cur == null || typeof cur !== 'object') {
      cur = undefined;
      break;
    }
    cur = (cur as Record<string, unknown>)[key];
  }
  if (cur !== undefined) {
    return cur;
  }
  return Object.prototype.hasOwnProperty.call(source, path) ? source[path] : undefined;
}

function parseNamedDocResourceArray<T>(
  resources: IDocumentData['resources'] | undefined,
  resourceName: string
): T[] {
  const entry = (resources ?? []).find((r) => r.name === resourceName);
  if (!entry?.data) return [];
  try {
    const parsed = JSON.parse(entry.data);
    if (Array.isArray(parsed)) return parsed as T[];
    if (parsed && typeof parsed === 'object') {
      if (Array.isArray((parsed as { items?: unknown }).items)) {
        return (parsed as { items: T[] }).items;
      }
      return Object.values(parsed as Record<string, T>);
    }
    return [];
  } catch {
    return [];
  }
}

function parseNamedDocResourceObject<T extends object>(
  resources: IDocumentData['resources'] | undefined,
  resourceName: string
): T | undefined {
  const entry = (resources ?? []).find((r) => r.name === resourceName);
  if (!entry?.data) return undefined;
  try {
    const parsed = JSON.parse(entry.data);
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
      return parsed as T;
    }
    return undefined;
  } catch {
    return undefined;
  }
}

export function readDocTemplateMetadataFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocTemplateMetadata {
  const resources = snapshot?.resources;
  const entry = (resources ?? []).find((r) => r.name === YUDAO_DOCS_TEMPLATE_RESOURCE);
  let base: IDocTemplateMetadata = {};
  if (entry?.data) {
    try {
      const parsed = JSON.parse(entry.data) as IDocTemplateMetadata;
      if (parsed && typeof parsed === 'object') {
        base = parsed;
      }
    } catch {
      base = {};
    }
  }

  const calloutsRes = parseNamedDocResourceArray<IDocCalloutBlock>(resources, YUDAO_DOCS_CALLOUTS);
  if (calloutsRes.length > 0 && !base.callouts?.length) {
    base.callouts = calloutsRes;
  }

  const codeBlocksRes = parseNamedDocResourceArray<IDocEmbeddedCodeBlockEntry>(
    resources,
    YUDAO_DOCS_CODE_BLOCKS
  );
  if (codeBlocksRes.length > 0 && !base.codeBlocks?.length) {
    base.codeBlocks = codeBlocksRes;
  }

  const chartsRes = parseNamedDocResourceArray<IDocEmbeddedChart>(resources, YUDAO_DOCS_CHARTS);
  if (chartsRes.length > 0) {
    const mergedCharts: Record<string, IDocEmbeddedChart & { id: string }> = {
      ...(base.docCharts ?? {}),
    };
    chartsRes.forEach((ch, idx) => {
      if (!ch || typeof ch !== 'object') return;
      const cid = ch.id || `chart_res_${idx + 1}`;
      if (!mergedCharts[cid]) {
        mergedCharts[cid] = { ...ch, id: cid };
      }
    });
    base.docCharts = mergedCharts;
  }

  const footnotesRes = parseNamedDocResourceArray<IDocNoteEntry>(resources, YUDAO_DOCS_FOOTNOTES);
  if (footnotesRes.length > 0 && !base.docNotes?.length) {
    base.docNotes = footnotesRes;
  }

  const miniSheetsRes = parseNamedDocResourceArray<IDocMiniSheet>(resources, YUDAO_DOCS_MINI_SHEETS);
  if (miniSheetsRes.length > 0) {
    const mergedSheets: Record<string, IDocMiniSheet> = {
      ...(base.miniSheets ?? {}),
    };
    miniSheetsRes.forEach((ms, idx) => {
      if (!ms || typeof ms !== 'object') return;
      const sid = ms.id || `minisheet_${idx + 1}`;
      if (!mergedSheets[sid]) {
        mergedSheets[sid] = { ...ms, id: sid };
      }
    });
    base.miniSheets = mergedSheets;
  }

  const revisionsRes = parseNamedDocResourceArray<IDocTrackRevision>(resources, YUDAO_DOCS_REVISIONS);
  if (revisionsRes.length > 0 && !base.revisions?.length) {
    base.revisions = revisionsRes;
  }

  const smartArtsRes = parseNamedDocResourceArray<IDocSmartArtSpec & { id?: string }>(
    resources,
    YUDAO_DOCS_SMARTART
  );
  if (smartArtsRes.length > 0) {
    const mergedSmartArts: Record<string, IDocSmartArtSpec & { id: string }> = {
      ...(base.smartArts ?? {}),
    };
    smartArtsRes.forEach((sa, idx) => {
      if (!sa || typeof sa !== 'object') return;
      const sid = sa.id || `smartart_res_${idx + 1}`;
      if (!mergedSmartArts[sid]) {
        mergedSmartArts[sid] = { ...sa, id: sid };
      }
    });
    base.smartArts = mergedSmartArts;
  }

  const lineNumberingRes = parseNamedDocResourceObject<IDocLineNumberingConfig>(
    resources,
    YUDAO_DOCS_LINE_NUMBERING
  );
  if (lineNumberingRes && !base.lineNumbering) {
    base.lineNumbering = lineNumberingRes;
  }

  const captionsRes = parseNamedDocResourceArray<IDocCaptionEntry>(resources, YUDAO_DOCS_CAPTIONS);
  if (captionsRes.length > 0 && !base.captions?.length) {
    base.captions = captionsRes;
  }

  const crossRefsRes = parseNamedDocResourceArray<IDocCrossReference>(
    resources,
    YUDAO_DOCS_CROSS_REFS
  );
  if (crossRefsRes.length > 0 && !base.crossRefs?.length) {
    base.crossRefs = crossRefsRes;
  }

  const permissionConfigRes = parseNamedDocResourceObject<IDocPermissionConfig>(
    resources,
    YUDAO_DOCS_PERMISSION_CONFIG_RESOURCE
  );
  if (permissionConfigRes) {
    base.permissionConfig = {
      ...(base.permissionConfig ?? {}),
      ...permissionConfigRes,
      points: {
        ...(base.permissionConfig?.points ?? {}),
        ...(permissionConfigRes.points ?? {}),
      },
      objectLocks: {
        ...(base.permissionConfig?.objectLocks ?? {}),
        ...(permissionConfigRes.objectLocks ?? {}),
      },
    };
  }

  return base;
}

const SYNCED_NAMED_DOC_RESOURCES = new Set<string>([
  YUDAO_DOCS_TEMPLATE_RESOURCE,
  YUDAO_DOCS_CALLOUTS,
  YUDAO_DOCS_CODE_BLOCKS,
  YUDAO_DOCS_CHARTS,
  YUDAO_DOCS_FOOTNOTES,
  YUDAO_DOCS_MINI_SHEETS,
  YUDAO_DOCS_REVISIONS,
  YUDAO_DOCS_SMARTART,
  YUDAO_DOCS_LINE_NUMBERING,
  YUDAO_DOCS_CAPTIONS,
  YUDAO_DOCS_CROSS_REFS,
  YUDAO_DOCS_PERMISSION_CONFIG_RESOURCE,
]);

export function writeDocTemplateMetadataToSnapshot<T extends Partial<IDocumentData>>(
  snapshot: T,
  metadata: IDocTemplateMetadata
): T {
  const resources = [...(snapshot.resources ?? [])].filter(
    (r) => !SYNCED_NAMED_DOC_RESOURCES.has(r.name)
  );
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
    Boolean(metadata.sdtExtendedSpecs && Object.keys(metadata.sdtExtendedSpecs).length > 0) ||
    Boolean(metadata.noteSettings) ||
    Boolean(metadata.docNotes?.length) ||
    Boolean(metadata.company) ||
    Boolean(metadata.customProperties && Object.keys(metadata.customProperties).length > 0) ||
    Boolean(metadata.copyPastePolicy && Object.keys(metadata.copyPastePolicy).length > 0) ||
    Boolean(metadata.sectionOrientations && Object.keys(metadata.sectionOrientations).length > 0) ||
    Boolean(metadata.actionMacros?.length) ||
    Boolean(metadata.paragraphDirections && Object.keys(metadata.paragraphDirections).length > 0) ||
    Boolean(metadata.tableDirections && Object.keys(metadata.tableDirections).length > 0) ||
    Boolean(metadata.tableBorderPresets && Object.keys(metadata.tableBorderPresets).length > 0) ||
    Boolean(metadata.tableCellProperties && Object.keys(metadata.tableCellProperties).length > 0) ||
    Boolean(metadata.listDefinitions && Object.keys(metadata.listDefinitions).length > 0) ||
    Boolean(metadata.listParagraphChecks && Object.keys(metadata.listParagraphChecks).length > 0) ||
    Boolean(metadata.comments?.length) ||
    Boolean(metadata.titleProperties && Object.keys(metadata.titleProperties).length > 0) ||
    Boolean(metadata.miniSheets && Object.keys(metadata.miniSheets).length > 0) ||
    metadata.lineNumbering !== undefined ||
    Boolean(metadata.crossRefs?.length) ||
    Boolean(metadata.pageBorderAndGutter && Object.keys(metadata.pageBorderAndGutter).length > 0) ||
    Boolean(metadata.signatureSeal) ||
    Boolean(metadata.citationStyle) ||
    Boolean(metadata.indexEntries?.length) ||
    Boolean(metadata.termIndexConfig) ||
    Boolean(metadata.permissionConfig && Object.keys(metadata.permissionConfig).length > 0) ||
    Boolean(metadata.authorityCitations?.length) ||
    Boolean(metadata.toaConfig);

  if (hasContent) {
    resources.push({
      id: YUDAO_DOCS_TEMPLATE_RESOURCE,
      name: YUDAO_DOCS_TEMPLATE_RESOURCE,
      data: JSON.stringify(metadata),
    });
  }
  if (metadata.callouts?.length) {
    resources.push({
      id: YUDAO_DOCS_CALLOUTS,
      name: YUDAO_DOCS_CALLOUTS,
      data: JSON.stringify(metadata.callouts),
    });
  }
  if (metadata.codeBlocks?.length) {
    resources.push({
      id: YUDAO_DOCS_CODE_BLOCKS,
      name: YUDAO_DOCS_CODE_BLOCKS,
      data: JSON.stringify(metadata.codeBlocks),
    });
  }
  if (metadata.docCharts && Object.keys(metadata.docCharts).length > 0) {
    resources.push({
      id: YUDAO_DOCS_CHARTS,
      name: YUDAO_DOCS_CHARTS,
      data: JSON.stringify(Object.values(metadata.docCharts)),
    });
  }
  if (metadata.docNotes?.length) {
    resources.push({
      id: YUDAO_DOCS_FOOTNOTES,
      name: YUDAO_DOCS_FOOTNOTES,
      data: JSON.stringify(metadata.docNotes),
    });
  }
  if (metadata.miniSheets && Object.keys(metadata.miniSheets).length > 0) {
    resources.push({
      id: YUDAO_DOCS_MINI_SHEETS,
      name: YUDAO_DOCS_MINI_SHEETS,
      data: JSON.stringify(Object.values(metadata.miniSheets)),
    });
  }
  if (metadata.revisions?.length) {
    resources.push({
      id: YUDAO_DOCS_REVISIONS,
      name: YUDAO_DOCS_REVISIONS,
      data: JSON.stringify(metadata.revisions),
    });
  }
  if (metadata.smartArts && Object.keys(metadata.smartArts).length > 0) {
    resources.push({
      id: YUDAO_DOCS_SMARTART,
      name: YUDAO_DOCS_SMARTART,
      data: JSON.stringify(Object.values(metadata.smartArts)),
    });
  }
  if (metadata.lineNumbering !== undefined) {
    resources.push({
      id: YUDAO_DOCS_LINE_NUMBERING,
      name: YUDAO_DOCS_LINE_NUMBERING,
      data: JSON.stringify(metadata.lineNumbering),
    });
  }
  if (metadata.captions?.length) {
    resources.push({
      id: YUDAO_DOCS_CAPTIONS,
      name: YUDAO_DOCS_CAPTIONS,
      data: JSON.stringify(metadata.captions),
    });
  }
  if (metadata.crossRefs?.length) {
    resources.push({
      id: YUDAO_DOCS_CROSS_REFS,
      name: YUDAO_DOCS_CROSS_REFS,
      data: JSON.stringify(metadata.crossRefs),
    });
  }
  if (metadata.permissionConfig && Object.keys(metadata.permissionConfig).length > 0) {
    resources.push({
      id: YUDAO_DOCS_PERMISSION_CONFIG_RESOURCE,
      name: YUDAO_DOCS_PERMISSION_CONFIG_RESOURCE,
      data: JSON.stringify(metadata.permissionConfig),
    });
  }
  snapshot.resources = resources;
  return snapshot;
}

const WRAP_TEXT_STRING_TO_CODE: Record<string, number> = {
  bothSides: 0,
  left: 1,
  right: 2,
  largest: 3,
};

/**
 * Reconciles `snapshot.drawings` / `snapshot.drawingsOrder` with the `DOC_DRAWING_PLUGIN` entry
 * in `snapshot.resources`, normalizing `unitId`/`subUnitId`, header/footer `isMultiTransform` + `transforms`,
 * and numeric `wrapText` codes without mutating `resources` when no drawings exist.
 */
export function normalizeDocDrawingsAndPluginResource<T extends Partial<IDocumentData>>(
  snapshot: T
): T {
  if (!snapshot || typeof snapshot !== 'object') return snapshot;

  for (const segMap of [snapshot.headers, snapshot.footers]) {
    if (!segMap || typeof segMap !== 'object') continue;
    for (const seg of Object.values(segMap) as Array<any>) {
      const segTables = seg?.body?.tables;
      if (!Array.isArray(segTables) || segTables.length === 0) continue;
      for (const tbl of segTables) {
        const tid = tbl?.tableId;
        if (!tid) continue;
        if (snapshot.tableSource?.[tid] && !seg.tableSource?.[tid]) {
          seg.tableSource = { ...(seg.tableSource ?? {}), [tid]: Tools.deepClone(snapshot.tableSource[tid]) };
        } else if (seg.tableSource?.[tid] && !snapshot.tableSource?.[tid]) {
          snapshot.tableSource = {
            ...(snapshot.tableSource ?? {}),
            [tid]: Tools.deepClone(seg.tableSource[tid]),
          };
        }
      }
    }
  }

  const existingResources = snapshot.resources;
  const pluginIdx = Array.isArray(existingResources)
    ? existingResources.findIndex((r) => r.name === DOC_DRAWING_PLUGIN_RESOURCE)
    : -1;

  let parsedPlugin: { data?: Record<string, any>; order?: string[] } | undefined;
  if (pluginIdx >= 0 && existingResources?.[pluginIdx]?.data) {
    try {
      const raw = JSON.parse(existingResources[pluginIdx]!.data);
      if (raw && typeof raw === 'object') {
        parsedPlugin = raw;
      }
    } catch {
      parsedPlugin = undefined;
    }
  }

  const snapDrawings =
    snapshot.drawings && typeof snapshot.drawings === 'object'
      ? (snapshot.drawings as Record<string, any>)
      : undefined;
  const snapKeys = Object.keys(snapDrawings ?? {});
  const pluginData =
    parsedPlugin?.data && typeof parsedPlugin.data === 'object' ? parsedPlugin.data : {};
  const pluginKeys = Object.keys(pluginData);

  if (snapKeys.length === 0 && pluginKeys.length === 0) {
    if (pluginIdx >= 0 && Array.isArray(existingResources)) {
      snapshot.resources = existingResources.filter((r) => r.name !== DOC_DRAWING_PLUGIN_RESOURCE);
    }
    return snapshot;
  }

  const mergedDrawings: Record<string, any> =
    snapKeys.length > 0
      ? { ...Tools.deepClone(pluginData), ...Tools.deepClone(snapDrawings!) }
      : Tools.deepClone(pluginData);

  const hfBlockIds = new Set<string>();
  for (const hdr of Object.values(snapshot.headers ?? {})) {
    for (const blk of hdr?.body?.customBlocks ?? []) {
      if (blk?.blockId) hfBlockIds.add(blk.blockId);
    }
  }
  for (const ftr of Object.values(snapshot.footers ?? {})) {
    for (const blk of ftr?.body?.customBlocks ?? []) {
      if (blk?.blockId) hfBlockIds.add(blk.blockId);
    }
  }

  const unitId =
    typeof snapshot.id === 'string' && snapshot.id.length > 0 ? snapshot.id : undefined;

  for (const [drawingId, drw] of Object.entries(mergedDrawings)) {
    if (!drw || typeof drw !== 'object') continue;
    drw.drawingId = drw.drawingId || drawingId;
    if (unitId) {
      drw.unitId = unitId;
      drw.subUnitId = unitId;
    }
    if (typeof drw.wrapText === 'string' && drw.wrapText in WRAP_TEXT_STRING_TO_CODE) {
      drw.wrapText = WRAP_TEXT_STRING_TO_CODE[drw.wrapText];
    }
    if (
      drw.docTransform &&
      typeof drw.docTransform === 'object' &&
      typeof drw.docTransform.wrapText === 'string' &&
      drw.docTransform.wrapText in WRAP_TEXT_STRING_TO_CODE
    ) {
      drw.docTransform.wrapText = WRAP_TEXT_STRING_TO_CODE[drw.docTransform.wrapText];
    }
    if (hfBlockIds.has(drawingId)) {
      drw.isMultiTransform = BooleanNumber.TRUE;
      drw.transforms =
        Array.isArray(drw.transforms) && drw.transforms.length > 0
          ? drw.transforms
          : drw.transform
            ? [Tools.deepClone(drw.transform)]
            : [];
    }
  }

  snapshot.drawings = mergedDrawings;

  const seedOrder =
    Array.isArray(snapshot.drawingsOrder) && snapshot.drawingsOrder.length > 0
      ? snapshot.drawingsOrder
      : Array.isArray(parsedPlugin?.order)
        ? parsedPlugin!.order!
        : [];
  const seenOrder = new Set<string>();
  const normalizedOrder: string[] = [];
  for (const id of seedOrder) {
    if (typeof id === 'string' && id in mergedDrawings && !seenOrder.has(id)) {
      seenOrder.add(id);
      normalizedOrder.push(id);
    }
  }
  for (const id of Object.keys(mergedDrawings)) {
    if (!seenOrder.has(id)) {
      seenOrder.add(id);
      normalizedOrder.push(id);
    }
  }
  snapshot.drawingsOrder = normalizedOrder;

  const serializedPluginEntry = {
    id: DOC_DRAWING_PLUGIN_RESOURCE,
    name: DOC_DRAWING_PLUGIN_RESOURCE,
    data: JSON.stringify({
      data: snapshot.drawings,
      order: snapshot.drawingsOrder,
    }),
  };
  const nextResources = [...(existingResources ?? [])];
  if (pluginIdx >= 0) {
    nextResources[pluginIdx] = serializedPluginEntry;
  } else {
    nextResources.push(serializedPluginEntry);
  }
  snapshot.resources = nextResources;

  return snapshot;
}

export function getLocalTodayIso(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function formatIsoDateByPattern(raw: string, format = 'YYYY-MM-DD'): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  const resolvedRaw = trimmed.toLowerCase() === 'today' ? getLocalTodayIso() : trimmed;

  // Year-only or Year-Month inputs (`2026` or `2026-05`)
  const ymOnly = resolvedRaw.match(/^(\d{4})(?:[-/年](\d{1,2})月?)?$/);
  if (ymOnly && !/^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})/.test(resolvedRaw)) {
    const yyyy = ymOnly[1];
    const mm = (ymOnly[2] ?? '01').padStart(2, '0');
    if (format === 'YYYY') return yyyy;
    if (format === 'YYYY年') return `${yyyy}年`;
    if (format === 'YYYY-MM') return `${yyyy}-${mm}`;
    if (format === 'YYYY/MM') return `${yyyy}/${mm}`;
    if (format === 'YYYY年MM月') return `${yyyy}年${mm}月`;
  }

  const match = resolvedRaw.match(
    /^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})日?(?:[T\s]+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/
  );
  if (!match) return resolvedRaw;
  const [, yyyy, mmRaw, ddRaw, hhRaw, minRaw, ssRaw] = match;
  const mm = mmRaw.padStart(2, '0');
  const dd = ddRaw.padStart(2, '0');
  const hh = (hhRaw ?? '00').padStart(2, '0');
  const mi = (minRaw ?? '00').padStart(2, '0');
  const ss = (ssRaw ?? '00').padStart(2, '0');

  if (format === 'YYYY') return yyyy;
  if (format === 'YYYY年') return `${yyyy}年`;
  if (format === 'YYYY-MM') return `${yyyy}-${mm}`;
  if (format === 'YYYY/MM') return `${yyyy}/${mm}`;
  if (format === 'YYYY年MM月') return `${yyyy}年${mm}月`;
  if (format === 'YYYY-MM-DD HH:mm:ss') return `${yyyy}-${mm}-${dd} ${hh}:${mi}:${ss}`;
  if (format === 'YYYY/MM/DD HH:mm:ss') return `${yyyy}/${mm}/${dd} ${hh}:${mi}:${ss}`;
  if (format === 'YYYY年MM月DD日 HH:mm:ss') return `${yyyy}年${mm}月${dd}日 ${hh}:${mi}:${ss}`;
  if (format === 'YYYY-MM-DD HH:mm') return `${yyyy}-${mm}-${dd} ${hh}:${mi}`;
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
  spec: Pick<IDocSdtControlSpec, 'visualChrome' | 'prefix' | 'postfix' | 'preText' | 'postText'>
): string {
  const { prefix, postfix } = resolveEffectiveSdtAffixes(spec);
  let text = rawText;
  if (prefix && text.startsWith(prefix)) {
    text = text.slice(prefix.length);
  }
  if (postfix && text.endsWith(postfix) && text.length >= postfix.length) {
    text = text.slice(0, text.length - postfix.length);
  }
  if (spec.preText && text.startsWith(spec.preText)) {
    text = text.slice(spec.preText.length);
  }
  if (spec.postText && text.endsWith(spec.postText) && text.length >= spec.postText.length) {
    text = text.slice(0, text.length - spec.postText.length);
  }
  return text;
}

const SDT_CHROME_TEXT_COLORS = new Set(['#7d8698', '#9ca3af', '#4e5565', '#2c53f1', '#1b1c1f']);
const SDT_CHROME_BG_COLORS = new Set(['#f3f5ff', '#eeeff1']);

function sanitizeLoopCellRunStyle(
  ts: ITextStyle | undefined,
  anchorTypo?: Partial<ITextStyle>
): ITextStyle | undefined {
  if (!ts && !anchorTypo) return undefined;
  const out: ITextStyle = {
    ...(ts ? Tools.deepClone(ts) : {}),
    ...(anchorTypo ? Tools.deepClone(anchorTypo) : {}),
  };
  const bgRgb = out.bg?.rgb?.trim().toLowerCase();
  if (bgRgb && SDT_CHROME_BG_COLORS.has(bgRgb)) {
    delete out.bg;
  }
  const clRgb = out.cl?.rgb?.trim().toLowerCase();
  if (clRgb && !anchorTypo?.cl?.rgb && SDT_CHROME_TEXT_COLORS.has(clRgb) && clRgb !== '#1b1c1f') {
    delete out.cl;
  }
  if (out.bl === 0 && anchorTypo?.bl === undefined && (!ts || ts.bl === 0)) {
    delete out.bl;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

/**
 * Strips editor-only SDT placeholder background/text chrome (`#f3f5ff`, `#eeeff1`, `#7d8698`, `#9ca3af`)
 * on filled SDTs unless `visualChrome === 'highlight'` was explicitly configured.
 */
export function stripDocEditorChromeForView(snapshot: IDocumentData): IDocumentData {
  const cloned = Tools.deepClone(snapshot);
  const cleanBody = (body: IDocumentBody | undefined) => {
    if (!body?.customRanges?.length || !body.textRuns?.length) return;
    for (const r of body.customRanges) {
      if (r.rangeType !== CustomRangeType.SDT) continue;
      const resolved = parseSdtRangeToResolved(body, r);
      if (!resolved || resolved.showingPlaceholder || resolved.matchedHighlight || resolved.invalidHighlight) {
        continue;
      }
      if (resolved.visualChrome === 'highlight') continue;
      for (const tr of body.textRuns) {
        if (tr.ed <= r.startIndex || tr.st > r.endIndex || !tr.ts) continue;
        const bgRgb = tr.ts.bg?.rgb?.trim().toLowerCase();
        if (bgRgb && SDT_CHROME_BG_COLORS.has(bgRgb)) {
          delete tr.ts.bg;
        }
        const clRgb = tr.ts.cl?.rgb?.trim().toLowerCase();
        if (clRgb === '#7d8698' || clRgb === '#9ca3af') {
          tr.ts.cl = { rgb: '#1b1c1f' };
        }
      }
    }
  };
  cleanBody(cloned.body);
  for (const h of Object.values(cloned.headers ?? {})) cleanBody(h?.body);
  for (const f of Object.values(cloned.footers ?? {})) cleanBody(f?.body);
  return cloned;
}

export function extractAnchorTypography(ts: ITextStyle | undefined): Partial<ITextStyle> | undefined {
  if (!ts) return undefined;
  const out: Partial<ITextStyle> = {};
  let has = false;
  if (ts.ff !== undefined) {
    out.ff = ts.ff;
    has = true;
  }
  if (ts.eastAsiaFontFamily !== undefined) {
    out.eastAsiaFontFamily = ts.eastAsiaFontFamily;
    has = true;
  }
  if (ts.fontHint !== undefined) {
    out.fontHint = ts.fontHint;
    has = true;
  }
  if ((ts as Record<string, unknown>).yudaoRFonts !== undefined) {
    (out as Record<string, unknown>).yudaoRFonts = Tools.deepClone(
      (ts as Record<string, unknown>).yudaoRFonts
    );
    has = true;
  }
  if (ts.fs !== undefined) {
    out.fs = ts.fs;
    has = true;
  }
  if (ts.bl !== undefined) {
    out.bl = ts.bl;
    has = true;
  }
  if (ts.it !== undefined) {
    out.it = ts.it;
    has = true;
  }
  if (ts.ul !== undefined) {
    out.ul = Tools.deepClone(ts.ul);
    has = true;
  }
  if (ts.st !== undefined) {
    out.st = Tools.deepClone(ts.st);
    has = true;
  }
  if (ts.va !== undefined) {
    out.va = ts.va;
    has = true;
  }
  if ((ts as Record<string, unknown>).ls !== undefined) {
    (out as Record<string, unknown>).ls = (ts as Record<string, unknown>).ls;
    has = true;
  }
  const rgb = ts.cl?.rgb?.trim();
  if (rgb && !SDT_CHROME_TEXT_COLORS.has(rgb.toLowerCase())) {
    out.cl = { rgb };
    has = true;
  }
  const bgRgb = ts.bg?.rgb?.trim();
  if (bgRgb && !SDT_CHROME_BG_COLORS.has(bgRgb.toLowerCase())) {
    out.bg = { rgb: bgRgb };
    has = true;
  }
  return has ? out : undefined;
}

export function resolveBodyOffsetTypography(
  body: IDocumentBody | undefined,
  offset: number
): Partial<ITextStyle> | undefined {
  if (!body?.textRuns?.length) return undefined;
  const direct =
    body.textRuns.find((r) => r.st <= offset && r.ed > offset) ??
    body.textRuns.find((r) => offset > 0 && r.st <= offset - 1 && r.ed >= offset);
  return extractAnchorTypography(direct?.ts);
}

export function resolveRangeAnchorTypography(
  body: IDocumentBody | undefined,
  range: ICustomRange | undefined
): Partial<ITextStyle> | undefined {
  if (!range) return undefined;
  const propAnchor = (range.properties as Record<string, unknown> | undefined)?.anchorTextStyle as
    | ITextStyle
    | undefined;
  const fromProps = extractAnchorTypography(propAnchor);
  const liveRun = body?.textRuns?.find(
    (r) => r.ed > range.startIndex && r.st <= range.endIndex
  );
  const fromLive = extractAnchorTypography(liveRun?.ts);
  if (!fromProps && !fromLive) return undefined;
  return {
    ...(fromProps ?? {}),
    ...(fromLive ?? {}),
  };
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
  visualChrome?: DocSdtVisualChrome,
  anchorTypography?: Partial<ITextStyle>,
  options?: {
    underlineBlank?: boolean;
    minWidthPt?: number;
    invalidHighlight?: boolean;
  }
): ITextStyle {
  void hasBinding;
  const baseTypo = anchorTypography ? Tools.deepClone(anchorTypography) : {};

  if (options?.invalidHighlight) {
    return {
      ...baseTypo,
      bg: { rgb: '#fee2e2' },
      cl: { rgb: '#dc2626' },
      ...(visualChrome === 'underline' ? { ul: baseTypo.ul ?? { s: 1 } } : {}),
    };
  }

  if (!showingPlaceholder && matchedHighlight) {
    const isWarn = matchedHighlight.level === 'warning';
    return {
      ...baseTypo,
      bg: { rgb: matchedHighlight.backgroundColor || (isWarn ? '#fef3c7' : '#fee2e2') },
      cl: { rgb: matchedHighlight.textColor || (isWarn ? '#b45309' : '#b91c1c') },
      bl: 1,
    };
  }

  const isReadOnly = lock === 'contentLocked' || lock === 'sdtContentLocked';
  const defaultClRgb = showingPlaceholder
    ? '#7d8698'
    : isReadOnly
      ? '#4e5565'
      : kind === 'checkbox' || kind === 'radio' || kind === 'dropDownList' || kind === 'cascader'
        ? '#2c53f1'
        : '#1b1c1f';
  const clRgb = !showingPlaceholder && baseTypo.cl?.rgb ? baseTypo.cl.rgb : defaultClRgb;
  const bl = baseTypo.bl !== undefined ? baseTypo.bl : 0;
  const forceBlankUnderline =
    showingPlaceholder &&
    Boolean(options?.underlineBlank || (typeof options?.minWidthPt === 'number' && options.minWidthPt > 0));

  if (visualChrome === 'underline' || forceBlankUnderline) {
    return {
      ...baseTypo,
      cl: { rgb: clRgb },
      ul: baseTypo.ul?.s ? baseTypo.ul : { s: 1 },
      bl,
    };
  }

  if (visualChrome === 'brackets' || visualChrome === 'clean') {
    return {
      ...baseTypo,
      cl: { rgb: clRgb },
      bl,
    };
  }

  const rawBaseBg = baseTypo.bg?.rgb?.trim();
  const hasAuthorBg = Boolean(rawBaseBg && !SDT_CHROME_BG_COLORS.has(rawBaseBg.toLowerCase()));
  const bgRgb =
    !showingPlaceholder && hasAuthorBg ? rawBaseBg! : isReadOnly ? '#eeeff1' : '#f3f5ff';

  return {
    ...baseTypo,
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

export function normalizeSdtListItems(
  spec: Pick<IDocSdtControlSpec, 'listItems' | 'options'>
): NonNullable<IDocSdtControlSpec['listItems']> | undefined {
  if (spec.options && spec.options.length > 0) {
    return spec.options.map((opt) => ({
      displayText: opt.label || opt.value,
      value: opt.value ?? opt.label,
    }));
  }
  if (spec.listItems && spec.listItems.length > 0) {
    return spec.listItems;
  }
  return undefined;
}

export function formatSdtDisplayText(
  spec: Pick<
    IDocSdtControlSpec,
    | 'kind'
    | 'alias'
    | 'placeholder'
    | 'dateFormat'
    | 'listItems'
    | 'options'
    | 'checkboxMarkType'
    | 'layoutDirection'
    | 'cascaderOptions'
    | 'cascaderSeparator'
    | 'visualChrome'
    | 'prefix'
    | 'postfix'
    | 'preText'
    | 'postText'
    | 'minWidthPt'
    | 'underlineBlank'
  >,
  rawValue?: string | boolean
): { text: string; showingPlaceholder: boolean; normalizedValue: string | boolean } {
  const alias = spec.alias || '未命名控件';
  const { prefix: effPrefix, postfix: effPostfix } = resolveEffectiveSdtAffixes(spec);
  const preText = spec.preText ?? '';
  const postText = spec.postText ?? '';
  const wrapNonEmpty = (coreText: string): string =>
    `${effPrefix}${preText}${coreText}${postText}${effPostfix}`;

  const resolvedListItems = normalizeSdtListItems(spec);
  const checkedGlyph = spec.checkboxMarkType === 'cross' ? '\u2612' : '\u2611';
  const uncheckedGlyph = '\u2610';

  if (spec.kind === 'checkbox') {
    // Multi-option checkbox group when `options` or `listItems` are provided
    if (resolvedListItems && resolvedListItems.length > 0) {
      const selectedTokens =
        typeof rawValue === 'string'
          ? rawValue
              .split(/[,，;；|]/)
              .map((s) => s.trim())
              .filter(Boolean)
          : rawValue === true
            ? [resolvedListItems[0].value]
            : [];
      const matchedVals: string[] = [];
      const rendered = resolvedListItems.map((it) => {
        const isChecked = selectedTokens.some(
          (tok) => tok === it.value || tok === it.displayText
        );
        if (isChecked) matchedVals.push(it.value);
        return `${isChecked ? checkedGlyph : uncheckedGlyph} ${it.displayText || it.value}`;
      });
      const joined = rendered.join('  ');
      const hasAny = matchedVals.length > 0;
      return {
        text: hasAny ? wrapNonEmpty(joined) : `${effPrefix}${joined}${effPostfix}`,
        showingPlaceholder: false,
        normalizedValue: matchedVals.join(','),
      };
    }

    const checked =
      rawValue === true || rawValue === 'true' || rawValue === '1' || rawValue === 'checked';
    return {
      text: `${checked ? checkedGlyph : uncheckedGlyph} ${alias}`,
      showingPlaceholder: false,
      normalizedValue: checked,
    };
  }

  const defaultRadioItems =
    resolvedListItems && resolvedListItems.length > 0
      ? resolvedListItems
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
      .map((it) => `${matched && matched.value === it.value ? '\u25c9' : '\u25cb'} ${it.displayText || it.value}`)
      .join('  ');
    return {
      text: matched ? wrapNonEmpty(text) : text,
      showingPlaceholder: !matched,
      normalizedValue: matched ? matched.value : '',
    };
  }

  const rawTrimmed = rawValue == null || typeof rawValue === 'boolean' ? '' : String(rawValue).trim();
  const strVal = rawTrimmed ? stripSdtAffixes(rawTrimmed, spec).trim() : '';

  const formatEmptyPlaceholder = (fallbackText: string): string => {
    const minW = typeof spec.minWidthPt === 'number' && spec.minWidthPt > 0 ? spec.minWidthPt : 0;
    const minPadChars = minW > 0 ? Math.max(4, Math.ceil(minW / 5.5)) : spec.underlineBlank ? 10 : 0;
    if (spec.underlineBlank && !spec.placeholder) {
      return '\u00A0'.repeat(Math.max(4, minPadChars));
    }
    let placeholder = spec.placeholder || fallbackText;
    if (
      spec.visualChrome === 'brackets' &&
      spec.placeholder &&
      effPrefix &&
      !placeholder.startsWith(effPrefix)
    ) {
      placeholder = `${effPrefix}${placeholder}${effPostfix}`;
    }
    if (minPadChars > 0 && Array.from(placeholder).length < minPadChars) {
      const diff = minPadChars - Array.from(placeholder).length;
      const leftPad = Math.floor(diff / 2);
      const rightPad = diff - leftPad;
      placeholder = `${'\u00A0'.repeat(leftPad)}${placeholder}${'\u00A0'.repeat(rightPad)}`;
    }
    return placeholder;
  };

  if (spec.kind === 'picture' || spec.kind === 'signature') {
    if (!strVal) {
      const fb = spec.kind === 'signature' ? `[请签名:${alias}]` : `[图片:${alias}]`;
      return {
        text: formatEmptyPlaceholder(fb),
        showingPlaceholder: true,
        normalizedValue: '',
      };
    }
    return {
      text: DataStreamTreeTokenType.CUSTOM_BLOCK,
      showingPlaceholder: false,
      normalizedValue: strVal,
    };
  }

  if (spec.kind === 'group') {
    if (!strVal) {
      return {
        text: spec.placeholder || `[分组:${alias}]`,
        showingPlaceholder: true,
        normalizedValue: '',
      };
    }
    return {
      text: strVal,
      showingPlaceholder: false,
      normalizedValue: strVal,
    };
  }

  if (spec.kind === 'cascader') {
    const sep = spec.cascaderSeparator ?? ' / ';
    if (!strVal) {
      return {
        text: formatEmptyPlaceholder(`\u25be 请选择${alias}`),
        showingPlaceholder: true,
        normalizedValue: '',
      };
    }
    const resolvedPath = resolveCascaderPath(spec.cascaderOptions, strVal, sep);
    return {
      text: wrapNonEmpty(resolvedPath.displayText),
      showingPlaceholder: false,
      normalizedValue: resolvedPath.valueText,
    };
  }

  if (spec.kind === 'multiSelect') {
    if (!strVal) {
      return {
        text: formatEmptyPlaceholder(`\u25be 请多选${alias}`),
        showingPlaceholder: true,
        normalizedValue: '',
      };
    }
    const tokens = strVal
      .split(/[,，;；|]/)
      .map((s) => s.trim())
      .filter(Boolean);
    const items = resolvedListItems ?? [];
    const labels: string[] = [];
    const normValues: string[] = [];
    for (const tok of tokens) {
      const hit = items.find((it) => it.value === tok || it.displayText === tok);
      labels.push(hit?.displayText || tok);
      normValues.push(hit?.value ?? tok);
    }
    return {
      text: wrapNonEmpty(`${checkedGlyph} ${labels.join('、')}`),
      showingPlaceholder: false,
      normalizedValue: normValues.join(','),
    };
  }

  if (!strVal) {
    const fallbackPlaceholder =
      spec.kind === 'dropDownList' || spec.kind === 'comboBox'
        ? `\u25be 请选择${alias}`
        : spec.kind === 'date'
          ? `请选择${alias}`
          : spec.kind === 'dateRange'
            ? `请选择${alias}区间`
            : spec.kind === 'number'
              ? `请输入${alias}`
              : spec.visualChrome === 'underline'
                ? `  请填写${alias}  `
                : spec.visualChrome === 'brackets'
                  ? `${effPrefix}请输入${alias}${effPostfix}`
                  : `【请输入${alias}】`;
    return {
      text: formatEmptyPlaceholder(fallbackPlaceholder),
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
        text: wrapNonEmpty(`${fmtStart} 至 ${fmtEnd}`),
        showingPlaceholder: false,
        normalizedValue: `${pair.startIso} 至 ${pair.endIso}`,
      };
    }
    return {
      text: wrapNonEmpty(strVal),
      showingPlaceholder: false,
      normalizedValue: strVal,
    };
  }

  if (spec.kind === 'date') {
    const fmt = spec.dateFormat || 'YYYY-MM-DD';
    const formatted = formatIsoDateByPattern(strVal, fmt);
    const normDate =
      fmt.includes('HH') || fmt === 'YYYY-MM' || fmt === 'YYYY' || fmt === 'YYYY年MM月' || fmt === 'YYYY年'
        ? formatted
        : strVal.toLowerCase() === 'today'
          ? getLocalTodayIso()
          : strVal.slice(0, 10);
    return {
      text: wrapNonEmpty(formatted),
      showingPlaceholder: false,
      normalizedValue: normDate,
    };
  }

  if (spec.kind === 'dropDownList' || spec.kind === 'comboBox') {
    const matched = (resolvedListItems ?? []).find(
      (item) => item.value === strVal || item.displayText === strVal
    );
    return {
      text: wrapNonEmpty(matched?.displayText || strVal),
      showingPlaceholder: false,
      normalizedValue: matched?.value ?? strVal,
    };
  }

  return {
    text: wrapNonEmpty(strVal),
    showingPlaceholder: false,
    normalizedValue: strVal,
  };
}

export function buildSdtPropertiesFromSpec(
  spec: Partial<IDocSdtControlSpec> & { anchorTextStyle?: Partial<ITextStyle>; drawingBlockId?: string },
  showingPlaceholder: boolean,
  normalizedValue: string | boolean
): ISdtRangeProperties & Record<string, unknown> {
  const kind: DocSdtControlKind = spec.kind ?? 'text';
  const alias = spec.alias ?? '文本控件';
  const tag = spec.tag ?? `field_${generateRandomId(4)}`;
  const lock: DocSdtLockPolicy = spec.lock ?? (kind === 'group' ? 'contentLocked' : 'sdtLocked');
  const bindingPath = spec.bindingPath?.trim() || undefined;
  const resolvedListItems = normalizeSdtListItems(spec);

  const props: ISdtRangeProperties & Record<string, unknown> = {
    kind: (
      [
        'radio',
        'multiSelect',
        'cascader',
        'number',
        'dateRange',
        'signature',
      ].includes(kind)
        ? kind === 'cascader'
          ? 'dropDownList'
          : kind === 'signature'
            ? 'picture'
            : 'text'
        : kind
    ) as ISdtRangeProperties['kind'],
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
    ...(spec.preText !== undefined ? { preText: spec.preText } : {}),
    ...(spec.postText !== undefined ? { postText: spec.postText } : {}),
    ...(typeof spec.minWidthPt === 'number' ? { minWidthPt: spec.minWidthPt } : {}),
    ...(spec.underlineBlank !== undefined ? { underlineBlank: spec.underlineBlank } : {}),
    ...(spec.pasteDisabled !== undefined ? { pasteDisabled: spec.pasteDisabled } : {}),
    ...(spec.hint !== undefined ? { hint: spec.hint } : {}),
    ...(spec.calculatorEnabled !== undefined ? { calculatorEnabled: spec.calculatorEnabled } : {}),
    ...(spec.checkboxMarkType ? { checkboxMarkType: spec.checkboxMarkType } : {}),
    ...(spec.layoutDirection ? { layoutDirection: spec.layoutDirection } : {}),
    ...(spec.options?.length ? { options: Tools.deepClone(spec.options) } : {}),
    ...(typeof spec.minLength === 'number' ? { minLength: spec.minLength } : {}),
    ...(typeof spec.maxLength === 'number' ? { maxLength: spec.maxLength } : {}),
    ...(spec.integer !== undefined ? { integer: spec.integer } : {}),
    ...(typeof spec.precision === 'number' ? { precision: spec.precision } : {}),
    ...(spec.minDate ? { minDate: spec.minDate } : {}),
    ...(spec.maxDate ? { maxDate: spec.maxDate } : {}),
    ...(typeof spec.minChecked === 'number' ? { minChecked: spec.minChecked } : {}),
    ...(typeof spec.maxChecked === 'number' ? { maxChecked: spec.maxChecked } : {}),
    ...(typeof spec.widthPt === 'number' ? { widthPt: spec.widthPt } : {}),
    ...(typeof spec.heightPt === 'number' ? { heightPt: spec.heightPt } : {}),
    ...(spec.invalidHighlight !== undefined ? { invalidHighlight: spec.invalidHighlight } : {}),
    ...(spec.anchorTextStyle ? { anchorTextStyle: Tools.deepClone(spec.anchorTextStyle) } : {}),
    ...(spec.drawingBlockId ? { drawingBlockId: spec.drawingBlockId } : {}),
    ...(spec.validatorPreset ? { validatorPreset: spec.validatorPreset } : {}),
    ...(spec.validatorPattern ? { validatorPattern: spec.validatorPattern } : {}),
    ...(spec.validatorMessage ? { validatorMessage: spec.validatorMessage } : {}),
    ...(spec.editableRoles?.length ? { editableRoles: [...spec.editableRoles] } : {}),
    ...(spec.templateText !== undefined ? { templateText: spec.templateText } : {}),
    ...(spec.repeatingSection || spec.doNotAllowInsertDelete !== undefined
      ? {
          repeatingSection: {
            ...(spec.repeatingSection ?? {}),
            ...(spec.doNotAllowInsertDelete !== undefined
              ? { doNotAllowInsertDelete: spec.doNotAllowInsertDelete }
              : {}),
          },
        }
      : {}),
    ...(spec.doNotAllowInsertDelete !== undefined
      ? { doNotAllowInsertDelete: spec.doNotAllowInsertDelete }
      : {}),
    ...(spec.docPart ? { docPart: Tools.deepClone(spec.docPart) } : {}),
  };

  if (bindingPath) {
    props.dataBinding = {
      storeItemID: YUDAO_SDT_STORE_ID,
      xpath: bindingPath,
    };
  }

  if (kind === 'checkbox') {
    if (resolvedListItems && resolvedListItems.length > 0) {
      props.listItems = Tools.deepClone(resolvedListItems);
      props.checkbox = {
        checked: typeof normalizedValue === 'string' ? normalizedValue.length > 0 : Boolean(normalizedValue),
      };
    } else {
      props.checkbox = {
        checked: Boolean(normalizedValue),
      };
    }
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
      resolvedListItems && resolvedListItems.length > 0
        ? resolvedListItems
        : [
            { displayText: '选项一', value: 'opt_1' },
            { displayText: '选项二', value: 'opt_2' },
          ];
  }

  return props;
}

export function parseSdtRangeToResolved(
  body: IDocumentBody,
  range: ICustomRange,
  segmentId?: string
): IDocResolvedSdtControl | null {
  if (range.rangeType !== CustomRangeType.SDT) return null;
  const props = (range.properties ?? {}) as Partial<ISdtRangeProperties> & Record<string, unknown>;
  const kind = ((props.yudaoKind ?? props.kind) as DocSdtControlKind) || 'text';
  const alias = String(props.alias || props.tag || '控件');
  const tag = String(props.tag || range.rangeId);
  const lock = (props.lock as DocSdtLockPolicy) || (kind === 'group' ? 'contentLocked' : 'unlocked');
  const bindingPath =
    (typeof props.bindingPath === 'string' && props.bindingPath) ||
    props.dataBinding?.xpath ||
    undefined;
  const showingPlaceholder = Boolean(props.showingPlaceholder);
  const visualChrome = props.visualChrome as DocSdtVisualChrome | undefined;
  const prefix = typeof props.prefix === 'string' ? props.prefix : undefined;
  const postfix = typeof props.postfix === 'string' ? props.postfix : undefined;
  const preText = typeof props.preText === 'string' ? props.preText : undefined;
  const postText = typeof props.postText === 'string' ? props.postText : undefined;
  const validatorPreset = props.validatorPreset as DocSdtValidatorPreset | undefined;
  const validatorPattern = typeof props.validatorPattern === 'string' ? props.validatorPattern : undefined;
  const validatorMessage = typeof props.validatorMessage === 'string' ? props.validatorMessage : undefined;
  const editableRoles = Array.isArray(props.editableRoles)
    ? (props.editableRoles as string[]).filter((r) => typeof r === 'string' && r.trim().length > 0)
    : undefined;
  const options = Array.isArray(props.options)
    ? Tools.deepClone(props.options as IDocSdtOptionItem[])
    : undefined;
  const resolvedListItems = normalizeSdtListItems({ listItems: props.listItems, options });

  const displayText = body.dataStream
    .slice(range.startIndex, range.endIndex + 1)
    .replace(/[\r\n\u0000-\u001F]/g, '');
  const coreDisplayText = stripSdtAffixes(displayText, {
    visualChrome,
    prefix,
    postfix,
    preText,
    postText,
  });

  let value: string | boolean = '';
  if (kind === 'checkbox') {
    if (resolvedListItems && resolvedListItems.length > 0) {
      if (typeof props.sdtValue === 'string') {
        value = props.sdtValue;
      } else {
        const vals: string[] = [];
        for (const it of resolvedListItems) {
          const lbl = it.displayText || it.value;
          if (displayText.includes(`\u2611 ${lbl}`) || displayText.includes(`\u2612 ${lbl}`)) {
            vals.push(it.value);
          }
        }
        value = vals.join(',');
      }
    } else {
      value = Boolean(
        props.checkbox?.checked ||
          displayText.startsWith('\u2611') ||
          displayText.startsWith('\u2612')
      );
    }
  } else if (showingPlaceholder) {
    value = '';
  } else if (kind === 'picture' || kind === 'signature') {
    value = typeof props.sdtValue === 'string' ? props.sdtValue : coreDisplayText;
  } else if (kind === 'group') {
    value = coreDisplayText;
  } else if (kind === 'radio') {
    if (typeof props.sdtValue === 'string' && props.sdtValue) {
      value = props.sdtValue;
    } else {
      const m = displayText.match(/\u25c9\s*([^\s\u25cb\u25c9]+)/);
      const hit = m
        ? (resolvedListItems ?? []).find((it) => it.displayText === m[1] || it.value === m[1])
        : undefined;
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
      const stripped = coreDisplayText.replace(/^[\u2611\u2612]\s*/, '');
      const parts = stripped.split(/[、,，]/).map((s) => s.trim()).filter(Boolean);
      value = parts
        .map((lbl) => (resolvedListItems ?? []).find((it) => it.displayText === lbl)?.value ?? lbl)
        .join(',');
    }
  } else if (kind === 'dateRange') {
    value =
      (typeof props.sdtValue === 'string' && props.sdtValue) ||
      props.date?.fullDate ||
      coreDisplayText;
  } else if (kind === 'date') {
    value =
      (typeof props.sdtValue === 'string' && props.sdtValue) ||
      props.date?.fullDate ||
      coreDisplayText;
  } else if (kind === 'dropDownList' || kind === 'comboBox') {
    const matched = (resolvedListItems ?? []).find((it) => it.displayText === coreDisplayText);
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
    checked:
      kind === 'checkbox'
        ? typeof value === 'boolean'
          ? value
          : Boolean(String(value).trim())
        : undefined,
    dateFormat: props.date?.format || 'YYYY-MM-DD',
    listItems: resolvedListItems,
    ...(options ? { options } : {}),
    ...(props.checkboxMarkType ? { checkboxMarkType: props.checkboxMarkType as 'check' | 'cross' } : {}),
    ...(props.layoutDirection ? { layoutDirection: props.layoutDirection as 'row' | 'column' } : {}),
    highlightRules,
    visibleIf: typeof props.visibleIf === 'string' ? props.visibleIf : undefined,
    computedExpr: typeof props.computedExpr === 'string' ? props.computedExpr : undefined,
    min: typeof props.min === 'number' ? props.min : undefined,
    max: typeof props.max === 'number' ? props.max : undefined,
    zoneLock: props.zoneLock as IDocSdtControlSpec['zoneLock'],
    visualChrome,
    prefix,
    postfix,
    ...(preText !== undefined ? { preText } : {}),
    ...(postText !== undefined ? { postText } : {}),
    ...(typeof props.minWidthPt === 'number' ? { minWidthPt: props.minWidthPt } : {}),
    ...(typeof props.underlineBlank === 'boolean' ? { underlineBlank: props.underlineBlank } : {}),
    ...(typeof props.pasteDisabled === 'boolean' ? { pasteDisabled: props.pasteDisabled } : {}),
    ...(typeof props.hint === 'string' ? { hint: props.hint } : {}),
    ...(typeof props.calculatorEnabled === 'boolean' ? { calculatorEnabled: props.calculatorEnabled } : {}),
    ...(typeof props.minLength === 'number' ? { minLength: props.minLength } : {}),
    ...(typeof props.maxLength === 'number' ? { maxLength: props.maxLength } : {}),
    ...(typeof props.integer === 'boolean' ? { integer: props.integer } : {}),
    ...(typeof props.precision === 'number' ? { precision: props.precision } : {}),
    ...(typeof props.minDate === 'string' ? { minDate: props.minDate } : {}),
    ...(typeof props.maxDate === 'string' ? { maxDate: props.maxDate } : {}),
    ...(typeof props.minChecked === 'number' ? { minChecked: props.minChecked } : {}),
    ...(typeof props.maxChecked === 'number' ? { maxChecked: props.maxChecked } : {}),
    ...(typeof props.widthPt === 'number' ? { widthPt: props.widthPt } : {}),
    ...(typeof props.heightPt === 'number' ? { heightPt: props.heightPt } : {}),
    ...(typeof props.invalidHighlight === 'boolean' ? { invalidHighlight: props.invalidHighlight } : {}),
    validatorPreset,
    validatorPattern,
    validatorMessage,
    editableRoles,
    templateText: typeof props.templateText === 'string' ? props.templateText : undefined,
    ...(props.repeatingSection
      ? { repeatingSection: Tools.deepClone(props.repeatingSection) }
      : {}),
    ...(typeof (props.doNotAllowInsertDelete ?? props.repeatingSection?.doNotAllowInsertDelete) === 'boolean'
      ? {
          doNotAllowInsertDelete: Boolean(
            props.doNotAllowInsertDelete ?? props.repeatingSection?.doNotAllowInsertDelete
          ),
        }
      : {}),
    ...(props.docPart ? { docPart: Tools.deepClone(props.docPart) } : {}),
    startIndex: range.startIndex,
    endIndex: range.endIndex,
    displayText,
    value,
    showingPlaceholder,
    matchedHighlight,
    ...(segmentId ? { segmentId } : {}),
  };
}

export function isSdtContentLocked(
  sdtOrProps:
    | ICustomRange
    | ISdtRangeProperties
    | IDocResolvedSdtControl
    | { lock?: string; properties?: { lock?: string } }
    | null
    | undefined
): boolean {
  if (!sdtOrProps || typeof sdtOrProps !== 'object') return false;
  const rawLock =
    'properties' in sdtOrProps && sdtOrProps.properties
      ? sdtOrProps.properties.lock
      : 'lock' in sdtOrProps
        ? sdtOrProps.lock
        : undefined;
  return rawLock === 'contentLocked' || rawLock === 'sdtContentLocked';
}

export function isSdtWrapperLocked(
  sdtOrProps:
    | ICustomRange
    | ISdtRangeProperties
    | IDocResolvedSdtControl
    | { lock?: string; properties?: { lock?: string } }
    | null
    | undefined
): boolean {
  if (!sdtOrProps || typeof sdtOrProps !== 'object') return false;
  const rawLock =
    'properties' in sdtOrProps && sdtOrProps.properties
      ? sdtOrProps.properties.lock
      : 'lock' in sdtOrProps
        ? sdtOrProps.lock
        : undefined;
  return rawLock === 'sdtLocked' || rawLock === 'sdtContentLocked';
}

export function findSdtAtOffset(
  snapshotOrBody: Partial<IDocumentData> | IDocumentBody | null | undefined,
  offset: number,
  segmentId?: string
): ISdtCustomRange | null {
  if (!snapshotOrBody || typeof offset !== 'number' || offset < 0) return null;
  let body: IDocumentBody | undefined;
  if ('dataStream' in snapshotOrBody && typeof snapshotOrBody.dataStream === 'string') {
    body = snapshotOrBody as IDocumentBody;
  } else {
    const snap = snapshotOrBody as Partial<IDocumentData>;
    body = resolveSegmentBodyInSnapshot(snap as IDocumentData, segmentId) ?? snap.body;
  }
  if (!body?.customRanges?.length) return null;

  const hits = body.customRanges
    .filter(
      (r): r is ISdtCustomRange =>
        r.rangeType === CustomRangeType.SDT && offset >= r.startIndex && offset <= r.endIndex
    )
    .sort((a, b) => a.endIndex - a.startIndex - (b.endIndex - b.startIndex));

  return hits[0] ? Tools.deepClone(hits[0]) : null;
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

/**
 * Checks whether an interactive edit span `[startOffset, endOffset]` is blocked by a `'group'` SDT:
 * `'group'` SDT locks outer text while allowing edits strictly inside nested unlocked child SDTs.
 */
export function isOffsetLockedByGroupSdt(
  snapshot: Partial<IDocumentData> | null | undefined,
  startOffset: number,
  endOffset = startOffset
): boolean {
  const controls = listDocSdtControls(snapshot, { includeSegments: false });
  const lo = Math.min(startOffset, endOffset);
  const hi = Math.max(startOffset, endOffset);
  const groups = controls.filter(
    (c) => c.kind === 'group' && lo <= c.endIndex && hi >= c.startIndex
  );
  if (groups.length === 0) return false;

  for (const grp of groups) {
    const insideUnlockedChild = controls.some(
      (child) =>
        child.id !== grp.id &&
        child.kind !== 'group' &&
        child.startIndex >= grp.startIndex &&
        child.endIndex <= grp.endIndex &&
        child.lock !== 'contentLocked' &&
        child.lock !== 'sdtContentLocked' &&
        lo >= child.startIndex &&
        hi <= child.endIndex + 1
    );
    if (!insideUnlockedChild) {
      return true;
    }
  }
  return false;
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

export function resolveSegmentBodyInSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined,
  segmentId?: string
): IDocumentBody | undefined {
  if (!snapshot) return undefined;
  if (!segmentId) return snapshot.body;
  return snapshot.headers?.[segmentId]?.body ?? snapshot.footers?.[segmentId]?.body;
}

export function writeSegmentBodyInSnapshot(
  snapshot: IDocumentData,
  body: IDocumentBody,
  segmentId?: string
): void {
  if (!segmentId) {
    snapshot.body = body;
    return;
  }
  if (snapshot.headers?.[segmentId]) {
    snapshot.headers[segmentId] = { ...snapshot.headers[segmentId], body };
    return;
  }
  if (snapshot.footers?.[segmentId]) {
    snapshot.footers[segmentId] = { ...snapshot.footers[segmentId], body };
  }
}

export function listDocSdtControls(
  snapshot: Partial<IDocumentData> | null | undefined,
  segmentIdOrOptions?: string | { includeSegments?: boolean; segmentId?: string }
): IDocResolvedSdtControl[] {
  if (!snapshot) return [];

  const collectFromBody = (
    targetBody: IDocumentBody | undefined,
    segId?: string
  ): IDocResolvedSdtControl[] => {
    if (!targetBody?.customRanges?.length) return [];
    const items: IDocResolvedSdtControl[] = [];
    for (const range of targetBody.customRanges) {
      const parsed = parseSdtRangeToResolved(targetBody, range, segId);
      if (parsed) items.push(parsed);
    }
    return items.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  };

  const targetSegmentId =
    typeof segmentIdOrOptions === 'string'
      ? segmentIdOrOptions
      : segmentIdOrOptions?.segmentId;
  if (targetSegmentId) {
    return collectFromBody(resolveSegmentBodyInSnapshot(snapshot, targetSegmentId), targetSegmentId);
  }

  const out: IDocResolvedSdtControl[] = collectFromBody(snapshot.body, undefined);
  const includeSegments =
    typeof segmentIdOrOptions === 'object' && segmentIdOrOptions !== null
      ? segmentIdOrOptions.includeSegments !== false
      : true;
  if (includeSegments) {
    for (const [hdrId, hdr] of Object.entries(snapshot.headers ?? {})) {
      out.push(...collectFromBody(hdr?.body, hdrId));
    }
    for (const [ftrId, ftr] of Object.entries(snapshot.footers ?? {})) {
      out.push(...collectFromBody(ftr?.body, ftrId));
    }
  }
  return out;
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
    const isMultiCheckbox = Boolean(ctrl.kind === 'checkbox' && ctrl.listItems && ctrl.listItems.length > 0);
    const isEmpty =
      ctrl.kind === 'checkbox'
        ? isMultiCheckbox
          ? String(ctrl.value).trim() === ''
          : ctrl.value !== true
        : ctrl.showingPlaceholder || String(ctrl.value).trim() === '';

    if (ctrl.required && isEmpty) {
      issues.push({
        controlId: ctrl.id,
        alias: ctrl.alias,
        tag: ctrl.tag,
        message: `必填项「${ctrl.alias}」尚未填写`,
      });
    }

    if ((isMultiCheckbox || ctrl.kind === 'multiSelect') && (ctrl.minChecked !== undefined || ctrl.maxChecked !== undefined)) {
      const checkedCount = String(ctrl.value || '')
        .split(/[,，;；|]/)
        .map((s) => s.trim())
        .filter(Boolean).length;
      if (typeof ctrl.minChecked === 'number' && checkedCount < ctrl.minChecked) {
        issues.push({
          controlId: ctrl.id,
          alias: ctrl.alias,
          tag: ctrl.tag,
          message: ctrl.validatorMessage || `「${ctrl.alias}」至少需要勾选 ${ctrl.minChecked} 项`,
        });
      }
      if (typeof ctrl.maxChecked === 'number' && checkedCount > ctrl.maxChecked) {
        issues.push({
          controlId: ctrl.id,
          alias: ctrl.alias,
          tag: ctrl.tag,
          message: ctrl.validatorMessage || `「${ctrl.alias}」最多只能勾选 ${ctrl.maxChecked} 项`,
        });
      }
    }

    if (ctrl.kind === 'number' && !isEmpty) {
      const cleanNumStr = String(ctrl.value).replace(/,/g, '').trim();
      const num = Number(cleanNumStr);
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
        if (ctrl.integer && !Number.isInteger(num)) {
          issues.push({
            controlId: ctrl.id,
            alias: ctrl.alias,
            tag: ctrl.tag,
            message: ctrl.validatorMessage || `数值项「${ctrl.alias}」必须为整数`,
          });
        }
        if (typeof ctrl.precision === 'number') {
          const decIdx = cleanNumStr.indexOf('.');
          const decLen = decIdx >= 0 ? cleanNumStr.length - decIdx - 1 : 0;
          if (decLen > ctrl.precision) {
            issues.push({
              controlId: ctrl.id,
              alias: ctrl.alias,
              tag: ctrl.tag,
              message: ctrl.validatorMessage || `数值项「${ctrl.alias}」小数位数不能超过 ${ctrl.precision} 位`,
            });
          }
        }
      }
    }

    if (ctrl.kind === 'date' && !isEmpty && (ctrl.minDate || ctrl.maxDate)) {
      const isoVal = formatIsoDateByPattern(String(ctrl.value), 'YYYY-MM-DD').slice(0, 10);
      if (ctrl.minDate) {
        const minIso = formatIsoDateByPattern(ctrl.minDate, 'YYYY-MM-DD').slice(0, 10);
        if (isoVal < minIso) {
          issues.push({
            controlId: ctrl.id,
            alias: ctrl.alias,
            tag: ctrl.tag,
            message: ctrl.validatorMessage || `日期「${ctrl.alias}」不能早于 ${minIso}`,
          });
        }
      }
      if (ctrl.maxDate) {
        const maxIso = formatIsoDateByPattern(ctrl.maxDate, 'YYYY-MM-DD').slice(0, 10);
        if (isoVal > maxIso) {
          issues.push({
            controlId: ctrl.id,
            alias: ctrl.alias,
            tag: ctrl.tag,
            message: ctrl.validatorMessage || `日期「${ctrl.alias}」不能晚于 ${maxIso}`,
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
      const charLen = Array.from(ctrl.value).length;
      if (typeof ctrl.minLength === 'number' && charLen < ctrl.minLength) {
        issues.push({
          controlId: ctrl.id,
          alias: ctrl.alias,
          tag: ctrl.tag,
          message: ctrl.validatorMessage || `「${ctrl.alias}」长度不能少于 ${ctrl.minLength} 个字符`,
        });
      }
      if (typeof ctrl.maxLength === 'number' && charLen > ctrl.maxLength) {
        issues.push({
          controlId: ctrl.id,
          alias: ctrl.alias,
          tag: ctrl.tag,
          message: ctrl.validatorMessage || `「${ctrl.alias}」长度不能超过 ${ctrl.maxLength} 个字符`,
        });
      }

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
    preserveInternalRuns?: boolean;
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

  if (body.columnGroups) {
    body.columnGroups = body.columnGroups.map((cg) => ({
      ...cg,
      startIndex: cg.startIndex >= start + oldLen ? cg.startIndex + delta : cg.startIndex,
      endIndex: cg.endIndex >= start ? cg.endIndex + delta : cg.endIndex,
    }));
  }

  if (body.blockRanges) {
    body.blockRanges = body.blockRanges.map((br) => ({
      ...br,
      startIndex: br.startIndex >= start + oldLen ? br.startIndex + delta : br.startIndex,
      endIndex: br.endIndex >= start ? br.endIndex + delta : br.endIndex,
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

  if (options?.preserveInternalRuns && delta === 0) {
    return body;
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
 * Supports wrapping an existing `[rawOffset, wrapEndOffset)` selection span and inheriting anchor `ITextRun.ts`.
 */
export function insertSdtControlIntoBody(
  sourceBody: IDocumentBody,
  rawOffset: number,
  spec: Partial<IDocSdtControlSpec> & { anchorTextStyle?: Partial<ITextStyle> },
  initialValue?: string | boolean,
  options?: {
    wrapEndOffset?: number;
  }
): { body: IDocumentBody; controlId: string; endOffset: number } {
  const maxInsertOffset = Math.max(0, sourceBody.dataStream.length - 2);
  let insertAt = Math.min(Math.max(0, rawOffset), maxInsertOffset);

  const hasSelectionWrap =
    typeof options?.wrapEndOffset === 'number' && options.wrapEndOffset > insertAt;
  const wrapEndExclusive = hasSelectionWrap
    ? Math.min(options!.wrapEndOffset!, maxInsertOffset)
    : insertAt;

  if (!hasSelectionWrap) {
    for (const existing of sourceBody.customRanges ?? []) {
      const existingKind = (existing.properties as Record<string, unknown> | undefined)?.yudaoKind;
      if (existingKind === 'group') continue;
      if (insertAt > existing.startIndex && insertAt <= existing.endIndex) {
        insertAt = Math.min(existing.endIndex + 1, maxInsertOffset);
      }
    }
  }

  const controlId = spec.id || `sdt_${generateRandomId(6)}`;
  const kind: DocSdtControlKind = spec.kind ?? 'text';
  const alias = spec.alias ?? '文本控件';
  const lock: DocSdtLockPolicy = spec.lock ?? (kind === 'group' ? 'contentLocked' : 'sdtLocked');
  const inheritedTypo = spec.anchorTextStyle ?? resolveBodyOffsetTypography(sourceBody, insertAt);

  // Special case: `'group'` wrapping an existing span keeps internal text, formatting runs, and nested SDT controls intact!
  if (kind === 'group' && hasSelectionWrap && wrapEndExclusive > insertAt) {
    const nextBody = Tools.deepClone(sourceBody);
    const wrappedPlain = nextBody.dataStream
      .slice(insertAt, wrapEndExclusive)
      .replace(/[\r\n\u0000-\u001F]/g, '');
    const properties = buildSdtPropertiesFromSpec(
      { ...spec, id: controlId, kind, alias, lock, anchorTextStyle: inheritedTypo },
      false,
      wrappedPlain
    );
    if (!nextBody.customRanges) nextBody.customRanges = [];
    nextBody.customRanges.push({
      rangeId: controlId,
      rangeType: CustomRangeType.SDT,
      startIndex: insertAt,
      endIndex: wrapEndExclusive - 1,
      wholeEntity: false,
      properties,
    });
    nextBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
    return {
      body: nextBody,
      controlId,
      endOffset: wrapEndExclusive,
    };
  }

  const effectiveInitialValue =
    initialValue !== undefined
      ? initialValue
      : hasSelectionWrap
        ? sourceBody.dataStream
            .slice(insertAt, wrapEndExclusive)
            .replace(/[\r\n\u0000-\u001F]/g, '')
        : undefined;

  const { text, showingPlaceholder, normalizedValue } = formatSdtDisplayText(
    {
      kind,
      alias,
      placeholder: spec.placeholder,
      dateFormat: spec.dateFormat,
      listItems: spec.listItems,
      options: spec.options,
      checkboxMarkType: spec.checkboxMarkType,
      layoutDirection: spec.layoutDirection,
      cascaderOptions: spec.cascaderOptions,
      cascaderSeparator: spec.cascaderSeparator,
      visualChrome: spec.visualChrome,
      prefix: spec.prefix,
      postfix: spec.postfix,
      preText: spec.preText,
      postText: spec.postText,
      minWidthPt: spec.minWidthPt,
      underlineBlank: spec.underlineBlank,
    },
    effectiveInitialValue
  );

  const properties = buildSdtPropertiesFromSpec(
    { ...spec, id: controlId, kind, alias, lock, anchorTextStyle: inheritedTypo },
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
    spec.visualChrome,
    inheritedTypo,
    {
      underlineBlank: spec.underlineBlank,
      minWidthPt: spec.minWidthPt,
      invalidHighlight: spec.invalidHighlight,
    }
  );

  const replaceEndInclusive = hasSelectionWrap ? wrapEndExclusive - 1 : insertAt - 1;
  const preserveRuns =
    kind === 'richText' &&
    hasSelectionWrap &&
    !showingPlaceholder &&
    text.length === wrapEndExclusive - insertAt;

  const nextBody = spliceDocumentBodySpan(sourceBody, insertAt, replaceEndInclusive, text, {
    textStyle: preserveRuns ? undefined : style,
    preserveInternalRuns: preserveRuns,
  });

  if (!nextBody.customRanges) {
    nextBody.customRanges = [];
  }
  nextBody.customRanges.push({
    rangeId: controlId,
    rangeType: CustomRangeType.SDT,
    startIndex: insertAt,
    endIndex: insertAt + text.length - 1,
    wholeEntity: kind === 'checkbox' || kind === 'radio' || kind === 'picture' || kind === 'signature',
    properties,
  });
  nextBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);

  return {
    body: nextBody,
    controlId,
    endOffset: insertAt + text.length,
  };
}

export function normalizeImageDataUriForSdt(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  if (trimmed.startsWith('data:image/')) return trimmed;
  if (trimmed.startsWith('<svg')) {
    return encodeUtf8Base64DataUri('image/svg+xml', trimmed);
  }
  if (/^[A-Za-z0-9+/=\s]+$/.test(trimmed) && trimmed.length >= 16) {
    return `data:image/png;base64,${trimmed.replace(/\s+/g, '')}`;
  }
  return trimmed;
}

export function applyPictureOrSignatureSdtValueInSnapshot(
  snapshot: IDocumentData,
  ctrl: IDocResolvedSdtControl,
  rawImageValue: string,
  segmentId?: string
): boolean {
  const targetSegId = segmentId ?? ctrl.segmentId;
  const body = resolveSegmentBodyInSnapshot(snapshot, targetSegId);
  if (!body) return false;
  const range = body.customRanges?.find(
    (r) => r.rangeId === ctrl.id && r.rangeType === CustomRangeType.SDT
  );
  if (!range) return false;

  const prevBlockId = (range.properties as Record<string, unknown> | undefined)?.drawingBlockId as
    | string
    | undefined;
  const dataUri = normalizeImageDataUriForSdt(rawImageValue);
  const inheritedTypo = resolveRangeAnchorTypography(body, range);

  if (!dataUri) {
    // Revert to empty placeholder and remove previous inline drawing block if any
    const { text, showingPlaceholder, normalizedValue } = formatSdtDisplayText(ctrl, '');
    const nextProps = buildSdtPropertiesFromSpec(
      { ...ctrl, anchorTextStyle: inheritedTypo, drawingBlockId: undefined },
      showingPlaceholder,
      normalizedValue
    );
    const style = computeSdtVisualStyle(
      ctrl.kind,
      ctrl.lock,
      showingPlaceholder,
      Boolean(ctrl.bindingPath),
      undefined,
      ctrl.visualChrome,
      inheritedTypo,
      { underlineBlank: ctrl.underlineBlank, minWidthPt: ctrl.minWidthPt }
    );
    const cleanedBody = Tools.deepClone(body);
    if (prevBlockId && cleanedBody.customBlocks) {
      cleanedBody.customBlocks = cleanedBody.customBlocks.filter((b) => b.blockId !== prevBlockId);
    }
    const nextBody = spliceDocumentBodySpan(cleanedBody, range.startIndex, range.endIndex, text, {
      targetRangeId: ctrl.id,
      updatedRangeProperties: nextProps,
      textStyle: style,
    });
    writeSegmentBodyInSnapshot(snapshot, nextBody, targetSegId);
    if (prevBlockId && snapshot.drawings && prevBlockId in snapshot.drawings) {
      const nextDrawings = { ...(snapshot.drawings as Record<string, any>) };
      delete nextDrawings[prevBlockId];
      snapshot.drawings = nextDrawings;
      if (Array.isArray(snapshot.drawingsOrder)) {
        snapshot.drawingsOrder = snapshot.drawingsOrder.filter((id) => id !== prevBlockId);
      }
      normalizeDocDrawingsAndPluginResource(snapshot);
    }
    return true;
  }

  const blockId = prevBlockId || `sdt_img_${ctrl.id}`;
  const widthPt = ctrl.widthPt ?? (ctrl.kind === 'signature' ? 110 : 120);
  const heightPt = ctrl.heightPt ?? (ctrl.kind === 'signature' ? 44 : 80);
  const nextProps = buildSdtPropertiesFromSpec(
    { ...ctrl, anchorTextStyle: inheritedTypo, drawingBlockId: blockId },
    false,
    dataUri
  );

  const preCleaned = Tools.deepClone(body);
  if (preCleaned.customBlocks) {
    preCleaned.customBlocks = preCleaned.customBlocks.filter(
      (b) => b.blockId !== blockId && (b.startIndex < range.startIndex || b.startIndex > range.endIndex)
    );
  }
  const nextBody = spliceDocumentBodySpan(
    preCleaned,
    range.startIndex,
    range.endIndex,
    DataStreamTreeTokenType.CUSTOM_BLOCK,
    {
      targetRangeId: ctrl.id,
      updatedRangeProperties: nextProps,
    }
  );
  const blocks = [...(nextBody.customBlocks ?? [])].filter((b) => b.blockId !== blockId);
  blocks.push({ startIndex: range.startIndex, blockId, blockType: 0 });
  blocks.sort((a, b) => a.startIndex - b.startIndex);
  nextBody.customBlocks = blocks;
  writeSegmentBodyInSnapshot(snapshot, nextBody, targetSegId);

  const unitId = snapshot.id || 'doc-1';
  const drawings = { ...((snapshot.drawings as Record<string, any>) ?? {}) };
  drawings[blockId] = {
    unitId,
    subUnitId: unitId,
    drawingId: blockId,
    drawingType: 0,
    layoutType: 0,
    behindDoc: 0,
    wrapText: 0,
    distT: 0,
    distB: 0,
    distL: 0,
    distR: 0,
    imageSourceType: 'BASE64',
    title: ctrl.alias || '',
    description: '',
    source: dataUri,
    transform: { width: widthPt, height: heightPt, left: 0, top: 0, angle: 0 },
    docTransform: {
      size: { width: widthPt, height: heightPt },
      positionH: { relativeFrom: 0, posOffset: 0 },
      positionV: { relativeFrom: 0, posOffset: 0 },
      angle: 0,
    },
  };
  snapshot.drawings = drawings;
  const order = [...(snapshot.drawingsOrder ?? [])];
  if (!order.includes(blockId)) order.push(blockId);
  snapshot.drawingsOrder = order;
  normalizeDocDrawingsAndPluginResource(snapshot);
  return true;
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
        cellTexts: r.cells.map((c) =>
          c.rawText.replace(/\r/g, '\n').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
        ),
        loopConfig: loops[`${tbl.tableId}:${r.rowIndex}`],
      })),
    };
  });
}

function resolveCandidateListPrefix(
  expr: string,
  data: Record<string, unknown>,
  fallbackFirstSegment: boolean
): string {
  const clean = expr.replace(/^#/, '');
  const dotPositions: number[] = [];
  for (let i = clean.length - 1; i > 0; i--) {
    if (clean[i] === '.') dotPositions.push(i);
  }
  if (dotPositions.length === 0) return '';

  for (const pos of dotPositions) {
    const cand = clean.slice(0, pos);
    const val = resolvePathValue(data, cand) ?? (data as Record<string, unknown>)?.[cand];
    if (Array.isArray(val)) return cand;
  }

  if (fallbackFirstSegment) {
    for (const pos of dotPositions) {
      const cand = clean.slice(0, pos);
      const val = resolvePathValue(data, cand);
      if (val === null || (val === undefined && Object.prototype.hasOwnProperty.call(data, cand))) {
        return cand;
      }
      const dotInCand = cand.lastIndexOf('.');
      if (dotInCand > 0) {
        const parentObj = resolvePathValue(data, cand.slice(0, dotInCand));
        const leafKey = cand.slice(dotInCand + 1);
        if (
          parentObj &&
          typeof parentObj === 'object' &&
          Object.prototype.hasOwnProperty.call(parentObj, leafKey) &&
          ! (typeof (parentObj as Record<string, unknown>)[leafKey] === 'object' &&
            (parentObj as Record<string, unknown>)[leafKey] !== null &&
            !Array.isArray((parentObj as Record<string, unknown>)[leafKey]))
        ) {
          return cand;
        }
      }
    }
    return clean.slice(0, dotPositions[dotPositions.length - 1]);
  }
  return '';
}

function replaceRowCellTokens(
  rawCellText: string,
  listKey: string,
  itemObj: Record<string, unknown> | null,
  rowSeqIndex: number,
  rootData: Record<string, unknown>,
  hasExplicitListKey = false
): string {
  return rawCellText.replace(ANY_CELL_TOKEN_RE, (full, hashPrefix: string, expr: string) => {
    const cleanExpr = expr.trim();
    if (cleanExpr === `${listKey}._index`) {
      return itemObj ? String(rowSeqIndex + 1) : '';
    }
    if (cleanExpr.startsWith(`${listKey}.`)) {
      if (!itemObj) return '';
      const fieldPath = cleanExpr.slice(listKey.length + 1);
      if (fieldPath === '_index') return String(rowSeqIndex + 1);
      const val = resolvePathValue(itemObj, fieldPath);
      return val == null ? '' : String(val);
    }

    if (hasExplicitListKey) {
      if (!itemObj) return '';
      if (cleanExpr === '_index') return String(rowSeqIndex + 1);
      const itemVal = resolvePathValue(itemObj, cleanExpr);
      if (itemVal !== undefined) {
        return itemVal == null ? '' : String(itemVal);
      }
      const rootVal = resolvePathValue(rootData, cleanExpr);
      if (rootVal !== undefined && rootVal !== null && typeof rootVal !== 'object') {
        return String(rootVal);
      }
      return '';
    }

    if (!hashPrefix) {
      const rootVal = resolvePathValue(rootData, cleanExpr);
      if (rootVal !== undefined && rootVal !== null && typeof rootVal !== 'object') {
        return String(rootVal);
      }
      return '';
    }
    return '';
  });
}

interface ICellSdtEntry {
  range: ICustomRange;
  resolved: IDocResolvedSdtControl;
}

function renderLoopCellContent(
  body: IDocumentBody,
  cell: IParsedTableCellSpan,
  cellSdts: ICellSdtEntry[],
  detectedListKey: string,
  itemObj: Record<string, unknown> | null,
  rowSeqIndex: number,
  rootData: Record<string, unknown>,
  hasExplicitListKey: boolean
): string {
  if (cellSdts.length === 0) {
    return replaceRowCellTokens(
      cell.rawText,
      detectedListKey,
      itemObj,
      rowSeqIndex,
      rootData,
      hasExplicitListKey
    );
  }

  let out = '';
  let cursor = cell.contentStart;
  for (const { range, resolved } of cellSdts) {
    if (range.startIndex < cursor) continue;
    if (range.startIndex > cursor) {
      const pre = body.dataStream.slice(cursor, range.startIndex);
      out += replaceRowCellTokens(
        pre,
        detectedListKey,
        itemObj,
        rowSeqIndex,
        rootData,
        hasExplicitListKey
      );
    }

    if (itemObj === null) {
      out += '';
    } else {
      const candidates = [resolved.bindingPath, resolved.tag].filter(
        (c): c is string => typeof c === 'string' && c.trim().length > 0
      );
      let matched = false;
      let rawVal: unknown = undefined;

      for (const rawCand of candidates) {
        const cand = rawCand.trim().replace(/^#/, '');
        if (cand === `${detectedListKey}._index`) {
          rawVal = String(rowSeqIndex + 1);
          matched = true;
          break;
        }
        if (cand.startsWith(`${detectedListKey}.`)) {
          const subPath = cand.slice(detectedListKey.length + 1);
          rawVal = subPath === '_index' ? String(rowSeqIndex + 1) : resolvePathValue(itemObj, subPath);
          matched = true;
          break;
        }
      }

      if (!matched) {
        for (const rawCand of candidates) {
          const cand = rawCand.trim().replace(/^#/, '');
          if (cand === '_index') {
            rawVal = String(rowSeqIndex + 1);
            matched = true;
            break;
          }
          const directItemVal = resolvePathValue(itemObj, cand);
          if (directItemVal !== undefined) {
            rawVal = directItemVal;
            matched = true;
            break;
          }
        }
      }

      if (!matched) {
        for (const rawCand of candidates) {
          const cand = rawCand.trim().replace(/^#/, '');
          const rootVal = resolvePathValue(rootData, cand);
          if (rootVal !== undefined && rootVal !== null && typeof rootVal !== 'object') {
            rawVal = rootVal;
            matched = true;
            break;
          }
        }
      }

      if (!matched && hasExplicitListKey) {
        rawVal = '';
        matched = true;
      }

      if (!matched) {
        out += resolved.showingPlaceholder ? '' : resolved.displayText;
      } else if (typeof rawVal === 'boolean') {
        out += formatSdtDisplayText(resolved, rawVal).text;
      } else if (rawVal == null || String(rawVal) === '') {
        out += '';
      } else {
        const strVal = Array.isArray(rawVal) ? rawVal.join(',') : String(rawVal);
        out += formatSdtDisplayText(resolved, strVal).text;
      }
    }

    cursor = Math.min(cell.textEndExclusive, range.endIndex + 1);
  }

  if (cursor < cell.textEndExclusive) {
    const tail = body.dataStream.slice(cursor, cell.textEndExclusive);
    out += replaceRowCellTokens(
      tail,
      detectedListKey,
      itemObj,
      rowSeqIndex,
      rootData,
      hasExplicitListKey
    );
  }

  return out;
}

function assertRowLoopStructureSupported(
  body: IDocumentBody,
  tableId: string,
  tableIndex: number,
  rowSpan: IParsedTableRowSpan,
  rowIndex: number,
  tblSource?: ITable
): void {
  const rowSlice = body.dataStream.slice(rowSpan.rowStart, rowSpan.rowEndInclusive + 1);
  const hasNestedStreamToken =
    rowSlice.includes(DataStreamTreeTokenType.TABLE_START) ||
    rowSlice.includes(DataStreamTreeTokenType.TABLE_END);
  const hasNestedTableRange = (body.tables ?? []).some(
    (otherTbl, otherIdx) =>
      otherIdx !== tableIndex &&
      otherTbl.startIndex >= rowSpan.rowStart &&
      otherTbl.startIndex <= rowSpan.rowEndInclusive
  );
  if (hasNestedStreamToken || hasNestedTableRange) {
    throw new DocTemplateProtocolError(
      'UNSUPPORTED_ROW_LOOP_STRUCTURE',
      `Detail loop row ${rowIndex} in table "${tableId}" contains a nested table, which is unsupported by single-level tableRowLoops.`,
      { tableId, rowIndex }
    );
  }

  const rowCells = tblSource?.tableRows?.[rowIndex]?.tableCells ?? [];
  const hasDirectVerticalMerge = rowCells.some((cell) => {
    if (!cell) return false;
    const anyCell = cell as unknown as Record<string, unknown>;
    return (
      (typeof cell.rowSpan === 'number' && (cell.rowSpan > 1 || cell.rowSpan === 0)) ||
      anyCell.vMerge !== undefined
    );
  });

  let coveredByUpperVerticalMerge = false;
  if (!hasDirectVerticalMerge && tblSource?.tableRows) {
    for (let prevR = 0; prevR < rowIndex && prevR < tblSource.tableRows.length; prevR++) {
      const prevCells = tblSource.tableRows[prevR]?.tableCells ?? [];
      if (prevCells.some((c) => typeof c?.rowSpan === 'number' && c.rowSpan > rowIndex - prevR)) {
        coveredByUpperVerticalMerge = true;
        break;
      }
    }
  }

  if (hasDirectVerticalMerge || coveredByUpperVerticalMerge) {
    throw new DocTemplateProtocolError(
      'UNSUPPORTED_ROW_LOOP_STRUCTURE',
      `Detail loop row ${rowIndex} in table "${tableId}" participates in a vertical cell merge (vMerge / rowSpan), which is unsupported by single-level tableRowLoops.`,
      { tableId, rowIndex }
    );
  }
}

/**
 * Expands detail table rows (`body.tables` + `snapshot.tableSource`) in-place on `nextSnapshot`
 * with full support for `0 / 1 / N` rows, `repeatHeaderRow` (`tblHeader`), merged cell metadata,
 * nested `listKey`, SDT controls inside loop cells, and both `${#items.field}` / `${field}` / `#{set.field}`.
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
  const consumedLoopKeys = new Set<string>();
  let metaChanged = false;

  // Process tables from bottom to top so earlier table offsets remain unaffected
  for (let tIdx = body.tables.length - 1; tIdx >= 0; tIdx--) {
    const tblRef = body.tables[tIdx];
    const parsedRows = parseTableRowsInStream(body.dataStream, tblRef.startIndex, tblRef.endIndex);
    if (parsedRows.length === 0) continue;

    const tblSource: ITable | undefined = nextSnapshot.tableSource?.[tblRef.tableId];
    let remainingRowCount = parsedRows.length;

    const detectedRowLoops = new Map<
      number,
      {
        loopKey: string;
        explicitCfg?: IDocTableRowLoopConfig;
        hasExplicitListKey: boolean;
        detectedListKey: string;
        rowCellSdts: ICellSdtEntry[][];
      }
    >();

    for (let rIdx = 0; rIdx < parsedRows.length; rIdx++) {
      const rowSpan = parsedRows[rIdx];
      const loopKey = `${tblRef.tableId}:${rIdx}`;
      const explicitCfg = loopMap[loopKey];
      const hasExplicitListKey = Boolean(explicitCfg?.listKey?.trim());

      const rowCellSdts: ICellSdtEntry[][] = rowSpan.cells.map((cell) => {
        const hits: ICellSdtEntry[] = [];
        for (const r of body.customRanges ?? []) {
          if (
            r.rangeType === CustomRangeType.SDT &&
            r.startIndex >= cell.contentStart &&
            r.endIndex < cell.textEndExclusive
          ) {
            const parsed = parseSdtRangeToResolved(body, r);
            if (parsed && parsed.kind !== 'group') {
              hits.push({ range: r, resolved: parsed });
            }
          }
        }
        return hits.sort((a, b) => a.range.startIndex - b.range.startIndex);
      });

      let detectedListKey = explicitCfg?.listKey?.trim() ?? '';
      if (!detectedListKey) {
        const joinedCells = rowSpan.cells.map((c) => c.rawText).join(' ');
        EXPLICIT_NESTED_LIST_TOKEN_RE.lastIndex = 0;
        const explicitMatch = EXPLICIT_NESTED_LIST_TOKEN_RE.exec(joinedCells);
        if (explicitMatch && explicitMatch[1].includes('.')) {
          detectedListKey = resolveCandidateListPrefix(explicitMatch[1], data, true);
        }
        if (!detectedListKey) {
          ANY_CELL_TOKEN_RE.lastIndex = 0;
          let tokMatch: RegExpExecArray | null;
          while ((tokMatch = ANY_CELL_TOKEN_RE.exec(joinedCells)) !== null) {
            const expr = tokMatch[2];
            if (!expr.includes('.')) continue;
            const cand = resolveCandidateListPrefix(expr, data, false);
            if (cand) {
              detectedListKey = cand;
              break;
            }
          }
        }
        if (!detectedListKey) {
          for (const cellSdts of rowCellSdts) {
            for (const { resolved } of cellSdts) {
              for (const rawCand of [resolved.bindingPath, resolved.tag]) {
                if (rawCand && rawCand.includes('.')) {
                  const cand = resolveCandidateListPrefix(rawCand, data, false);
                  if (cand) {
                    detectedListKey = cand;
                    break;
                  }
                }
              }
              if (detectedListKey) break;
            }
            if (detectedListKey) break;
          }
        }
      }

      if (explicitCfg || detectedListKey) {
        assertRowLoopStructureSupported(body, tblRef.tableId, tIdx, rowSpan, rIdx, tblSource);
      }

      if (!detectedListKey) continue;
      detectedRowLoops.set(rIdx, {
        loopKey,
        explicitCfg,
        hasExplicitListKey,
        detectedListKey,
        rowCellSdts,
      });
    }

    if (detectedRowLoops.size === 0) continue;

    const firstLoopRowIdx = Math.min(...detectedRowLoops.keys());
    const firstLoopMeta = detectedRowLoops.get(firstLoopRowIdx)!;
    const firstRepeatHeader = firstLoopMeta.explicitCfg?.repeatHeaderRow ?? true;
    if (firstLoopMeta.explicitCfg?.repeatHeaderRow === false) {
      if (tblSource?.tableRows) {
        const upper = Math.max(1, firstLoopRowIdx);
        for (let h = 0; h < upper && h < tblSource.tableRows.length; h++) {
          tblSource.tableRows[h] = {
            ...tblSource.tableRows[h],
            repeatHeaderRow: BooleanNumber.FALSE,
          };
        }
      }
      if (snapMeta.tableRepeatHeaders && tblRef.tableId in snapMeta.tableRepeatHeaders) {
        delete snapMeta.tableRepeatHeaders[tblRef.tableId];
        metaChanged = true;
      }
    } else if (firstRepeatHeader && firstLoopRowIdx > 0 && tblSource?.tableRows) {
      for (let h = 0; h < firstLoopRowIdx && h < tblSource.tableRows.length; h++) {
        tblSource.tableRows[h] = {
          ...tblSource.tableRows[h],
          ...(h === 0 ? { isFirstRow: BooleanNumber.TRUE } : {}),
          repeatHeaderRow: BooleanNumber.TRUE,
        };
      }
    }

    // Process rows from bottom to top within this table
    for (let rIdx = parsedRows.length - 1; rIdx >= 0; rIdx--) {
      const detectedEntry = detectedRowLoops.get(rIdx);
      if (!detectedEntry) continue;

      const rowSpan = parsedRows[rIdx];
      const { loopKey, explicitCfg, hasExplicitListKey, detectedListKey, rowCellSdts } =
        detectedEntry;

      consumedLoopKeys.add(loopKey);

      const rawItems =
        resolvePathValue(data, detectedListKey) ??
        (data as Record<string, unknown> | undefined)?.[detectedListKey];
      const items: Array<Record<string, unknown>> = Array.isArray(rawItems)
        ? (rawItems as Array<Record<string, unknown>>)
        : [];
      const emptyStrategy = explicitCfg?.emptyStrategy ?? 'keep-blank';

      // Case A: 0 items + 'remove' (only splice out when `remainingRowCount > 1` so `<w:tbl>` never ends up with 0 rows)
      if (items.length === 0 && emptyStrategy === 'remove' && remainingRowCount > 1) {
        remainingRowCount--;
        const removeStart = rowSpan.rowStart;
        const removeEnd = rowSpan.rowEndInclusive;
        const rowEndExclusive = removeEnd + 1;
        const removedLen = rowEndExclusive - removeStart;

        body.dataStream =
          body.dataStream.slice(0, removeStart) + body.dataStream.slice(rowEndExclusive);
        body.paragraphs = (body.paragraphs ?? [])
          .filter((p) => p.startIndex < removeStart || p.startIndex >= rowEndExclusive)
          .map((p) => ({
            ...p,
            startIndex: p.startIndex >= rowEndExclusive ? p.startIndex - removedLen : p.startIndex,
          }));
        body.sectionBreaks = (body.sectionBreaks ?? [])
          .filter((s) => s.startIndex < removeStart || s.startIndex >= rowEndExclusive)
          .map((s) => ({
            ...s,
            startIndex: s.startIndex >= rowEndExclusive ? s.startIndex - removedLen : s.startIndex,
          }));
        body.customBlocks = (body.customBlocks ?? [])
          .filter((b) => b.startIndex < removeStart || b.startIndex >= rowEndExclusive)
          .map((b) => ({
            ...b,
            startIndex: b.startIndex >= rowEndExclusive ? b.startIndex - removedLen : b.startIndex,
          }));
        const nextRangesOnRemove: ICustomRange[] = [];
        for (const r of body.customRanges ?? []) {
          if (r.endIndex < removeStart) {
            nextRangesOnRemove.push(r);
          } else if (r.startIndex >= rowEndExclusive) {
            nextRangesOnRemove.push({
              ...r,
              startIndex: r.startIndex - removedLen,
              endIndex: r.endIndex - removedLen,
            });
          } else if (r.startIndex < removeStart && r.endIndex >= rowEndExclusive) {
            nextRangesOnRemove.push({
              ...r,
              endIndex: r.endIndex - removedLen,
            });
          }
        }
        body.customRanges = nextRangesOnRemove;

        const nextRunsOnRemove: ITextRun[] = [];
        for (const tr of body.textRuns ?? []) {
          if (tr.ed <= removeStart) {
            nextRunsOnRemove.push(tr);
          } else if (tr.st >= rowEndExclusive) {
            nextRunsOnRemove.push({ ...tr, st: tr.st - removedLen, ed: tr.ed - removedLen });
          } else if (tr.st < removeStart && tr.ed > rowEndExclusive) {
            nextRunsOnRemove.push({ ...tr, ed: tr.ed - removedLen });
          } else if (tr.st < removeStart) {
            nextRunsOnRemove.push({ ...tr, ed: removeStart });
          } else if (tr.ed > rowEndExclusive) {
            nextRunsOnRemove.push({ ...tr, st: removeStart, ed: tr.ed - removedLen });
          }
        }
        body.textRuns = nextRunsOnRemove.filter((r) => r.ed > r.st);

        body.tables = body.tables.map((t, idx) => {
          if (idx === tIdx || (t.startIndex <= removeStart && t.endIndex >= rowEndExclusive)) {
            return { ...t, endIndex: t.endIndex - removedLen };
          }
          if (t.startIndex >= rowEndExclusive) {
            return { ...t, startIndex: t.startIndex - removedLen, endIndex: t.endIndex - removedLen };
          }
          return t;
        });
        if (tblSource?.tableRows?.[rIdx]) {
          tblSource.tableRows.splice(rIdx, 1);
          if (rIdx === 0 && tblSource.tableRows[0]) {
            tblSource.tableRows[0] = { ...tblSource.tableRows[0], isFirstRow: BooleanNumber.TRUE };
          }
        }
        if (snapMeta.tableCellProperties) {
          const tblPrefix = `${tblRef.tableId}:`;
          const hasTblCellProps = Object.keys(snapMeta.tableCellProperties).some((k) =>
            k.startsWith(tblPrefix)
          );
          if (hasTblCellProps) {
            const shiftedCellProps: Record<string, IDocTableCellProperties> = {};
            for (const [k, v] of Object.entries(snapMeta.tableCellProperties)) {
              if (!k.startsWith(tblPrefix)) {
                shiftedCellProps[k] = v;
                continue;
              }
              const rest = k.slice(tblPrefix.length);
              const sepIdx = rest.indexOf(':');
              if (sepIdx <= 0) {
                shiftedCellProps[k] = v;
                continue;
              }
              const oldRow = Number(rest.slice(0, sepIdx));
              const colPart = rest.slice(sepIdx + 1);
              if (!Number.isFinite(oldRow) || oldRow === rIdx) {
                continue;
              }
              const newRow = oldRow > rIdx ? oldRow - 1 : oldRow;
              shiftedCellProps[`${tblPrefix}${newRow}:${colPart}`] = v;
            }
            snapMeta.tableCellProperties = shiftedCellProps;
            metaChanged = true;
          }
        }
        continue;
      }

      // Case B: 0 items ('keep-blank' / 'placeholder' / single-row 'remove' fallback) OR 1..N items
      const effectiveRows: Array<Record<string, unknown> | null> =
        items.length > 0 ? items : [null];
      remainingRowCount += effectiveRows.length - 1;
      const effectiveEmptyStrategy = emptyStrategy === 'remove' ? 'keep-blank' : emptyStrategy;

      // Capture clean cell typography (stripping editor-only SDT placeholder `#f3f5ff` / `#eeeff1` / `#7d8698` / `#9ca3af`)
      const cellStyles = rowSpan.cells.map((cell, cIdx) => {
        const cellSdts = rowCellSdts[cIdx];
        const nonSdtRun = (body.textRuns ?? []).find((tr) => {
          if (tr.ed <= cell.contentStart || tr.st >= cell.textEndExclusive) return false;
          return !cellSdts.some((s) => tr.st >= s.range.startIndex && tr.ed <= s.range.endIndex + 1);
        });
        if (nonSdtRun?.ts) {
          return sanitizeLoopCellRunStyle(nonSdtRun.ts);
        }
        const anchorTypo =
          cellSdts.length > 0
            ? resolveRangeAnchorTypography(body, cellSdts[0].range)
            : undefined;
        const hitRun = (body.textRuns ?? []).find(
          (tr) => tr.st <= cell.contentStart && tr.ed > cell.contentStart
        );
        return sanitizeLoopCellRunStyle(hitRun?.ts, anchorTypo);
      });

      const templateCellParas = rowSpan.cells.map((cell) =>
        (body.paragraphs ?? []).filter(
          (p) => p.startIndex >= cell.contentStart && p.startIndex < cell.cellEndInclusive
        )
      );
      const templateCellSections = rowSpan.cells.map((cell) =>
        (body.sectionBreaks ?? []).find(
          (s) => s.startIndex >= cell.contentStart && s.startIndex < cell.cellEndInclusive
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
          let rawRendered: string;
          if (itemObj === null && effectiveEmptyStrategy === 'placeholder') {
            rawRendered = cIdx === 0 ? explicitCfg?.emptyPlaceholderText || '暂无明细数据' : '';
          } else {
            rawRendered = renderLoopCellContent(
              body,
              cell,
              rowCellSdts[cIdx],
              detectedListKey,
              itemObj,
              cloneIdx,
              data,
              hasExplicitListKey
            );
          }

          // Normalize any `\r\n` or `\n` inside cell text to `\r` so every `\r` has a 1:1 `IParagraph` and `\n` never corrupts `sectionBreaks`
          const normalizedCellText = rawRendered.replace(/\r\n/g, '\r').replace(/\n/g, '\r');
          const cellLines = normalizedCellText.split('\r');
          const tplParasInCell = templateCellParas[cIdx];
          const fallbackTplPara =
            tplParasInCell.length > 0 ? tplParasInCell[tplParasInCell.length - 1] : undefined;

          cellLines.forEach((lineText, lineIdx) => {
            const lineStart = baseInsertOffset + builtStream.length;
            builtStream += lineText;
            const lineEnd = baseInsertOffset + builtStream.length;
            if (cellStyles[cIdx] && lineEnd > lineStart) {
              builtRuns.push({
                st: lineStart,
                ed: lineEnd,
                ts: Tools.deepClone(cellStyles[cIdx]!),
              });
            }

            const pOffset = baseInsertOffset + builtStream.length;
            builtStream += DataStreamTreeTokenType.PARAGRAPH;
            const tplPara = tplParasInCell[lineIdx] ?? fallbackTplPara;
            const isFinalLine = lineIdx === cellLines.length - 1;
            const deterministicParaId =
              cloneIdx === 0 && tplParasInCell[lineIdx]?.paragraphId
                ? tplParasInCell[lineIdx]!.paragraphId
                : cloneIdx === 0 && isFinalLine && fallbackTplPara?.paragraphId && cellLines.length === 1
                  ? fallbackTplPara.paragraphId
                  : isFinalLine && cellLines.length === 1
                    ? `p_loop_${tblRef.tableId}_r${rIdx}_${cloneIdx}_c${cIdx}`
                    : `p_loop_${tblRef.tableId}_r${rIdx}_${cloneIdx}_c${cIdx}_m${lineIdx}`;

            builtParas.push({
              ...(tplPara ? Tools.deepClone(tplPara) : {}),
              paragraphId: deterministicParaId,
              startIndex: pOffset,
            });
          });

          const sOffset = baseInsertOffset + builtStream.length;
          builtStream += DataStreamTreeTokenType.SECTION_BREAK;
          const tplSec = templateCellSections[cIdx];
          builtSections.push({
            ...(tplSec ? Tools.deepClone(tplSec) : {}),
            sectionId:
              cloneIdx === 0 && tplSec?.sectionId
                ? tplSec.sectionId
                : `s_loop_${tblRef.tableId}_r${rIdx}_${cloneIdx}_c${cIdx}`,
            startIndex: sOffset,
          });

          builtStream += DataStreamTreeTokenType.TABLE_CELL_END;
        });
        builtStream += DataStreamTreeTokenType.TABLE_ROW_END;
      });

      const oldStart = rowSpan.rowStart;
      const oldEnd = rowSpan.rowEndInclusive;
      const rowEndExclusive = oldEnd + 1;
      const oldLen = rowEndExclusive - oldStart;
      const delta = builtStream.length - oldLen;

      body.dataStream =
        body.dataStream.slice(0, oldStart) + builtStream + body.dataStream.slice(rowEndExclusive);

      body.paragraphs = [
        ...(body.paragraphs ?? []).filter((p) => p.startIndex < oldStart),
        ...builtParas,
        ...(body.paragraphs ?? [])
          .filter((p) => p.startIndex >= rowEndExclusive)
          .map((p) => ({ ...p, startIndex: p.startIndex + delta })),
      ].sort((a, b) => a.startIndex - b.startIndex);

      body.sectionBreaks = [
        ...(body.sectionBreaks ?? []).filter((s) => s.startIndex < oldStart),
        ...builtSections,
        ...(body.sectionBreaks ?? [])
          .filter((s) => s.startIndex >= rowEndExclusive)
          .map((s) => ({ ...s, startIndex: s.startIndex + delta })),
      ].sort((a, b) => a.startIndex - b.startIndex);

      body.customBlocks = (body.customBlocks ?? [])
        .filter((b) => b.startIndex < oldStart || b.startIndex >= rowEndExclusive)
        .map((b) =>
          b.startIndex >= rowEndExclusive ? { ...b, startIndex: b.startIndex + delta } : b
        );

      const nextCustomRanges: ICustomRange[] = [];
      for (const r of body.customRanges ?? []) {
        if (r.endIndex < oldStart) {
          nextCustomRanges.push(r);
        } else if (r.startIndex >= rowEndExclusive) {
          nextCustomRanges.push({
            ...r,
            startIndex: r.startIndex + delta,
            endIndex: r.endIndex + delta,
          });
        } else if (r.startIndex < oldStart && r.endIndex >= rowEndExclusive) {
          nextCustomRanges.push({
            ...r,
            endIndex: r.endIndex + delta,
          });
        }
      }
      body.customRanges = nextCustomRanges;

      const nextRuns: ITextRun[] = [];
      for (const tr of body.textRuns ?? []) {
        if (tr.ed <= oldStart) {
          nextRuns.push(tr);
        } else if (tr.st >= rowEndExclusive) {
          nextRuns.push({ ...tr, st: tr.st + delta, ed: tr.ed + delta });
        } else {
          if (tr.st < oldStart) {
            nextRuns.push({ ...tr, ed: oldStart });
          }
          if (tr.ed > rowEndExclusive) {
            nextRuns.push({
              ...tr,
              st: oldStart + builtStream.length,
              ed: tr.ed + delta,
            });
          }
        }
      }
      nextRuns.push(...builtRuns);
      nextRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
      body.textRuns = nextRuns.filter((r) => r.ed > r.st);

      body.tables = body.tables.map((t, idx) => {
        if (idx === tIdx || (t.startIndex <= oldStart && t.endIndex >= rowEndExclusive)) {
          return { ...t, endIndex: t.endIndex + delta };
        }
        if (t.startIndex >= rowEndExclusive) {
          return { ...t, startIndex: t.startIndex + delta, endIndex: t.endIndex + delta };
        }
        return t;
      });

      if (tblSource?.tableRows?.[rIdx]) {
        const tplRow = tblSource.tableRows[rIdx];
        const clonedRowDefs: ITableRow[] = effectiveRows.map((_, cloneIdx) => {
          const cloned = Tools.deepClone(tplRow);
          cloned.isFirstRow = rIdx === 0 && cloneIdx === 0 ? BooleanNumber.TRUE : BooleanNumber.FALSE;
          cloned.repeatHeaderRow = BooleanNumber.FALSE;
          return cloned;
        });
        tblSource.tableRows.splice(rIdx, 1, ...clonedRowDefs);
      }

      if (snapMeta.tableCellProperties && effectiveRows.length !== 1) {
        const tblPrefix = `${tblRef.tableId}:`;
        const hasTblCellProps = Object.keys(snapMeta.tableCellProperties).some((k) =>
          k.startsWith(tblPrefix)
        );
        if (hasTblCellProps) {
          const rowDelta = effectiveRows.length - 1;
          const shiftedCellProps: Record<string, IDocTableCellProperties> = {};
          const tplRowCellProps: Array<{ colPart: string; prop: IDocTableCellProperties }> = [];
          for (const [k, v] of Object.entries(snapMeta.tableCellProperties)) {
            if (!k.startsWith(tblPrefix)) {
              shiftedCellProps[k] = v;
              continue;
            }
            const rest = k.slice(tblPrefix.length);
            const sepIdx = rest.indexOf(':');
            if (sepIdx <= 0) {
              shiftedCellProps[k] = v;
              continue;
            }
            const oldRow = Number(rest.slice(0, sepIdx));
            const colPart = rest.slice(sepIdx + 1);
            if (!Number.isFinite(oldRow)) {
              shiftedCellProps[k] = v;
              continue;
            }
            if (oldRow === rIdx) {
              tplRowCellProps.push({ colPart, prop: v });
            } else if (oldRow > rIdx) {
              shiftedCellProps[`${tblPrefix}${oldRow + rowDelta}:${colPart}`] = v;
            } else {
              shiftedCellProps[k] = v;
            }
          }
          for (let cloneIdx = 0; cloneIdx < effectiveRows.length; cloneIdx++) {
            for (const { colPart, prop } of tplRowCellProps) {
              shiftedCellProps[`${tblPrefix}${rIdx + cloneIdx}:${colPart}`] = Tools.deepClone(prop);
            }
          }
          snapMeta.tableCellProperties = shiftedCellProps;
          metaChanged = true;
        }
      }
    }
  }

  if (consumedLoopKeys.size > 0 || metaChanged) {
    const nextLoops = { ...(snapMeta.tableRowLoops ?? {}) };
    for (const k of consumedLoopKeys) {
      delete nextLoops[k];
    }
    const nextRepeatHeaders = snapMeta.tableRepeatHeaders
      ? { ...snapMeta.tableRepeatHeaders }
      : undefined;
    const nextCellProps = snapMeta.tableCellProperties
      ? { ...snapMeta.tableCellProperties }
      : undefined;
    writeDocTemplateMetadataToSnapshot(nextSnapshot, {
      ...snapMeta,
      tableRowLoops: Object.keys(nextLoops).length > 0 ? nextLoops : undefined,
      tableRepeatHeaders:
        nextRepeatHeaders && Object.keys(nextRepeatHeaders).length > 0
          ? nextRepeatHeaders
          : undefined,
      tableCellProperties:
        nextCellProps && Object.keys(nextCellProps).length > 0 ? nextCellProps : undefined,
    });
  }
}

export function parseIsoDateForExpr(raw: unknown): Date | null {
  if (raw == null) return null;
  const s = String(raw).trim().replace(/^['"]|['"]$/g, '');
  if (!s) return null;
  if (s.toLowerCase() === 'today') {
    const iso = getLocalTodayIso();
    const [y, m, d] = iso.split('-').map(Number);
    return new Date(Date.UTC(y, m - 1, d));
  }
  const m = s.match(/^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})/);
  if (m) {
    return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
  }
  const parsed = Date.parse(s);
  return Number.isNaN(parsed) ? null : new Date(parsed);
}

export function evaluateDocDateDiff(
  rawStart: unknown,
  rawEnd: unknown,
  rawUnit = 'd'
): number | null {
  const d1 = parseIsoDateForExpr(rawStart);
  const d2 = parseIsoDateForExpr(rawEnd);
  if (!d1 || !d2) return null;
  const unit = String(rawUnit || 'd')
    .trim()
    .replace(/^['"]|['"]$/g, '')
    .toLowerCase();
  if (unit === 'y' || unit === 'year' || unit === 'years') {
    let years = d2.getUTCFullYear() - d1.getUTCFullYear();
    const mDiff = d2.getUTCMonth() - d1.getUTCMonth();
    if (mDiff < 0 || (mDiff === 0 && d2.getUTCDate() < d1.getUTCDate())) {
      years -= d2 >= d1 ? 1 : 0;
    }
    return years;
  }
  if (unit === 'm' || unit === 'month' || unit === 'months') {
    return (
      (d2.getUTCFullYear() - d1.getUTCFullYear()) * 12 +
      (d2.getUTCMonth() - d1.getUTCMonth())
    );
  }
  return Math.round((d2.getTime() - d1.getTime()) / 86_400_000);
}

export function evaluateVisibleIfCondition(expr: string, data: Record<string, unknown>): boolean {
  const trimmed = expr.trim();
  if (!trimmed) return true;

  // Delegate rich boolean predicates (`in [...]`, `empty(...)`, `notEmpty(...)`, `contains(...)`, `datediff(...)`, `'today'`)
  if (
    /\b(?:not\s+in|in)\s*\[/i.test(trimmed) ||
    /\b(?:empty|notEmpty|contains|datediff|len|count|floor|ceil|power|pow|sqrt)\s*\(/i.test(trimmed) ||
    /['"]today['"]/i.test(trimmed)
  ) {
    return evaluateCascadeCondition(trimmed, data);
  }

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
    const rightCleanRaw = rawRight.trim().replace(/^['"]|['"]$/g, '');
    const rightClean = rightCleanRaw.toLowerCase() === 'today' ? getLocalTodayIso() : rightCleanRaw;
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
    if (Number.isNaN(leftNum) || Number.isNaN(rightNum)) {
      const dL = parseIsoDateForExpr(leftVal ?? rawKey);
      const dR = parseIsoDateForExpr(rightResolved ?? rightClean);
      if (dL && dR) {
        if (op === '>=') return dL.getTime() >= dR.getTime();
        if (op === '<=') return dL.getTime() <= dR.getTime();
        if (op === '>') return dL.getTime() > dR.getTime();
        if (op === '<') return dL.getTime() < dR.getTime();
      }
      return true;
    }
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
 * Compiles and fills all dataset-bound SDT controls (including header/footer `segmentId` controls),
 * table detail row loops, paragraph loops, conditional `visibleIf` clauses, in-table formulas,
 * and `${field.path}` / `#{field.path}` expressions in `snapshot`.
 */
export function fillDatasetIntoDocSnapshot(
  snapshot: IDocumentData,
  data: Record<string, unknown>,
  options?: {
    tableRowLoops?: Record<string, IDocTableRowLoopConfig>;
    /** Optional output array receiving `[start, end)` character spans of dynamically resolved `${...}` / `#{...}` values */
    dynamicFieldSpansOut?: Array<{ start: number; end: number }>;
    /** Strip editor-only `#f3f5ff`/`#eeeff1` background chrome on filled SDTs unless `visualChrome === 'highlight'` (default `true`) */
    cleanFilledChrome?: boolean;
  }
): IDocumentData {
  const nextSnapshot = Tools.deepClone(snapshot);
  if (!nextSnapshot.body) return nextSnapshot;
  const cleanFilledChrome = options?.cleanFilledChrome !== false;

  // 1. Expand table row loops first (`#{set.field}` / `${#items.field}` inside table rows)
  expandDocTableRowLoopsInPlace(nextSnapshot, data, options?.tableRowLoops);

  // 2. Fill all bound SDT controls across main body, headers, and footers (preserving anchor rich-text typography!)
  const controls = listDocSdtControls(nextSnapshot);

  for (const ctrl of controls) {
    const segBody = resolveSegmentBodyInSnapshot(nextSnapshot, ctrl.segmentId);
    if (!segBody) continue;
    const currentRange = segBody.customRanges?.find((r) => r.rangeId === ctrl.id);
    if (!currentRange) continue;

    if (ctrl.visibleIf && !evaluateVisibleIfCondition(ctrl.visibleIf, data)) {
      const hiddenBody = spliceDocumentBodySpan(
        segBody,
        currentRange.startIndex,
        currentRange.endIndex,
        ''
      );
      hiddenBody.customRanges = (hiddenBody.customRanges ?? []).filter((r) => r.rangeId !== ctrl.id);
      writeSegmentBodyInSnapshot(nextSnapshot, hiddenBody, ctrl.segmentId);
      continue;
    }

    if (ctrl.kind === 'group') {
      continue;
    }

    const key = ctrl.bindingPath || ctrl.tag;
    const resolved = resolvePathValue(data, key) ?? data[ctrl.tag];
    if (resolved === undefined) continue;

    const anchorTypo = resolveRangeAnchorTypography(segBody, currentRange);

    if ((ctrl.kind === 'picture' || ctrl.kind === 'signature') && resolved != null) {
      applyPictureOrSignatureSdtValueInSnapshot(
        nextSnapshot,
        ctrl,
        String(resolved),
        ctrl.segmentId
      );
      continue;
    }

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
        { ...ctrl, templateText: tplText, anchorTextStyle: anchorTypo },
        expanded.length === 0,
        expanded
      );
      const style = computeSdtVisualStyle(
        ctrl.kind,
        ctrl.lock,
        false,
        true,
        undefined,
        cleanFilledChrome ? (ctrl.visualChrome ?? 'clean') : ctrl.visualChrome,
        anchorTypo
      );
      const updatedSegBody = spliceMultiParagraphBodySpan(
        segBody,
        currentRange.startIndex,
        currentRange.endIndex,
        expanded,
        {
          targetRangeId: ctrl.id,
          updatedRangeProperties: nextProps,
          textStyle: style,
        }
      );
      writeSegmentBodyInSnapshot(nextSnapshot, updatedSegBody, ctrl.segmentId);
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
    const nextProps = buildSdtPropertiesFromSpec(
      { ...ctrl, anchorTextStyle: anchorTypo },
      showingPlaceholder,
      normalizedValue
    );
    const matchedHighlight = !showingPlaceholder
      ? matchSdtHighlightRule(ctrl.highlightRules, `${text} ${String(normalizedValue)}`)
      : undefined;
    const effectiveChrome =
      !showingPlaceholder && cleanFilledChrome ? (ctrl.visualChrome ?? 'clean') : ctrl.visualChrome;
    const style = computeSdtVisualStyle(
      ctrl.kind,
      ctrl.lock,
      showingPlaceholder,
      Boolean(ctrl.bindingPath),
      matchedHighlight,
      effectiveChrome,
      anchorTypo,
      {
        underlineBlank: ctrl.underlineBlank,
        minWidthPt: ctrl.minWidthPt,
        invalidHighlight: ctrl.invalidHighlight,
      }
    );

    const updatedSegBody = spliceDocumentBodySpan(
      segBody,
      currentRange.startIndex,
      currentRange.endIndex,
      text,
      {
        targetRangeId: ctrl.id,
        updatedRangeProperties: nextProps,
        textStyle: style,
      }
    );
    writeSegmentBodyInSnapshot(nextSnapshot, updatedSegBody, ctrl.segmentId);
  }

  let workingBody = nextSnapshot.body!;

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
    const rawArr = resolvePathValue(data, listKey) ?? data[listKey];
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
          paragraphId:
            k === 0
              ? templatePara.paragraphId
              : `${templatePara.paragraphId || `p_${matchedParaIdx}`}_loop_${k}`,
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
    const protectedRepeatingRanges = (targetBody.customRanges ?? []).filter(
      (r) =>
        r.rangeType === CustomRangeType.SDT &&
        ((r.properties as any)?.yudaoKind === 'repeatingSection' ||
          (r.properties as any)?.kind === 'repeatingSection')
    );
    const tokenRe = new RegExp(INLINE_VALUE_TOKEN_RE.source, INLINE_VALUE_TOKEN_RE.flags);
    let match: RegExpExecArray | null;
    const replacements: Array<{ start: number; endInclusive: number; text: string }> = [];
    while ((match = tokenRe.exec(targetBody.dataStream)) !== null) {
      const expr = match[1];
      if (expr.startsWith('#')) continue;
      const matchStart = match.index;
      const matchEndInclusive = match.index + match[0].length - 1;
      if (
        protectedRepeatingRanges.some(
          (r) => matchStart >= r.startIndex && matchEndInclusive <= r.endIndex
        )
      ) {
        continue;
      }
      const val = resolvePathValue(data, expr);
      const resolvedText =
        val !== undefined && val !== null && typeof val !== 'object' ? String(val) : '';
      replacements.push({
        start: matchStart,
        endInclusive: matchEndInclusive,
        text: resolvedText,
      });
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
  evaluateComputedSdtControlsInPlace(nextSnapshot, data, cleanFilledChrome);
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

  const hasDrawingsToNormalize =
    (nextSnapshot.drawings && Object.keys(nextSnapshot.drawings).length > 0) ||
    (nextSnapshot.resources ?? []).some((r) => r.name === DOC_DRAWING_PLUGIN_RESOURCE);
  if (hasDrawingsToNormalize) {
    normalizeDocDrawingsAndPluginResource(nextSnapshot);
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
      sdt: Partial<IDocSdtControlSpec> & { alias: string; anchorTextStyle?: ITextStyle };
      value?: string | boolean;
      innerSegments?: DocBuilderSegment[];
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
        sourceKind?: 'simple' | 'complex';
        preserveStyle?: boolean;
        style?: ITextStyle;
      };
    }
  | {
      hyperlink: {
        id?: string;
        url: string;
        tooltip?: string;
      };
      text?: string;
      style?: ITextStyle;
      innerSegments?: DocBuilderSegment[];
    }
  | {
      commentStart: {
        wId: string;
        id?: string;
        author?: string;
        createdAt?: string;
        initials?: string;
        content?: string;
        resolved?: boolean;
        replies?: IDocCommentReply[];
      };
    }
  | {
      commentEnd: {
        wId: string;
      };
    };

export interface IDocBuilderParagraphInput {
  kind?: 'paragraph';
  segments: DocBuilderSegment[];
  styleId?: string;
  paragraphStyle?: Record<string, unknown>;
  bullet?: IParagraph['bullet'];
  callout?: IDocCalloutBlock;
  quote?: IDocQuoteBlock;
}

export interface IDocBuilderCellMarginPt {
  top: number;
  bottom: number;
  start: number;
  end: number;
}

export interface IDocBuilderTableCellInput {
  text: string;
  style?: ITextStyle;
  colSpan?: number;
  rowSpan?: number;
  backgroundRgb?: string;
  borders?: IDocTableCellBorders;
  diagonalDown?: IDocCellBorderEdgeSpec;
  diagonalUp?: IDocCellBorderEdgeSpec;
  formula?: string;
  /** Explicit cell-only border overrides (when omitted on DOCX import, cell inherits `table.borderDefaults`) */
  explicitBorders?: Partial<IDocTableCellBorders>;
  /** Resolved 4-side cell margins in points (`1 pt = 20 twip`) */
  marginPt?: IDocBuilderCellMarginPt;
  vAlign?: ITableCell['vAlign'];
  tcWidthType?: 'auto' | 'dxa' | 'nil' | 'pct';
  cellSize?: ITableCell['size'];
  yudaoTcWidthPct?: number;
  /** Optional rich multi-paragraph cell content (preserving multi-run styles & nested SDT controls) */
  paragraphs?: IDocBuilderParagraphInput[];
}

export interface IDocBuilderTableInput {
  kind: 'table';
  tableId?: string;
  styleId?: string;
  fromDocxImport?: boolean;
  columnWidthsPt?: number[];
  repeatHeaderRow?: boolean;
  headerRowCount?: number;
  rows: Array<Array<string | IDocBuilderTableCellInput>>;
  rowMeta?: Array<{
    trHeight?: ITableRow['trHeight'];
    cantSplit?: BooleanNumber;
    cellMarginPt?: IDocBuilderCellMarginPt;
  }>;
  tableSize?: ITable['size'];
  tableLayout?: ITable['layout'];
  tableCellMarginPt?: IDocBuilderCellMarginPt;
  tableBorderDefaults?: ITable['borderDefaults'];
  yudaoTblWidthType?: 'dxa' | 'pct' | 'auto' | 'nil';
  yudaoTblWidthDxa?: number;
  yudaoTblWidthPct?: number;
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
  const openComments = new Map<
    string,
    {
      id: string;
      author: string;
      createdAt: string;
      initials: string;
      content: string;
      resolved: boolean;
      replies: IDocCommentReply[];
      startOffset: number;
    }
  >();
  const builtBookmarks: IDocBookmark[] = [];
  const builtComments: IDocCommentThread[] = [];
  const builtCallouts: IDocCalloutBlock[] = [];
  const builtQuotes: IDocQuoteBlock[] = [];
  const builtDocFields: Record<string, IDocFieldEntry> = {};
  const builtTableCellProps: Record<string, IDocTableCellProperties> = {};

  const blocks: DocBuilderBlockInput[] = params.blocks ?? params.paragraphs ?? [{ segments: [''] }];

  const appendTextWithNewlines = (
    rawText: string,
    style?: ITextStyle,
    paragraphStyle?: Record<string, unknown>
  ) => {
    const parts = rawText.split('\n');
    parts.forEach((part, idx) => {
      const st = dataStream.length;
      dataStream += part;
      const ed = dataStream.length;
      if (style && ed > st) {
        textRuns.push({ st, ed, ts: style });
      }
      if (idx < parts.length - 1) {
        const pIdx = dataStream.length;
        dataStream += DataStreamTreeTokenType.PARAGRAPH;
        paragraphs.push({
          startIndex: pIdx,
          paragraphId: `p_${generateRandomId(6)}`,
          ...(paragraphStyle ? { paragraphStyle: paragraphStyle as any } : {}),
        });
      }
    });
  };

  const appendSegmentList = (segs: DocBuilderSegment[], para: IDocBuilderParagraphInput) => {
    for (const seg of segs) {
      if (typeof seg === 'string') {
        if (seg.includes('\n')) {
          appendTextWithNewlines(seg, undefined, para.paragraphStyle);
        } else {
          dataStream += seg;
        }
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
          ...(seg.docField.sourceKind ? { sourceKind: seg.docField.sourceKind } : {}),
          ...(seg.docField.preserveStyle ? { preserveStyle: true } : {}),
          startIndex: st,
          endIndex: ed - 1,
        };
        if (seg.docField.preserveStyle) {
          if (seg.docField.style && ed > st) {
            textRuns.push({
              st,
              ed,
              ts: Tools.deepClone(seg.docField.style),
            });
          }
        } else {
          textRuns.push({
            st,
            ed,
            ts: { cl: { rgb: '#2C53F1' }, bg: { rgb: '#F3F5FF' } },
          });
        }
        customRanges.push({
          rangeId: fldId,
          rangeType: CustomRangeType.CUSTOM,
          startIndex: st,
          endIndex: ed - 1,
          properties: {
            yudaoBlockKind: 'docField',
            fieldInstr: entry.instrText,
            ...(seg.docField.sourceKind
              ? { fieldSimple: seg.docField.sourceKind === 'simple' }
              : {}),
            field: Tools.deepClone(entry),
          },
        });
        builtDocFields[fldId] = entry;
      } else if ('hyperlink' in seg) {
        const cleanUrl = sanitizeDocHyperlinkUrl(seg.hyperlink.url);
        const hlId = seg.hyperlink.id || `hl_${generateRandomId(6)}`;
        const st = dataStream.length;
        if (seg.innerSegments && seg.innerSegments.length > 0) {
          appendSegmentList(seg.innerSegments, para);
        } else {
          const linkText = seg.text ?? cleanUrl;
          dataStream += linkText;
          const edText = dataStream.length;
          if (edText > st) {
            textRuns.push({
              st,
              ed: edText,
              ts: {
                cl: { rgb: '#2563eb' },
                ul: { s: 1 },
                ...(seg.style ?? {}),
              },
            });
          }
        }
        const ed = dataStream.length;
        if (ed > st && cleanUrl) {
          // Ensure default link color + underline on runs inside `[st, ed)` when not explicitly overridden
          for (const tr of textRuns) {
            if (tr.st >= st && tr.ed <= ed) {
              tr.ts = {
                cl: { rgb: '#2563eb' },
                ul: { s: 1 },
                ...(tr.ts ?? {}),
              };
            }
          }
          customRanges.push({
            rangeId: hlId,
            rangeType: CustomRangeType.HYPERLINK,
            startIndex: st,
            endIndex: ed - 1,
            wholeEntity: false,
            properties: {
              url: cleanUrl,
              ...(seg.hyperlink.tooltip ? { tooltip: seg.hyperlink.tooltip } : {}),
            },
          });
        }
      } else if ('commentStart' in seg) {
        const author = seg.commentStart.author || '审阅者';
        openComments.set(seg.commentStart.wId, {
          id: seg.commentStart.id || `cmt_${seg.commentStart.wId}`,
          author,
          createdAt: seg.commentStart.createdAt || new Date().toISOString(),
          initials: seg.commentStart.initials || computeAuthorInitials(author),
          content: seg.commentStart.content ?? '',
          resolved: Boolean(seg.commentStart.resolved),
          replies: seg.commentStart.replies ? Tools.deepClone(seg.commentStart.replies) : [],
          startOffset: dataStream.length,
        });
      } else if ('commentEnd' in seg) {
        const opened = openComments.get(seg.commentEnd.wId);
        if (opened) {
          openComments.delete(seg.commentEnd.wId);
          const endExclusive = dataStream.length;
          const startIdx = opened.startOffset;
          const endIdx = endExclusive > startIdx ? endExclusive - 1 : startIdx;
          const quoteText = dataStream
            .slice(startIdx, endIdx + 1)
            .replace(/[\r\n\u0000-\u001F]/g, '');
          customRanges.push({
            rangeId: opened.id,
            rangeType: CustomRangeType.COMMENT,
            startIndex: startIdx,
            endIndex: endIdx,
            wholeEntity: false,
            properties: {
              author: opened.author,
              createdAt: opened.createdAt,
              initials: opened.initials,
              content: opened.content,
              resolved: opened.resolved,
              replies: Tools.deepClone(opened.replies),
            },
          });
          builtComments.push({
            id: opened.id,
            author: opened.author,
            createdAt: opened.createdAt,
            initials: opened.initials,
            content: opened.content,
            quoteText,
            resolved: opened.resolved,
            startIndex: startIdx,
            endIndex: endIdx,
            replies: Tools.deepClone(opened.replies),
          });
        }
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
        if (seg.text.includes('\n')) {
          appendTextWithNewlines(seg.text, seg.style, para.paragraphStyle);
        } else {
          dataStream += seg.text;
          const ed = dataStream.length;
          if (seg.style && seg.text.length > 0) {
            textRuns.push({ st, ed, ts: seg.style });
          }
        }
        const ed = dataStream.length;
        if (seg.trackRevision && ed > st) {
          builtRevisions.push({
            id: seg.trackRevision.id || `rev_${generateRandomId(6)}`,
            type: seg.trackRevision.type,
            author: seg.trackRevision.author || '审阅人',
            createdAt: seg.trackRevision.createdAt || new Date().toISOString(),
            startIndex: st,
            endIndex: ed,
            text: seg.text.replace(/\n/g, '\r'),
            status: seg.trackRevision.status ?? 'pending',
          });
        }
      } else if ('sdt' in seg) {
        const spec = seg.sdt;
        const kind: DocSdtControlKind = spec.kind ?? 'text';
        const lock: DocSdtLockPolicy = spec.lock ?? (kind === 'group' ? 'contentLocked' : 'sdtLocked');
        const controlId = spec.id || `sdt_${generateRandomId(6)}`;
        const anchorTypo = extractAnchorTypography(
          (spec as { anchorTextStyle?: ITextStyle }).anchorTextStyle
        );
        if (seg.innerSegments && seg.innerSegments.length > 0) {
          const st = dataStream.length;
          appendSegmentList(seg.innerSegments, para);
          const ed = dataStream.length;
          if (ed > st) {
            const rawJoined = dataStream.slice(st, ed).replace(/[\r\n\u0000-\u001F]/g, '');
            const normVal =
              typeof seg.value === 'string' && seg.value ? seg.value : rawJoined;
            customRanges.push({
              rangeId: controlId,
              rangeType: CustomRangeType.SDT,
              startIndex: st,
              endIndex: ed - 1,
              wholeEntity:
                kind === 'checkbox' ||
                kind === 'radio' ||
                kind === 'picture' ||
                kind === 'signature',
              properties: buildSdtPropertiesFromSpec(
                { ...spec, id: controlId, kind, lock, anchorTextStyle: anchorTypo },
                false,
                normVal
              ),
            });
          }
          continue;
        }
        const { text, showingPlaceholder, normalizedValue } = formatSdtDisplayText(
          {
            kind,
            alias: spec.alias,
            placeholder: spec.placeholder,
            dateFormat: spec.dateFormat,
            listItems: spec.listItems,
            options: spec.options,
            checkboxMarkType: spec.checkboxMarkType,
            layoutDirection: spec.layoutDirection,
            cascaderOptions: spec.cascaderOptions,
            cascaderSeparator: spec.cascaderSeparator,
            visualChrome: spec.visualChrome,
            prefix: spec.prefix,
            postfix: spec.postfix,
            preText: spec.preText,
            postText: spec.postText,
            minWidthPt: spec.minWidthPt,
            underlineBlank: spec.underlineBlank,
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
            spec.visualChrome,
            anchorTypo,
            {
              underlineBlank: spec.underlineBlank,
              minWidthPt: spec.minWidthPt,
              invalidHighlight: spec.invalidHighlight,
            }
          ),
        });
        customRanges.push({
          rangeId: controlId,
          rangeType: CustomRangeType.SDT,
          startIndex: st,
          endIndex: ed - 1,
          wholeEntity: kind === 'checkbox' || kind === 'radio' || kind === 'picture' || kind === 'signature',
          properties: buildSdtPropertiesFromSpec(
            { ...spec, id: controlId, kind, lock, anchorTextStyle: anchorTypo },
            showingPlaceholder,
            normalizedValue
          ),
        });
      }
    }
  };

  const appendParagraphSegments = (para: IDocBuilderParagraphInput) => {
    const paraStartOffset = dataStream.length;
    appendSegmentList(para.segments, para);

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
      ...(para.styleId ? { styleId: para.styleId } : {}),
      ...(para.paragraphStyle ? { paragraphStyle: para.paragraphStyle as any } : {}),
      ...(para.bullet ? { bullet: para.bullet } : {}),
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
          if (cellObj.paragraphs && cellObj.paragraphs.length > 0) {
            for (const cellPara of cellObj.paragraphs) {
              appendParagraphSegments(cellPara);
            }
          } else {
            appendTextWithNewlines(cellObj.text, cellObj.style);
            const pIdx = dataStream.length;
            dataStream += DataStreamTreeTokenType.PARAGRAPH;
            paragraphs.push({
              startIndex: pIdx,
              paragraphId: `p_tc_${generateRandomId(6)}`,
            });
          }
          const sIdx = dataStream.length;
          dataStream += DataStreamTreeTokenType.SECTION_BREAK;
          sectionBreaks.push({
            startIndex: sIdx,
            sectionId: `s_tc_${generateRandomId(6)}`,
          });
          dataStream += DataStreamTreeTokenType.TABLE_CELL_END;

          const defaultBorder = makeDefaultCellBorder();
          const toCellBorderObj = (edge?: IDocCellBorderEdgeSpec) => {
            if (!edge) return defaultBorder;
            if (edge.style === 'none') {
              return {
                color: { rgb: edge.color || '#ffffff' },
                width: { v: 0, u: NumberUnitType.POINT },
              };
            }
            return {
              color: { rgb: edge.color || '#cbd5e1' },
              width: { v: edge.widthPt ?? 1, u: NumberUnitType.POINT },
            };
          };
          const diagDown =
            cellObj.diagonalDown ??
            cellObj.borders?.diagonalDown ??
            cellObj.explicitBorders?.diagonalDown;
          const diagUp =
            cellObj.diagonalUp ??
            cellObj.borders?.diagonalUp ??
            cellObj.explicitBorders?.diagonalUp;
          if (cellObj.borders && !block.fromDocxImport) {
            builtTableCellProps[`${tableId}:${rIdx}:${cIdx}`] = {
              ...(builtTableCellProps[`${tableId}:${rIdx}:${cIdx}`] ?? {}),
              borders: Tools.deepClone(cellObj.borders),
              ...(diagDown ? { diagonalDown: Tools.deepClone(diagDown) } : {}),
              ...(diagUp ? { diagonalUp: Tools.deepClone(diagUp) } : {}),
            };
          } else if (cellObj.explicitBorders && Object.keys(cellObj.explicitBorders).length > 0) {
            builtTableCellProps[`${tableId}:${rIdx}:${cIdx}`] = {
              ...(builtTableCellProps[`${tableId}:${rIdx}:${cIdx}`] ?? {}),
              borders: Tools.deepClone(cellObj.explicitBorders as IDocTableCellBorders),
              ...(diagDown ? { diagonalDown: Tools.deepClone(diagDown) } : {}),
              ...(diagUp ? { diagonalUp: Tools.deepClone(diagUp) } : {}),
            };
          } else if (diagDown || diagUp) {
            builtTableCellProps[`${tableId}:${rIdx}:${cIdx}`] = {
              ...(builtTableCellProps[`${tableId}:${rIdx}:${cIdx}`] ?? {}),
              ...(diagDown ? { diagonalDown: Tools.deepClone(diagDown) } : {}),
              ...(diagUp ? { diagonalUp: Tools.deepClone(diagUp) } : {}),
            };
          }
          if (cellObj.formula) {
            builtTableCellProps[`${tableId}:${rIdx}:${cIdx}`] = {
              ...(builtTableCellProps[`${tableId}:${rIdx}:${cIdx}`] ?? {}),
              formula: cellObj.formula,
            };
          }
          const resolvedCellMarginPt = cellObj.marginPt ?? block.tableCellMarginPt;
          const cellMarginObj = resolvedCellMarginPt
            ? {
                start: { v: resolvedCellMarginPt.start, u: NumberUnitType.POINT },
                end: { v: resolvedCellMarginPt.end, u: NumberUnitType.POINT },
                top: { v: resolvedCellMarginPt.top, u: NumberUnitType.POINT },
                bottom: { v: resolvedCellMarginPt.bottom, u: NumberUnitType.POINT },
              }
            : {
                start: { v: 8, u: NumberUnitType.POINT },
                end: { v: 8, u: NumberUnitType.POINT },
                top: { v: 4, u: NumberUnitType.POINT },
                bottom: { v: 4, u: NumberUnitType.POINT },
              };
          const borderSrc = block.fromDocxImport ? cellObj.explicitBorders : cellObj.borders;
          cellDefs.push({
            margin: cellMarginObj,
            rowSpan: cellObj.rowSpan ?? 1,
            columnSpan: cellObj.colSpan ?? 1,
            ...(cellObj.vAlign !== undefined ? { vAlign: cellObj.vAlign } : {}),
            ...(cellObj.tcWidthType ? { tcWidthType: cellObj.tcWidthType } : {}),
            ...(cellObj.cellSize ? { size: Tools.deepClone(cellObj.cellSize) } : {}),
            ...(cellObj.yudaoTcWidthPct !== undefined
              ? ({ yudaoTcWidthPct: cellObj.yudaoTcWidthPct } as any)
              : {}),
            ...(cellObj.backgroundRgb ? { backgroundColor: { rgb: cellObj.backgroundRgb } } : {}),
            ...(block.fromDocxImport
              ? {
                  ...(borderSrc?.top ? { borderTop: toCellBorderObj(borderSrc.top) } : {}),
                  ...(borderSrc?.bottom ? { borderBottom: toCellBorderObj(borderSrc.bottom) } : {}),
                  ...(borderSrc?.left ? { borderLeft: toCellBorderObj(borderSrc.left) } : {}),
                  ...(borderSrc?.right ? { borderRight: toCellBorderObj(borderSrc.right) } : {}),
                }
              : {
                  borderTop: toCellBorderObj(cellObj.borders?.top),
                  borderBottom: toCellBorderObj(cellObj.borders?.bottom),
                  borderLeft: toCellBorderObj(cellObj.borders?.left),
                  borderRight: toCellBorderObj(cellObj.borders?.right),
                }),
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
        const rMeta = block.rowMeta?.[rIdx];
        tableRows.push({
          tableCells: cellDefs,
          ...(rMeta?.cellMarginPt
            ? {
                cellMargin: {
                  start: { v: rMeta.cellMarginPt.start, u: NumberUnitType.POINT },
                  end: { v: rMeta.cellMarginPt.end, u: NumberUnitType.POINT },
                  top: { v: rMeta.cellMarginPt.top, u: NumberUnitType.POINT },
                  bottom: { v: rMeta.cellMarginPt.bottom, u: NumberUnitType.POINT },
                },
              }
            : {}),
          trHeight: rMeta?.trHeight
            ? Tools.deepClone(rMeta.trHeight)
            : {
                val: { v: 24, u: NumberUnitType.POINT },
                hRule: TableRowHeightRule.AT_LEAST,
              },
          ...(rMeta?.cantSplit !== undefined ? { cantSplit: rMeta.cantSplit } : {}),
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

      const tblEntry: ITable & Record<string, unknown> = {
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
        size: block.tableSize
          ? Tools.deepClone(block.tableSize)
          : {
              width: {
                v: colWidths.reduce((a, b) => a + b, 0),
                u: NumberUnitType.POINT,
              },
              type: 0 as any,
            },
        ...(block.styleId ? { styleId: block.styleId } : {}),
        ...(block.tableCellMarginPt
          ? {
              cellMargin: {
                start: { v: block.tableCellMarginPt.start, u: NumberUnitType.POINT },
                end: { v: block.tableCellMarginPt.end, u: NumberUnitType.POINT },
                top: { v: block.tableCellMarginPt.top, u: NumberUnitType.POINT },
                bottom: { v: block.tableCellMarginPt.bottom, u: NumberUnitType.POINT },
              },
            }
          : {}),
        ...(block.tableBorderDefaults
          ? { borderDefaults: Tools.deepClone(block.tableBorderDefaults) }
          : {}),
        ...(block.tableLayout !== undefined ? { layout: block.tableLayout } : {}),
        ...(block.yudaoTblWidthType ? { yudaoTblWidthType: block.yudaoTblWidthType } : {}),
        ...(block.yudaoTblWidthDxa !== undefined ? { yudaoTblWidthDxa: block.yudaoTblWidthDxa } : {}),
        ...(block.yudaoTblWidthPct !== undefined ? { yudaoTblWidthPct: block.yudaoTblWidthPct } : {}),
      };
      tableSource[tableId] = tblEntry;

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
    builtComments.length > 0 ||
    builtCallouts.length > 0 ||
    builtQuotes.length > 0 ||
    Object.keys(builtDocFields).length > 0 ||
    Object.keys(builtTableCellProps).length > 0
  ) {
    writeDocTemplateMetadataToSnapshot(docData, {
      ...(Object.keys(rowLoopMeta).length > 0 ? { tableRowLoops: rowLoopMeta } : {}),
      ...(Object.keys(repeatHeaderMeta).length > 0 ? { tableRepeatHeaders: repeatHeaderMeta } : {}),
      ...(builtBookmarks.length > 0 ? { bookmarks: builtBookmarks } : {}),
      ...(builtComments.length > 0 ? { comments: builtComments } : {}),
      ...(builtCallouts.length > 0 ? { callouts: builtCallouts } : {}),
      ...(builtQuotes.length > 0 ? { quotes: builtQuotes } : {}),
      ...(Object.keys(builtDocFields).length > 0 ? { docFields: builtDocFields } : {}),
      ...(Object.keys(builtTableCellProps).length > 0 ? { tableCellProperties: builtTableCellProps } : {}),
      ...(builtRevisions.length > 0
        ? {
            trackChangesEnabled: true,
            trackAuthor: builtRevisions[0].author,
            revisions: builtRevisions,
          }
        : {}),
    });
  }

  if (docData.drawings && Object.keys(docData.drawings).length > 0) {
    normalizeDocDrawingsAndPluginResource(docData);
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
  const noteRanges = (body.customRanges ?? []).filter(
    (r) => r.rangeType === CustomRangeType.FOOTNOTE || r.rangeType === CustomRangeType.ENDNOTE
  );
  const catalog: IDocCatalogItem[] = [];

  for (let i = 0; i < sortedParas.length; i++) {
    const para = sortedParas[i];
    const pEnd = para.startIndex;
    if (isInsideTable(pEnd)) continue;
    const pStart = i === 0 ? 0 : sortedParas[i - 1].startIndex + 1;
    let rawHeading = '';
    for (let pos = pStart; pos < pEnd; pos++) {
      if (noteRanges.some((nr) => pos >= nr.startIndex && pos <= nr.endIndex)) {
        continue;
      }
      rawHeading += stream[pos];
    }
    const cleanText = rawHeading.replace(/[\r\n\u0000-\u001F]/g, '').trim();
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
      const catId = para.paragraphId || `cat_${i}`;
      catalog.push({
        id: catId,
        level,
        title: cleanText,
        startIndex: pStart,
        endIndex: pEnd,
        paragraphId: para.paragraphId,
        pageNo: estimateDocOffsetPageNumber(snapshot as Partial<IDocumentData>, pStart),
      });
    }
  }

  return catalog;
}

/**
 * Builds a nested `subCatalog` outline hierarchy (`H1 -> H2 -> H3 ...`) with `pageNo` on every node.
 */
export function extractDocCatalogTree(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocCatalogItem[] {
  const flat = extractDocCatalog(snapshot);
  if (flat.length === 0) return [];

  const roots: IDocCatalogItem[] = [];
  const stack: IDocCatalogItem[] = [];

  for (const item of flat) {
    const node: IDocCatalogItem = {
      ...item,
      subCatalog: [],
    };
    while (stack.length > 0 && stack[stack.length - 1]!.level >= node.level) {
      stack.pop();
    }
    if (stack.length === 0) {
      roots.push(node);
    } else {
      stack[stack.length - 1]!.subCatalog!.push(node);
    }
    stack.push(node);
  }

  return roots;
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

export function evaluateSingleTableFormula(
  rawFormula: string,
  rIdx: number,
  cIdx: number,
  gridTexts: string[][]
): string | null {
  const expr = rawFormula.trim().replace(/^=/, '').trim();
  if (!expr) return null;

  const collectDirectionNums = (dir: 'ABOVE' | 'BELOW' | 'LEFT' | 'RIGHT'): number[] => {
    const nums: number[] = [];
    if (dir === 'ABOVE') {
      for (let r = 0; r < rIdx; r++) {
        const v = parseCellNumber(gridTexts[r]?.[cIdx] ?? '');
        if (v !== null) nums.push(v);
      }
    } else if (dir === 'BELOW') {
      for (let r = rIdx + 1; r < gridTexts.length; r++) {
        const v = parseCellNumber(gridTexts[r]?.[cIdx] ?? '');
        if (v !== null) nums.push(v);
      }
    } else if (dir === 'LEFT') {
      for (let c = 0; c < cIdx; c++) {
        const v = parseCellNumber(gridTexts[rIdx]?.[c] ?? '');
        if (v !== null) nums.push(v);
      }
    } else {
      const rowLen = gridTexts[rIdx]?.length ?? 0;
      for (let c = cIdx + 1; c < rowLen; c++) {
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
    const parts = splitTopLevelCommaArgs(fnArg).filter(Boolean);
    if (parts.length === 0) return [];
    const collected: number[] = [];
    for (const part of parts) {
      const up = part.trim().toUpperCase();
      if (up === 'ABOVE' || up === 'BELOW' || up === 'LEFT' || up === 'RIGHT') {
        collected.push(...collectDirectionNums(up));
        continue;
      }
      const rangeMatch = up.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
      if (rangeMatch) {
        collected.push(
          ...collectRangeNums(
            colLettersToIndex(rangeMatch[1]),
            Number(rangeMatch[2]) - 1,
            colLettersToIndex(rangeMatch[3]),
            Number(rangeMatch[4]) - 1
          )
        );
        continue;
      }
      const cellMatch = up.match(/^([A-Z]+)(\d+)$/);
      if (cellMatch) {
        const c = colLettersToIndex(cellMatch[1]);
        const r = Number(cellMatch[2]) - 1;
        const v = parseCellNumber(gridTexts[r]?.[c] ?? '');
        if (v !== null) collected.push(v);
        continue;
      }
      const directNum = parseCellNumber(part);
      if (directNum !== null) {
        collected.push(directNum);
        continue;
      }
      return null;
    }
    return collected;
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

  const evalSingleAggCall = (fnName: string, innerArg: string): number | null => {
    const fn = fnName.toUpperCase();
    const nums = resolveAggNumbers(innerArg);
    if (!nums) return null;
    if (fn === 'COUNT') return nums.length;
    if (nums.length === 0) return 0;
    if (fn === 'SUM') return nums.reduce((a, b) => a + b, 0);
    if (fn === 'AVERAGE' || fn === 'AVG') return nums.reduce((a, b) => a + b, 0) / nums.length;
    if (fn === 'MAX') return Math.max(...nums);
    if (fn === 'MIN') return Math.min(...nums);
    return null;
  };

  const roundMatch = expr.match(/^ROUND\((.+),\s*(\d+)\)$/i);
  if (roundMatch) {
    const sub = evaluateSingleTableFormula(`=${roundMatch[1]}`, rIdx, cIdx, gridTexts);
    const num = sub !== null ? parseCellNumber(sub) : null;
    if (num !== null) {
      const factor = 10 ** Math.max(0, Math.min(8, Number(roundMatch[2])));
      return String(Math.round((num + Number.EPSILON) * factor) / factor);
    }
  }

  const aggMatch = expr.match(/^(SUM|AVERAGE|AVG|MAX|MIN|COUNT)\(([^()]+)\)$/i);
  if (aggMatch) {
    const val = evalSingleAggCall(aggMatch[1], aggMatch[2]);
    if (val === null) return null;
    return String(Math.round((val + Number.EPSILON) * 100) / 100);
  }

  // Replace inline aggregate calls inside compound expressions (e.g. `=SUM(LEFT)+10`)
  const withAggs = expr.replace(
    /\b(SUM|AVERAGE|AVG|MAX|MIN|COUNT)\(([^()]+)\)/gi,
    (_m, fnName: string, innerArg: string) => {
      const v = evalSingleAggCall(fnName, innerArg);
      return v === null ? _m : v < 0 ? `(${v})` : String(v);
    }
  );

  // Cell arithmetic expression, e.g. `=C2*D2` or `=(C2*D2)*1.13`
  const substituted = withAggs.replace(/\b([A-Za-z]{1,2})(\d{1,3})\b/g, (_m, colL: string, rowS: string) => {
    const c = colLettersToIndex(colL);
    const r = Number(rowS) - 1;
    const v = parseCellNumber(gridTexts[r]?.[c] ?? '');
    return v === null ? '0' : v < 0 ? `(${v})` : String(v);
  });
  const val = evalSafeArithmeticTokens(substituted);
  return val === null ? null : String(Math.round((val + Number.EPSILON) * 100) / 100);
}

export function evaluateDocTableFormulasInPlace(snapshot: IDocumentData): boolean {
  const body = snapshot.body;
  if (!body?.tables?.length) return false;
  let mutated = false;
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const nextCellPropsMap: Record<string, IDocTableCellProperties> = {
    ...(meta.tableCellProperties ?? {}),
  };
  let metaDirty = false;

  const tableCount = body.tables.length;
  for (let tIdx = tableCount - 1; tIdx >= 0; tIdx--) {
    const liveBody: IDocumentBody = snapshot.body!;
    const tbl: NonNullable<IDocumentBody['tables']>[number] | undefined = liveBody.tables?.[tIdx];
    if (!tbl) continue;
    const parsedRows = parseTableRowsInStream(liveBody.dataStream, tbl.startIndex, tbl.endIndex);
    if (!parsedRows.length) continue;

    const gridTexts: string[][] = parsedRows.map((r) =>
      r.cells.map((c) => c.rawText.replace(/[\r\n\u0000-\u001F]/g, '').trim())
    );
    const formulaByCell = new Map<string, { r: number; c: number; formula: string; fieldRangeId?: string }>();

    for (let r = 0; r < parsedRows.length; r++) {
      for (let c = 0; c < parsedRows[r].cells.length; c++) {
        const cellSpan = parsedRows[r].cells[c];
        const cellKey = `${tbl.tableId}:${r}:${c}`;
        const propFormula = nextCellPropsMap[cellKey]?.formula?.trim();

        const existingField = (snapshot.body!.customRanges ?? []).find((cr) => {
          if (cr.startIndex < cellSpan.contentStart || cr.endIndex >= cellSpan.textEndExclusive) {
            return false;
          }
          const instr = extractDocFieldInstruction(cr);
          return Boolean(instr && instr.trim().startsWith('='));
        });
        const fieldFormula = existingField ? extractDocFieldInstruction(existingField)?.trim() : undefined;
        const rawCell = gridTexts[r][c];
        const rawFormula = rawCell.startsWith('=')
          ? rawCell
          : fieldFormula || propFormula;

        if (rawFormula && rawFormula.startsWith('=')) {
          formulaByCell.set(`${r}:${c}`, {
            r,
            c,
            formula: rawFormula,
            fieldRangeId: existingField?.rangeId,
          });
        }
      }
    }

    if (formulaByCell.size === 0) continue;

    // Multi-pass evaluation so dependent cells (including BELOW/RIGHT or forward cell refs) converge
    const computedByCell = new Map<string, string>();
    for (let pass = 0; pass < 3; pass++) {
      for (const [rcKey, info] of formulaByCell.entries()) {
        const computed = evaluateSingleTableFormula(info.formula, info.r, info.c, gridTexts);
        if (computed !== null) {
          gridTexts[info.r][info.c] = computed;
          computedByCell.set(rcKey, computed);
        }
      }
    }

    const updates: Array<{ r: number; c: number; text: string; formula: string; fieldRangeId?: string }> = [];
    for (const [rcKey, computed] of computedByCell.entries()) {
      const info = formulaByCell.get(rcKey)!;
      updates.push({
        r: info.r,
        c: info.c,
        text: computed,
        formula: info.formula,
        fieldRangeId: info.fieldRangeId,
      });
    }
    updates.sort((a, b) => a.r - b.r || a.c - b.c);

    // Apply from bottom-right cell to top-left cell so earlier stream offsets remain valid
    for (let uIdx = updates.length - 1; uIdx >= 0; uIdx--) {
      const u = updates[uIdx];
      const cellSpan = parsedRows[u.r].cells[u.c];
      const hitStyle = snapshot.body!.textRuns?.find(
        (tr) => tr.st <= cellSpan.contentStart && tr.ed > cellSpan.contentStart
      )?.ts;
      const rangeId = u.fieldRangeId || `tbl_fml_${tbl.tableId}_${u.r}_${u.c}`;
      const hadExistingRange = Boolean(
        u.fieldRangeId && snapshot.body!.customRanges?.some((cr) => cr.rangeId === u.fieldRangeId)
      );

      let spliced = spliceDocumentBodySpan(
        snapshot.body!,
        cellSpan.contentStart,
        cellSpan.textEndExclusive - 1,
        u.text,
        {
          ...(hadExistingRange
            ? {
                targetRangeId: rangeId,
                updatedRangeProperties: {
                  yudaoBlockKind: 'tableFormulaField',
                  fieldInstr: ` ${u.formula} `,
                  fieldSimple: true,
                  yudaoTableFormula: u.formula,
                },
              }
            : {}),
          textStyle: hitStyle,
        }
      );

      if (!hadExistingRange && u.text.length > 0) {
        if (!spliced.customRanges) spliced.customRanges = [];
        spliced.customRanges = spliced.customRanges.filter((cr) => cr.rangeId !== rangeId);
        spliced.customRanges.push({
          rangeId,
          rangeType: CustomRangeType.CUSTOM,
          startIndex: cellSpan.contentStart,
          endIndex: cellSpan.contentStart + u.text.length - 1,
          properties: {
            yudaoBlockKind: 'tableFormulaField',
            fieldInstr: ` ${u.formula} `,
            fieldSimple: true,
            yudaoTableFormula: u.formula,
          },
        });
        spliced.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
      }

      snapshot.body = spliced;
      const cellKey = `${tbl.tableId}:${u.r}:${u.c}`;
      nextCellPropsMap[cellKey] = {
        ...(nextCellPropsMap[cellKey] ?? {}),
        formula: u.formula,
      };
      metaDirty = true;
      mutated = true;
    }
  }

  if (metaDirty) {
    writeDocTemplateMetadataToSnapshot(snapshot, {
      ...meta,
      tableCellProperties: nextCellPropsMap,
    });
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

        if (fnUpper === 'ABS' || fnUpper === 'FLOOR' || fnUpper === 'CEIL' || fnUpper === 'SQRT') {
          if (rawArgs.length === 0) return null;
          const xVal = evalNumericDocExpression(rawArgs[0], values);
          if (xVal === null) return null;
          const res =
            fnUpper === 'ABS'
              ? Math.abs(xVal)
              : fnUpper === 'FLOOR'
                ? Math.floor(xVal)
                : fnUpper === 'CEIL'
                  ? Math.ceil(xVal)
                  : xVal >= 0
                    ? Math.sqrt(xVal)
                    : 0;
          built += res < 0 ? `(${res})` : String(res);
          continue;
        }

        if (fnUpper === 'POWER' || fnUpper === 'POW') {
          if (rawArgs.length < 2) return null;
          const baseVal = evalNumericDocExpression(rawArgs[0], values);
          const expVal = evalNumericDocExpression(rawArgs[1], values);
          if (baseVal === null || expVal === null) return null;
          const res = baseVal ** expVal;
          if (!Number.isFinite(res)) return null;
          built += res < 0 ? `(${res})` : String(res);
          continue;
        }

        if (fnUpper === 'LEN') {
          if (rawArgs.length === 0) return null;
          const argTrim = rawArgs[0].trim();
          let resolvedArg: unknown;
          if (
            (argTrim.startsWith("'") && argTrim.endsWith("'")) ||
            (argTrim.startsWith('"') && argTrim.endsWith('"'))
          ) {
            resolvedArg = argTrim.slice(1, -1);
          } else {
            resolvedArg = resolvePathValue(values, argTrim) ?? values[argTrim];
          }
          const lenVal = Array.isArray(resolvedArg)
            ? resolvedArg.length
            : resolvedArg == null
              ? 0
              : Array.from(String(resolvedArg)).length;
          built += String(lenVal);
          continue;
        }

        if (fnUpper === 'DATEDIFF') {
          if (rawArgs.length < 2) return null;
          const resolveDateArg = (arg: string): unknown => {
            const clean = arg.trim();
            if (
              (clean.startsWith("'") && clean.endsWith("'")) ||
              (clean.startsWith('"') && clean.endsWith('"'))
            ) {
              return clean.slice(1, -1);
            }
            if (clean.toLowerCase() === 'today') return 'today';
            return resolvePathValue(values, clean) ?? values[clean] ?? clean;
          };
          const diff = evaluateDocDateDiff(
            resolveDateArg(rawArgs[0]),
            resolveDateArg(rawArgs[1]),
            rawArgs[2] ?? 'd'
          );
          if (diff === null) return null;
          built += diff < 0 ? `(${diff})` : String(diff);
          continue;
        }

        if (fnUpper === 'COUNT' && rawArgs.length === 1) {
          const singleArg = rawArgs[0].trim();
          const direct = resolvePathValue(values, singleArg) ?? values[singleArg];
          if (Array.isArray(direct)) {
            built += String(direct.length);
            continue;
          }
          if (typeof direct === 'string') {
            const parts = direct
              .split(/[,，;；|]/)
              .map((s) => s.trim())
              .filter(Boolean);
            built += String(parts.length);
            continue;
          }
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
  extraData?: Record<string, unknown>,
  cleanFilledChrome = false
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
      const liveBody = resolveSegmentBodyInSnapshot(snapshot, ctrl.segmentId);
      if (!liveBody) continue;
      const targetRange = liveBody.customRanges?.find(
        (r) => r.rangeId === ctrl.id && r.rangeType === CustomRangeType.SDT
      );
      if (!targetRange || !ctrl.computedExpr) continue;

      const ctx = buildLiveDocFormContext(snapshot, extraData);
      const computedVal = evaluateSafeDocExpression(ctrl.computedExpr, ctx);
      if (computedVal === null) continue;

      const latestResolved = parseSdtRangeToResolved(liveBody, targetRange, ctrl.segmentId);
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

      const anchorTypo = resolveRangeAnchorTypography(liveBody, targetRange);
      const nextProps = buildSdtPropertiesFromSpec(
        { ...latestResolved, anchorTextStyle: anchorTypo },
        showingPlaceholder,
        normalizedValue
      );
      const matchedHighlight = !showingPlaceholder
        ? matchSdtHighlightRule(latestResolved.highlightRules, `${text} ${String(normalizedValue)}`)
        : undefined;
      const effectiveChrome =
        !showingPlaceholder && cleanFilledChrome
          ? (latestResolved.visualChrome ?? 'clean')
          : latestResolved.visualChrome;
      const style = computeSdtVisualStyle(
        latestResolved.kind,
        latestResolved.lock,
        showingPlaceholder,
        Boolean(latestResolved.bindingPath),
        matchedHighlight,
        effectiveChrome,
        anchorTypo,
        {
          underlineBlank: latestResolved.underlineBlank,
          minWidthPt: latestResolved.minWidthPt,
          invalidHighlight: latestResolved.invalidHighlight,
        }
      );

      const oldLen = targetRange.endIndex - targetRange.startIndex + 1;
      const updatedBody = spliceDocumentBodySpan(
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
      writeSegmentBodyInSnapshot(snapshot, updatedBody, ctrl.segmentId);

      if (!ctrl.segmentId) {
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
    ...(ctrl.options ? { options: Tools.deepClone(ctrl.options) } : {}),
    ...(ctrl.checkboxMarkType ? { checkboxMarkType: ctrl.checkboxMarkType } : {}),
    ...(ctrl.layoutDirection ? { layoutDirection: ctrl.layoutDirection } : {}),
    highlightRules: ctrl.highlightRules ? Tools.deepClone(ctrl.highlightRules) : undefined,
    visibleIf: ctrl.visibleIf,
    computedExpr: ctrl.computedExpr,
    min: ctrl.min,
    max: ctrl.max,
    zoneLock: ctrl.zoneLock,
    visualChrome: ctrl.visualChrome,
    prefix: ctrl.prefix,
    postfix: ctrl.postfix,
    ...(ctrl.preText !== undefined ? { preText: ctrl.preText } : {}),
    ...(ctrl.postText !== undefined ? { postText: ctrl.postText } : {}),
    ...(ctrl.minWidthPt !== undefined ? { minWidthPt: ctrl.minWidthPt } : {}),
    ...(ctrl.underlineBlank !== undefined ? { underlineBlank: ctrl.underlineBlank } : {}),
    ...(ctrl.pasteDisabled !== undefined ? { pasteDisabled: ctrl.pasteDisabled } : {}),
    ...(ctrl.hint !== undefined ? { hint: ctrl.hint } : {}),
    ...(ctrl.calculatorEnabled !== undefined ? { calculatorEnabled: ctrl.calculatorEnabled } : {}),
    ...(ctrl.minLength !== undefined ? { minLength: ctrl.minLength } : {}),
    ...(ctrl.maxLength !== undefined ? { maxLength: ctrl.maxLength } : {}),
    ...(ctrl.integer !== undefined ? { integer: ctrl.integer } : {}),
    ...(ctrl.precision !== undefined ? { precision: ctrl.precision } : {}),
    ...(ctrl.minDate ? { minDate: ctrl.minDate } : {}),
    ...(ctrl.maxDate ? { maxDate: ctrl.maxDate } : {}),
    ...(ctrl.minChecked !== undefined ? { minChecked: ctrl.minChecked } : {}),
    ...(ctrl.maxChecked !== undefined ? { maxChecked: ctrl.maxChecked } : {}),
    ...(ctrl.widthPt !== undefined ? { widthPt: ctrl.widthPt } : {}),
    ...(ctrl.heightPt !== undefined ? { heightPt: ctrl.heightPt } : {}),
    validatorPreset: ctrl.validatorPreset,
    validatorPattern: ctrl.validatorPattern,
    validatorMessage: ctrl.validatorMessage,
    editableRoles: ctrl.editableRoles ? [...ctrl.editableRoles] : undefined,
    ...(ctrl.templateText !== undefined ? { templateText: ctrl.templateText } : {}),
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
  const liveControls = listDocSdtControls(nextSnapshot).filter((c) => !c.segmentId);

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
  const cleanText = rawStream.replace(
    /[\r\n\u200B-\u200D\uFEFF\uFFFC\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,
    ''
  );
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
      ? c.value === true || (typeof c.value === 'string' && c.value.trim() !== '')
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

/**
 * Inspects an `IDocumentData` Word template across `body`, all `headers`, and all `footers`
 * to summarize bound dataset codes, SDT controls, `${...}` / `#{...}` inline placeholders,
 * `tableRowLoops`, template metadata keys, and dynamic `PAGE` / `NUMPAGES` fields.
 */
export function summarizeDocTemplate(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocTemplateSummary {
  const bindings: IDocTemplateBindingEntry[] = [];
  const datasetCodeSet = new Set<string>();
  let sdtCount = 0;
  let placeholderCount = 0;
  let hasDynamicPageFields = false;

  const scanStory = (
    storyBody: IDocumentBody | undefined,
    scope: 'body' | 'header' | 'footer',
    segmentId?: string
  ) => {
    if (!storyBody) return;
    const customRanges = storyBody.customRanges ?? [];
    for (const r of customRanges) {
      const fldInstr = extractDocFieldInstruction(r);
      if (fldInstr && isDynamicPageFieldInstruction(fldInstr)) {
        hasDynamicPageFields = true;
      }
      if (r.rangeType !== CustomRangeType.SDT) continue;
      const resolved = parseSdtRangeToResolved(storyBody, r, segmentId);
      if (!resolved) continue;
      sdtCount++;
      if (resolved.kind === 'group' && !resolved.bindingPath) continue;
      const rawKey = (resolved.bindingPath || resolved.tag || '').trim();
      if (!rawKey) continue;
      const parsed = parseDocBindingKey(rawKey);
      if (parsed.datasetCode) {
        datasetCodeSet.add(parsed.datasetCode);
      }
      bindings.push({
        source: 'sdt',
        scope,
        ...(segmentId ? { segmentId } : {}),
        rawKey: parsed.rawKey,
        ...(parsed.datasetCode ? { datasetCode: parsed.datasetCode } : {}),
        fieldPath: parsed.fieldPath,
        controlId: resolved.id,
        controlType: resolved.kind,
      });
    }

    const placeholders = extractDocInlinePlaceholders(storyBody.dataStream ?? '', 'both');
    for (const ph of placeholders) {
      placeholderCount++;
      if (ph.datasetCode) {
        datasetCodeSet.add(ph.datasetCode);
      }
      bindings.push({
        source: 'placeholder',
        scope,
        ...(segmentId ? { segmentId } : {}),
        rawKey: ph.rawKey,
        ...(ph.datasetCode ? { datasetCode: ph.datasetCode } : {}),
        fieldPath: ph.fieldPath,
      });
    }
  };

  scanStory(snapshot?.body, 'body');
  for (const [segId, hdr] of Object.entries(snapshot?.headers ?? {})) {
    scanStory(hdr?.body, 'header', segId);
  }
  for (const [segId, ftr] of Object.entries(snapshot?.footers ?? {})) {
    scanStory(ftr?.body, 'footer', segId);
  }

  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const tableRowLoops: IDocTableRowLoop[] = Object.values(meta.tableRowLoops ?? {}).map((cfg) =>
    Tools.deepClone(cfg)
  );
  for (const loop of tableRowLoops) {
    if (loop.listKey?.trim()) {
      const parsedLoop = parseDocBindingKey(loop.listKey);
      const code = parsedLoop.datasetCode || parsedLoop.fieldPath;
      if (code) datasetCodeSet.add(code);
    }
  }

  const metadataKeys = Object.keys(meta).filter(
    (k) => (meta as Record<string, unknown>)[k] !== undefined
  );

  return {
    datasetCodes: Array.from(datasetCodeSet),
    bindings,
    tableRowLoops,
    metadataKeys,
    sdtCount,
    placeholderCount,
    hasDynamicPageFields,
  };
}
