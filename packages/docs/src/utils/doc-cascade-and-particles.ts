import {
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  Tools,
} from '@univerjs/core';
import type {
  DocMacroResolver,
  DocSdtLockPolicy,
  DocSeparatorDashStyle,
  IDocAddGraffitiStrokeSpec,
  IDocCascadeEvaluationResult,
  IDocCascadeRule,
  IDocCascadeTarget,
  IDocCascadeTargetEffects,
  IDocControlCascadeBaseline,
  IDocEmbedBlock,
  IDocGraffitiStroke,
  IDocInsertEmbedBlockSpec,
  IDocResolvedSdtControl,
  IDocStyledSeparatorEntry,
} from '../types/doc-sdt';
import {
  getCollapsedHeadingsFromSnapshot,
  toggleHeadingCollapseInSnapshot,
} from './doc-layout-and-typography';
import {
  encodeUtf8Base64DataUri,
  insertInlineDrawingIntoSnapshot,
} from './doc-medical-and-blocks';
import {
  buildLiveDocFormContext,
  buildSdtPropertiesFromSpec,
  computeSdtVisualStyle,
  evaluateComputedSdtControlsInPlace,
  evaluateDocDateDiff,
  evaluateSafeDocExpression,
  extractDocCatalog,
  formatSdtDisplayText,
  getLocalTodayIso,
  insertSdtControlIntoBody,
  listDocSdtControls,
  matchSdtHighlightRule,
  parseIsoDateForExpr,
  parseSdtRangeToResolved,
  readDocTemplateMetadataFromSnapshot,
  resolvePathValue,
  resolveRangeAnchorTypography,
  shiftTrackRevisions,
  spliceDocumentBodySpan,
  toControlSpecSnapshot,
  writeDocTemplateMetadataToSnapshot,
} from './doc-sdt-utils';
import {
  attachDrawingMetaRangeOnBody,
  clampSafeInsertOffset,
  removeInlineDrawingBlockFromBody,
  spliceMultiParagraphBodySpan,
} from './doc-v204-enhancements';

export const MAX_CASCADE_ITERATIONS = 10;

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

// ============================================================================
// 1. Declarative Control Cascade Engine (`IDocCascadeRule`)
// ============================================================================

type CascadeToken =
  | { kind: 'lparen' }
  | { kind: 'rparen' }
  | { kind: 'lbracket' }
  | { kind: 'rbracket' }
  | { kind: 'comma' }
  | { kind: 'and' }
  | { kind: 'or' }
  | { kind: 'not' }
  | { kind: 'in'; negated?: boolean }
  | { kind: 'op'; value: '===' | '!==' | '==' | '!=' | '>=' | '<=' | '>' | '<' }
  | { kind: 'string'; value: string }
  | { kind: 'number'; value: number }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'ident'; value: string };

function tokenizeCascadeCondition(expr: string): CascadeToken[] {
  const tokens: CascadeToken[] = [];
  let i = 0;
  const n = expr.length;

  while (i < n) {
    const ch = expr[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '(') {
      tokens.push({ kind: 'lparen' });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ kind: 'rparen' });
      i++;
      continue;
    }
    if (ch === '[') {
      tokens.push({ kind: 'lbracket' });
      i++;
      continue;
    }
    if (ch === ']') {
      tokens.push({ kind: 'rbracket' });
      i++;
      continue;
    }
    if (ch === ',') {
      tokens.push({ kind: 'comma' });
      i++;
      continue;
    }
    if (expr.startsWith('&&', i)) {
      tokens.push({ kind: 'and' });
      i += 2;
      continue;
    }
    if (expr.startsWith('||', i)) {
      tokens.push({ kind: 'or' });
      i += 2;
      continue;
    }
    if (expr.startsWith('===', i)) {
      tokens.push({ kind: 'op', value: '===' });
      i += 3;
      continue;
    }
    if (expr.startsWith('!==', i)) {
      tokens.push({ kind: 'op', value: '!==' });
      i += 3;
      continue;
    }
    if (expr.startsWith('==', i)) {
      tokens.push({ kind: 'op', value: '==' });
      i += 2;
      continue;
    }
    if (expr.startsWith('!=', i)) {
      tokens.push({ kind: 'op', value: '!=' });
      i += 2;
      continue;
    }
    if (expr.startsWith('>=', i)) {
      tokens.push({ kind: 'op', value: '>=' });
      i += 2;
      continue;
    }
    if (expr.startsWith('<=', i)) {
      tokens.push({ kind: 'op', value: '<=' });
      i += 2;
      continue;
    }
    if (ch === '>') {
      tokens.push({ kind: 'op', value: '>' });
      i++;
      continue;
    }
    if (ch === '<') {
      tokens.push({ kind: 'op', value: '<' });
      i++;
      continue;
    }
    if (ch === '!') {
      tokens.push({ kind: 'not' });
      i++;
      continue;
    }
    if (ch === '"' || ch === "'") {
      const quote = ch;
      i++;
      let buf = '';
      while (i < n && expr[i] !== quote) {
        if (expr[i] === '\\' && i + 1 < n) {
          i++;
          buf += expr[i];
        } else {
          buf += expr[i];
        }
        i++;
      }
      if (i < n && expr[i] === quote) i++;
      tokens.push({ kind: 'string', value: buf });
      continue;
    }
    if (
      (ch >= '0' && ch <= '9') ||
      (ch === '-' && i + 1 < n && expr[i + 1] >= '0' && expr[i + 1] <= '9')
    ) {
      const start = i;
      if (expr[i] === '-') i++;
      while (i < n && ((expr[i] >= '0' && expr[i] <= '9') || expr[i] === '.')) {
        i++;
      }
      // Check if it looks like a bare ISO date literal `2026-01-15`
      if (expr[i] === '-' && /^\d{4}-\d{1,2}-\d{1,2}/.test(expr.slice(start))) {
        const dateMatch = expr.slice(start).match(/^\d{4}-\d{1,2}-\d{1,2}/)!;
        i = start + dateMatch[0].length;
        tokens.push({ kind: 'string', value: dateMatch[0] });
        continue;
      }
      tokens.push({ kind: 'number', value: Number(expr.slice(start, i)) });
      continue;
    }

    const idStart = i;
    while (
      i < n &&
      !/[\s()[\],!&|=<>'"]/.test(expr[i])
    ) {
      i++;
    }
    const word = expr.slice(idStart, i);
    if (!word) {
      i++;
      continue;
    }
    const lower = word.toLowerCase();
    if (word === 'true') {
      tokens.push({ kind: 'boolean', value: true });
    } else if (word === 'false') {
      tokens.push({ kind: 'boolean', value: false });
    } else if (lower === 'in') {
      const prev = tokens[tokens.length - 1];
      if (prev?.kind === 'not') {
        tokens.pop();
        tokens.push({ kind: 'in', negated: true });
      } else {
        tokens.push({ kind: 'in', negated: false });
      }
    } else if (lower === 'not') {
      tokens.push({ kind: 'not' });
    } else {
      tokens.push({ kind: 'ident', value: word });
    }
  }

  return tokens;
}

function parseNumericCandidate(val: unknown): number {
  if (typeof val === 'number') return val;
  if (typeof val === 'boolean') return val ? 1 : 0;
  if (typeof val === 'string') {
    const cleaned = val.replace(/[¥￥$,，\s]/g, '').trim();
    if (!cleaned) return Number.NaN;
    return Number(cleaned);
  }
  return Number.NaN;
}

function isCascadeValueEmpty(val: unknown): boolean {
  if (val === null || val === undefined || val === false) return true;
  if (Array.isArray(val)) return val.length === 0;
  if (typeof val === 'string') return val.trim() === '';
  return false;
}

/**
 * Evaluates a declarative cascade condition expression (supporting `&&`, `||`, `!`, `in [...]`,
 * `'today'`, `datediff`, `empty`, `notEmpty`, `len`, `count`, `contains`, `floor`, `ceil`, `power`, `sqrt`, `if`)
 * against the live document SDT & dataset context without `eval` or `Function`.
 */
export function evaluateCascadeCondition(
  conditionExpr: string,
  context: Record<string, unknown>
): boolean {
  const trimmed = (conditionExpr || '').trim();
  if (!trimmed) return false;

  const tokens = tokenizeCascadeCondition(trimmed);
  if (tokens.length === 0) return false;
  let pos = 0;

  const displayMap = (context.__displayMap ?? {}) as Record<string, string>;

  const isTruthyValue = (val: unknown): boolean => {
    if (val === null || val === undefined) return false;
    if (typeof val === 'boolean') return val;
    if (typeof val === 'number') return val !== 0 && !Number.isNaN(val);
    if (Array.isArray(val)) return val.length > 0;
    const str = String(val).trim();
    return Boolean(str && str !== 'false' && str !== '0');
  };

  const evaluateFunctionCall = (
    fnName: string,
    args: Array<{ raw: unknown; altDisplay?: string }>
  ): { raw: unknown; altDisplay?: string } => {
    const lower = fnName.toLowerCase();
    const arg0 = args[0]?.raw;
    const arg1 = args[1]?.raw;

    if (lower === 'empty') {
      return { raw: isCascadeValueEmpty(arg0) };
    }
    if (lower === 'notempty' || lower === 'not_empty') {
      return { raw: !isCascadeValueEmpty(arg0) };
    }
    if (lower === 'len' || lower === 'length') {
      if (Array.isArray(arg0)) return { raw: arg0.length };
      return { raw: arg0 == null ? 0 : Array.from(String(arg0)).length };
    }
    if (lower === 'count') {
      if (args.length === 1) {
        if (Array.isArray(arg0)) return { raw: arg0.length };
        if (typeof arg0 === 'string') {
          return {
            raw: arg0
              .split(/[,，;；|]/)
              .map((s) => s.trim())
              .filter(Boolean).length,
          };
        }
      }
      return { raw: args.filter((a) => !isCascadeValueEmpty(a.raw)).length };
    }
    if (lower === 'contains') {
      const needle = arg1 == null ? '' : String(arg1).trim();
      if (!needle) return { raw: false };
      if (Array.isArray(arg0)) {
        return { raw: arg0.some((item) => String(item).trim() === needle) };
      }
      const hay = arg0 == null ? '' : String(arg0);
      const alt = args[0]?.altDisplay ?? '';
      return { raw: hay.includes(needle) || alt.includes(needle) };
    }
    if (lower === 'datediff') {
      const unitStr = args[2]?.raw != null ? String(args[2].raw) : 'd';
      const diff = evaluateDocDateDiff(arg0, arg1, unitStr);
      return { raw: diff ?? 0 };
    }
    if (lower === 'floor') {
      const n = parseNumericCandidate(arg0);
      return { raw: Number.isNaN(n) ? 0 : Math.floor(n) };
    }
    if (lower === 'ceil') {
      const n = parseNumericCandidate(arg0);
      return { raw: Number.isNaN(n) ? 0 : Math.ceil(n) };
    }
    if (lower === 'sqrt') {
      const n = parseNumericCandidate(arg0);
      return { raw: Number.isNaN(n) || n < 0 ? 0 : Math.sqrt(n) };
    }
    if (lower === 'power' || lower === 'pow') {
      const b = parseNumericCandidate(arg0);
      const e = parseNumericCandidate(arg1);
      return { raw: Number.isNaN(b) || Number.isNaN(e) ? 0 : b ** e };
    }
    if (lower === 'if') {
      const condOk = isTruthyValue(arg0);
      return condOk ? (args[1] ?? { raw: '' }) : (args[2] ?? { raw: '' });
    }
    return { raw: undefined };
  };

  const parseValueExpr = (): { raw: unknown; altDisplay?: string } => {
    const tok = tokens[pos];
    if (!tok) return { raw: undefined };

    if (tok.kind === 'string') {
      pos++;
      if (tok.value.toLowerCase() === 'today') {
        return { raw: getLocalTodayIso() };
      }
      return { raw: tok.value };
    }
    if (tok.kind === 'number' || tok.kind === 'boolean') {
      pos++;
      return { raw: tok.value };
    }
    if (tok.kind === 'lbracket') {
      pos++;
      const arr: unknown[] = [];
      while (pos < tokens.length && tokens[pos]?.kind !== 'rbracket') {
        if (tokens[pos]?.kind === 'comma') {
          pos++;
          continue;
        }
        const item = parseValueExpr();
        arr.push(item.raw);
      }
      if (tokens[pos]?.kind === 'rbracket') pos++;
      return { raw: arr };
    }
    if (tok.kind === 'ident') {
      pos++;
      if (tok.value.toLowerCase() === 'today') {
        return { raw: getLocalTodayIso() };
      }
      if (tokens[pos]?.kind === 'lparen') {
        pos++;
        const fnArgs: Array<{ raw: unknown; altDisplay?: string }> = [];
        while (pos < tokens.length && tokens[pos]?.kind !== 'rparen') {
          if (tokens[pos]?.kind === 'comma') {
            pos++;
            continue;
          }
          // Support boolean sub-condition as arg0 of `if(...)`
          if (tok.value.toLowerCase() === 'if' && fnArgs.length === 0) {
            const subCond = parseOr();
            fnArgs.push({ raw: subCond });
          } else {
            fnArgs.push(parseValueExpr());
          }
        }
        if (tokens[pos]?.kind === 'rparen') pos++;
        return evaluateFunctionCall(tok.value, fnArgs);
      }
      // Check if ident contains arithmetic operators like `a+b`
      if (/[+\-*/]/.test(tok.value) && !Object.prototype.hasOwnProperty.call(context, tok.value)) {
        const evalNum = evaluateSafeDocExpression(tok.value, context);
        if (evalNum !== null) {
          return { raw: Number(evalNum) };
        }
      }
      const resolved = resolvePathValue(context, tok.value);
      const val = resolved !== undefined ? resolved : context[tok.value];
      return {
        raw: val,
        altDisplay: displayMap[tok.value],
      };
    }
    pos++;
    return { raw: undefined };
  };

  const valuesMatch = (
    left: { raw: unknown; altDisplay?: string },
    right: { raw: unknown; altDisplay?: string }
  ): boolean => {
    const leftStr = left.raw == null ? '' : String(left.raw).trim();
    const rightStr = right.raw == null ? '' : String(right.raw).trim();
    const numL = parseNumericCandidate(left.raw);
    const numR = parseNumericCandidate(right.raw);
    const numericEqual =
      !Number.isNaN(numL) &&
      !Number.isNaN(numR) &&
      leftStr !== '' &&
      rightStr !== '' &&
      numL === numR;
    const stringEqual =
      leftStr === rightStr ||
      (typeof left.altDisplay === 'string' && left.altDisplay.trim() === rightStr) ||
      (typeof right.altDisplay === 'string' && right.altDisplay.trim() === leftStr);
    return stringEqual || numericEqual;
  };

  const parsePrimary = (): boolean => {
    const cur = tokens[pos];
    if (!cur) return false;

    if (cur.kind === 'not') {
      pos++;
      return !parsePrimary();
    }

    if (cur.kind === 'lparen') {
      pos++;
      const inner = parseOr();
      if (tokens[pos]?.kind === 'rparen') pos++;
      return inner;
    }

    const left = parseValueExpr();
    const maybeOp = tokens[pos];

    if (maybeOp?.kind === 'in') {
      pos++;
      const right = parseValueExpr();
      const list = Array.isArray(right.raw)
        ? right.raw
        : typeof right.raw === 'string'
          ? right.raw.split(/[,，]/).map((s) => s.trim())
          : [];
      // Also support multi-value comma-separated left operand (e.g. checkbox/multiSelect)
      const hit = list.some((item) => valuesMatch(left, { raw: item }));
      return maybeOp.negated ? !hit : hit;
    }

    if (maybeOp?.kind === 'op') {
      pos++;
      const right = parseValueExpr();
      const op = maybeOp.value;

      if (op === '==' || op === '===' || op === '!=' || op === '!==') {
        const eq = valuesMatch(left, right);
        return op === '==' || op === '===' ? eq : !eq;
      }

      const leftNum = parseNumericCandidate(left.raw);
      const rightNum = parseNumericCandidate(right.raw);
      if (!Number.isNaN(leftNum) && !Number.isNaN(rightNum)) {
        if (op === '>=') return leftNum >= rightNum;
        if (op === '<=') return leftNum <= rightNum;
        if (op === '>') return leftNum > rightNum;
        if (op === '<') return leftNum < rightNum;
      }

      const dL = parseIsoDateForExpr(left.raw);
      const dR = parseIsoDateForExpr(right.raw);
      if (dL && dR) {
        if (op === '>=') return dL.getTime() >= dR.getTime();
        if (op === '<=') return dL.getTime() <= dR.getTime();
        if (op === '>') return dL.getTime() > dR.getTime();
        if (op === '<') return dL.getTime() < dR.getTime();
      }
      return false;
    }

    return isTruthyValue(left.raw);
  };

  const parseAnd = (): boolean => {
    let left = parsePrimary();
    while (tokens[pos]?.kind === 'and') {
      pos++;
      const right = parsePrimary();
      left = left && right;
    }
    return left;
  };

  const parseOr = (): boolean => {
    let left = parseAnd();
    while (tokens[pos]?.kind === 'or') {
      pos++;
      const right = parseAnd();
      left = left || right;
    }
    return left;
  };

  return parseOr();
}

function doesRuleTargetMatchControl(
  target: { controlId?: string; conceptId?: string },
  ctrl: { id: string; tag?: string; conceptId?: string }
): boolean {
  if (target.controlId && (ctrl.id === target.controlId || ctrl.tag === target.controlId)) {
    return true;
  }
  if (target.conceptId && ctrl.conceptId && ctrl.conceptId === target.conceptId) {
    return true;
  }
  return false;
}

interface IDesiredControlCascadeState {
  required: boolean;
  lock: DocSdtLockPolicy;
  deletable: boolean;
  visible: boolean;
  setValue?: string | boolean;
}

function computeLockFromDisabledAndDeletable(
  baselineLock: DocSdtLockPolicy,
  disabled: boolean | undefined,
  deletable: boolean
): DocSdtLockPolicy {
  if (disabled === true) {
    return !deletable || baselineLock === 'sdtLocked' || baselineLock === 'sdtContentLocked'
      ? 'sdtContentLocked'
      : 'contentLocked';
  }
  if (disabled === false) {
    if (!deletable) return 'sdtLocked';
    if (baselineLock === 'contentLocked' || baselineLock === 'sdtContentLocked') {
      return 'unlocked';
    }
    return baselineLock;
  }
  // `disabled` not specified by rule; adjust deletion lock if `deletable` changed
  if (!deletable) {
    if (baselineLock === 'unlocked') return 'sdtLocked';
    if (baselineLock === 'contentLocked') return 'sdtContentLocked';
    return baselineLock;
  }
  return baselineLock;
}

function findHeadingParagraphIndexByTitle(
  snapshot: IDocumentData,
  headingTitle: string
): number {
  const cleanTarget = headingTitle.trim();
  if (!cleanTarget || !snapshot.body?.paragraphs?.length) return -1;
  const sortedParas: IParagraph[] = [...snapshot.body.paragraphs].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  const catalog = extractDocCatalog(snapshot);
  const hitCatalog = catalog.find(
    (item) => item.title === cleanTarget || item.title.includes(cleanTarget)
  );
  if (hitCatalog) {
    const idx = sortedParas.findIndex((p) => p.startIndex >= hitCatalog.startIndex);
    if (idx >= 0) return idx;
  }
  for (let i = 0; i < sortedParas.length; i++) {
    const st = i === 0 ? 0 : sortedParas[i - 1].startIndex + 1;
    const text = snapshot.body.dataStream
      .slice(st, sortedParas[i].startIndex)
      .replace(/[\r\n\u0000-\u001F]/g, '')
      .trim();
    if (text === cleanTarget) return i;
  }
  return -1;
}

/**
 * Evaluates all `IDocCascadeRule` definitions on `snapshot` in-place with baseline property snapshots
 * (so flipping `conditionExpr` back to `false` losslessly restores original `required` / `lock` / `deletable` / `visible` states)
 * and a `MAX_CASCADE_ITERATIONS = 10` cycle guard!
 */
export function evaluateDocCascadeRulesInPlace(
  snapshot: IDocumentData,
  extraData?: Record<string, unknown>
): Omit<IDocCascadeEvaluationResult, 'snapshot'> {
  if (!snapshot.body) {
    return {
      iterations: 0,
      hitMaxIterations: false,
      appliedRuleIds: [],
      changed: false,
    };
  }

  const initialMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  const rules = initialMeta.cascadeRules ?? [];
  const baselines: Record<string, IDocControlCascadeBaseline> = Tools.deepClone(
    initialMeta.cascadeBaselines ?? {}
  );
  const headingBaselines: Record<string, { collapsed: boolean }> = Tools.deepClone(
    initialMeta.cascadeHeadingBaselines ?? {}
  );

  if (
    rules.length === 0 &&
    Object.keys(baselines).length === 0 &&
    Object.keys(headingBaselines).length === 0
  ) {
    return {
      iterations: 0,
      hitMaxIterations: false,
      appliedRuleIds: [],
      changed: false,
    };
  }

  let totalIterations = 0;
  let hitMaxIterations = false;
  let anyChanged = false;
  let lastAppliedRuleIds: string[] = [];

  for (let iter = 1; iter <= MAX_CASCADE_ITERATIONS; iter++) {
    totalIterations = iter;
    let iterChanged = false;
    const iterApplied: string[] = [];

    const liveControls: IDocResolvedSdtControl[] = listDocSdtControls(snapshot).filter(
      (c) => !c.segmentId
    );

    // 1. Capture baseline snapshots for any live control targeted by any rule or `elseActions` (before first cascade mutation)
    liveControls.forEach((ctrl, idx) => {
      const isTargeted = rules.some(
        (rule) =>
          rule.targets.some((t) => doesRuleTargetMatchControl(t, ctrl)) ||
          (rule.elseActions ?? []).some((t) => doesRuleTargetMatchControl(t, ctrl))
      );
      if (!isTargeted && !baselines[ctrl.id]) return;

      const prevCtrl = idx > 0 ? liveControls[idx - 1] : undefined;
      if (!baselines[ctrl.id]) {
        baselines[ctrl.id] = {
          controlId: ctrl.id,
          ...(ctrl.conceptId ? { conceptId: ctrl.conceptId } : {}),
          required: Boolean(ctrl.required),
          lock: ctrl.lock,
          deletable: ctrl.deletable !== undefined ? Boolean(ctrl.deletable) : true,
          visible: true,
          cachedSdtSpec: toControlSpecSnapshot(ctrl),
          cachedSdtValue: ctrl.showingPlaceholder ? '' : ctrl.value,
          anchorOffset: ctrl.startIndex,
          ...(prevCtrl ? { afterControlId: prevCtrl.id } : {}),
        };
      } else {
        // Keep latest value & anchor position synced while visible
        const existingBase = baselines[ctrl.id];
        if (ctrl.conceptId) existingBase.conceptId = ctrl.conceptId;
        existingBase.cachedSdtValue = ctrl.showingPlaceholder ? '' : ctrl.value;
        existingBase.anchorOffset = ctrl.startIndex;
        if (!existingBase.afterControlId && prevCtrl) {
          existingBase.afterControlId = prevCtrl.id;
        }
        existingBase.cachedSdtSpec = {
          ...toControlSpecSnapshot(ctrl),
          required: existingBase.required,
          lock: existingBase.lock,
          deletable: existingBase.deletable,
        };
      }
    });

    // Capture heading baselines for any `headingTitle` targets (including `elseActions`)
    const currentCollapsed = getCollapsedHeadingsFromSnapshot(snapshot);
    for (const rule of rules) {
      for (const t of [...rule.targets, ...(rule.elseActions ?? [])]) {
        if (t.headingTitle && !headingBaselines[t.headingTitle]) {
          const isCurrentlyCollapsed = currentCollapsed.some(
            (h) => h.title === t.headingTitle || h.title.includes(t.headingTitle!)
          );
          headingBaselines[t.headingTitle] = { collapsed: isCurrentlyCollapsed };
        }
      }
    }

    // 2. Initialize desired state from baseline for every tracked control & heading
    const desiredMap = new Map<string, IDesiredControlCascadeState>();
    for (const [ctrlId, base] of Object.entries(baselines)) {
      desiredMap.set(ctrlId, {
        required: base.required,
        lock: base.lock,
        deletable: base.deletable,
        visible: base.visible,
      });
    }

    const desiredHeadingCollapsed = new Map<string, boolean>();
    for (const [hTitle, hBase] of Object.entries(headingBaselines)) {
      desiredHeadingCollapsed.set(hTitle, hBase.collapsed);
    }

    // 3. Evaluate all rules against live context and overlay matching effects (or `elseEffects` / `elseActions`)
    const metaForCtx = readDocTemplateMetadataFromSnapshot(snapshot);
    const evalCtx = buildLiveDocFormContext(snapshot, {
      ...(metaForCtx.sampleData ?? {}),
      ...(extraData ?? {}),
    });

    const applyTargetEffectToDesired = (
      target: Pick<IDocCascadeTarget, 'controlId' | 'conceptId' | 'headingTitle'>,
      eff: IDocCascadeTargetEffects
    ) => {
      for (const [ctrlId, base] of Object.entries(baselines)) {
        const liveCtrl = liveControls.find((c) => c.id === ctrlId);
        const candidate = {
          id: ctrlId,
          tag: liveCtrl?.tag ?? base.cachedSdtSpec?.tag,
          conceptId: liveCtrl?.conceptId ?? base.conceptId ?? base.cachedSdtSpec?.conceptId,
        };
        if (!doesRuleTargetMatchControl(target, candidate)) continue;

        const curDesired = desiredMap.get(ctrlId)!;
        let activeDisabled: boolean | undefined;
        if (eff.hide !== undefined) {
          curDesired.visible = !eff.hide;
        }
        if (eff.required !== undefined) {
          curDesired.required = Boolean(eff.required);
        }
        if (eff.deletable !== undefined) {
          curDesired.deletable = Boolean(eff.deletable);
        }
        if (eff.disabled !== undefined) {
          activeDisabled = Boolean(eff.disabled);
        }
        if (eff.disabled !== undefined || eff.deletable !== undefined) {
          curDesired.lock = computeLockFromDisabledAndDeletable(
            base.lock,
            activeDisabled,
            curDesired.deletable
          );
        }
        if (eff.setValue !== undefined) {
          curDesired.setValue = eff.setValue;
        }
      }

      if (target.headingTitle && eff.hide !== undefined) {
        desiredHeadingCollapsed.set(target.headingTitle, Boolean(eff.hide));
      }
    };

    for (const rule of rules) {
      const matched = evaluateCascadeCondition(rule.conditionExpr, evalCtx);
      if (matched) {
        iterApplied.push(rule.id);
        for (const target of rule.targets) {
          applyTargetEffectToDesired(target, target.effects);
        }
      } else {
        let hadElse = false;
        for (const target of rule.targets) {
          const fallbackEff = target.elseEffects ?? rule.elseEffects;
          if (fallbackEff) {
            applyTargetEffectToDesired(target, fallbackEff);
            hadElse = true;
          }
        }
        for (const elseAct of rule.elseActions ?? []) {
          applyTargetEffectToDesired(elseAct, elseAct.effects);
          hadElse = true;
        }
        if (hadElse) {
          iterApplied.push(`${rule.id}:else`);
        }
      }
    }

    lastAppliedRuleIds = iterApplied;

    // 4a. Restore controls whose `desired.visible === true` when currently hidden from `snapshot.body`
    for (const [ctrlId, desired] of desiredMap.entries()) {
      if (!desired.visible) continue;
      const base = baselines[ctrlId];
      const existsInBody = snapshot.body!.customRanges?.some(
        (r) => r.rangeId === ctrlId && r.rangeType === CustomRangeType.SDT
      );
      if (!existsInBody && base?.cachedSdtSpec) {
        const body = snapshot.body!;
        const maxOffset = Math.max(0, body.dataStream.length - 2);
        let restoreAt = Math.min(Math.max(0, base.anchorOffset ?? maxOffset), maxOffset);
        if (base.afterControlId) {
          const afterRange = body.customRanges?.find((r) => r.rangeId === base.afterControlId);
          if (afterRange && restoreAt <= afterRange.endIndex) {
            restoreAt = Math.min(afterRange.endIndex + 1, maxOffset);
          }
        }
        for (const existing of body.customRanges ?? []) {
          if (restoreAt > existing.startIndex && restoreAt <= existing.endIndex) {
            restoreAt = Math.min(existing.endIndex + 1, maxOffset);
          }
        }

        const valToRestore =
          desired.setValue !== undefined ? desired.setValue : base.cachedSdtValue;
        const inserted = insertSdtControlIntoBody(
          body,
          restoreAt,
          {
            ...base.cachedSdtSpec,
            id: ctrlId,
            required: desired.required,
            lock: desired.lock,
            deletable: desired.deletable,
          },
          valToRestore
        );
        snapshot.body = inserted.body;
        iterChanged = true;
        anyChanged = true;
      }
    }

    // 4b. Apply property/value updates on visible live controls
    for (const [ctrlId, desired] of desiredMap.entries()) {
      if (!desired.visible) continue;
      const body = snapshot.body!;
      const range = body.customRanges?.find(
        (r) => r.rangeId === ctrlId && r.rangeType === CustomRangeType.SDT
      );
      if (!range) continue;
      const resolved = parseSdtRangeToResolved(body, range);
      if (!resolved) continue;

      const curDeletable = resolved.deletable !== undefined ? Boolean(resolved.deletable) : true;
      const wantValChange =
        desired.setValue !== undefined && String(resolved.value) !== String(desired.setValue);
      const propsDiffer =
        Boolean(resolved.required) !== desired.required ||
        resolved.lock !== desired.lock ||
        curDeletable !== desired.deletable ||
        wantValChange;

      if (!propsDiffer) continue;

      const anchorTypo = resolveRangeAnchorTypography(body, range);
      const mergedSpec = {
        ...resolved,
        required: desired.required,
        lock: desired.lock,
        deletable: desired.deletable,
        anchorTextStyle: anchorTypo,
      };
      const effectiveRawVal =
        desired.setValue !== undefined
          ? desired.setValue
          : mergedSpec.kind === 'checkbox'
            ? mergedSpec.listItems?.length
              ? String(resolved.value)
              : Boolean(resolved.checked)
            : resolved.showingPlaceholder
              ? ''
              : resolved.value;

      const { text, showingPlaceholder, normalizedValue } = formatSdtDisplayText(
        mergedSpec,
        effectiveRawVal
      );
      const nextProps = buildSdtPropertiesFromSpec(mergedSpec, showingPlaceholder, normalizedValue);
      const matchedHighlight = !showingPlaceholder
        ? matchSdtHighlightRule(mergedSpec.highlightRules, `${text} ${String(normalizedValue)}`)
        : undefined;
      const style = computeSdtVisualStyle(
        mergedSpec.kind,
        mergedSpec.lock,
        showingPlaceholder,
        Boolean(mergedSpec.bindingPath),
        matchedHighlight,
        mergedSpec.visualChrome,
        anchorTypo,
        {
          underlineBlank: mergedSpec.underlineBlank,
          minWidthPt: mergedSpec.minWidthPt,
          invalidHighlight: mergedSpec.invalidHighlight,
        }
      );

      snapshot.body = spliceDocumentBodySpan(body, range.startIndex, range.endIndex, text, {
        targetRangeId: ctrlId,
        updatedRangeProperties: nextProps,
        textStyle: style,
      });
      iterChanged = true;
      anyChanged = true;
    }

    // 4c. Hide controls where `desired.visible === false` and currently present in `snapshot.body`
    for (const [ctrlId, desired] of desiredMap.entries()) {
      if (desired.visible) continue;
      const body = snapshot.body!;
      const range = body.customRanges?.find(
        (r) => r.rangeId === ctrlId && r.rangeType === CustomRangeType.SDT
      );
      if (!range) continue;
      const resolved = parseSdtRangeToResolved(body, range);
      const base = baselines[ctrlId];
      if (resolved && base) {
        base.cachedSdtSpec = {
          ...toControlSpecSnapshot(resolved),
          required: base.required,
          lock: base.lock,
          deletable: base.deletable,
        };
        base.cachedSdtValue = resolved.showingPlaceholder ? '' : resolved.value;
        base.anchorOffset = range.startIndex;
      }
      const nextBody = spliceDocumentBodySpan(body, range.startIndex, range.endIndex, '');
      nextBody.customRanges = (nextBody.customRanges ?? []).filter((r) => r.rangeId !== ctrlId);
      snapshot.body = nextBody;
      iterChanged = true;
      anyChanged = true;
    }

    // 4d. Reconcile heading collapse/expand targets
    for (const [hTitle, wantCollapsed] of desiredHeadingCollapsed.entries()) {
      const liveCollapsed = getCollapsedHeadingsFromSnapshot(snapshot).some(
        (h) => h.title === hTitle || h.title.includes(hTitle)
      );
      if (liveCollapsed === wantCollapsed) continue;
      const paraIdx = findHeadingParagraphIndexByTitle(snapshot, hTitle);
      if (paraIdx >= 0) {
        const toggled = toggleHeadingCollapseInSnapshot(snapshot, paraIdx);
        if (toggled) {
          snapshot.body = toggled.snapshot.body;
          snapshot.tableSource = toggled.snapshot.tableSource;
          snapshot.resources = toggled.snapshot.resources;
          iterChanged = true;
          anyChanged = true;
        }
      }
    }

    // 4e. Re-evaluate cross-control `computedExpr` formulas that may depend on cascaded controls
    const curMetaAfter = readDocTemplateMetadataFromSnapshot(snapshot);
    writeDocTemplateMetadataToSnapshot(snapshot, {
      ...curMetaAfter,
      cascadeRules: rules,
      cascadeBaselines: baselines,
      cascadeHeadingBaselines: headingBaselines,
    });

    const computedMutated = evaluateComputedSdtControlsInPlace(snapshot, {
      ...(curMetaAfter.sampleData ?? {}),
      ...(extraData ?? {}),
    });
    if (computedMutated) {
      iterChanged = true;
      anyChanged = true;
    }

    if (!iterChanged) {
      break;
    }
    if (iter === MAX_CASCADE_ITERATIONS) {
      hitMaxIterations = true;
    }
  }

  const finalMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  writeDocTemplateMetadataToSnapshot(snapshot, {
    ...finalMeta,
    cascadeRules: rules,
    cascadeBaselines: baselines,
    cascadeHeadingBaselines: headingBaselines,
  });

  return {
    iterations: totalIterations,
    hitMaxIterations,
    appliedRuleIds: lastAppliedRuleIds,
    changed: anyChanged,
  };
}

export function evaluateDocCascadeRules(
  sourceSnapshot: IDocumentData,
  extraData?: Record<string, unknown>
): IDocCascadeEvaluationResult {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const res = evaluateDocCascadeRulesInPlace(nextSnapshot, extraData);
  return {
    snapshot: nextSnapshot,
    ...res,
  };
}

export function getDocCascadeRulesFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocCascadeRule[] {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  return Tools.deepClone(meta.cascadeRules ?? []);
}

export { getDocCascadeRulesFromSnapshot as getDocCascadeRules };

export function setDocCascadeRulesInSnapshot(
  sourceSnapshot: IDocumentData,
  rules: IDocCascadeRule[],
  evaluateImmediately = true
): IDocCascadeEvaluationResult {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    cascadeRules: Tools.deepClone(rules ?? []),
  });
  if (!evaluateImmediately) {
    return {
      snapshot: nextSnapshot,
      iterations: 0,
      hitMaxIterations: false,
      appliedRuleIds: [],
      changed: false,
    };
  }
  return evaluateDocCascadeRules(nextSnapshot);
}

export { setDocCascadeRulesInSnapshot as setDocCascadeRules };

export function addDocCascadeRuleInSnapshot(
  sourceSnapshot: IDocumentData,
  rule: IDocCascadeRule,
  evaluateImmediately = true
): IDocCascadeEvaluationResult {
  const existing = getDocCascadeRulesFromSnapshot(sourceSnapshot).filter((r) => r.id !== rule.id);
  return setDocCascadeRulesInSnapshot(
    sourceSnapshot,
    [...existing, Tools.deepClone(rule)],
    evaluateImmediately
  );
}

export { addDocCascadeRuleInSnapshot as addDocCascadeRule };

export function removeDocCascadeRuleFromSnapshot(
  sourceSnapshot: IDocumentData,
  ruleId: string,
  evaluateImmediately = true
): IDocCascadeEvaluationResult {
  const remaining = getDocCascadeRulesFromSnapshot(sourceSnapshot).filter((r) => r.id !== ruleId);
  return setDocCascadeRulesInSnapshot(sourceSnapshot, remaining, evaluateImmediately);
}

export { removeDocCascadeRuleFromSnapshot as removeDocCascadeRule };

// ============================================================================
// 2. Styled Line-Dash Separators (`insertStyledSeparator` — all 8 dash styles)
// ============================================================================

export function resolveSeparatorDimensions(
  widthPt?: number
): { strokeWidthPt: number; spanWidthPt: number } {
  if (typeof widthPt !== 'number' || !Number.isFinite(widthPt) || widthPt <= 0) {
    return { strokeWidthPt: 1.2, spanWidthPt: 440 };
  }
  if (widthPt <= 24) {
    return { strokeWidthPt: Math.max(0.5, widthPt), spanWidthPt: 440 };
  }
  return { strokeWidthPt: 1.2, spanWidthPt: Math.max(48, Math.min(520, Math.round(widthPt))) };
}

export function renderStyledSeparatorSvg(
  dashStyle: DocSeparatorDashStyle = 'single',
  color = '#7D8698',
  widthPt?: number
): { svg: string; dataUri: string; widthPt: number; heightPt: number; strokeWidthPt: number } {
  const { strokeWidthPt, spanWidthPt } = resolveSeparatorDimensions(widthPt);
  const safeColor = color?.trim() || '#7D8698';
  const heightPt = 14;
  const midY = heightPt / 2;

  let innerSvg = '';
  if (dashStyle === 'double') {
    const sw = Math.max(0.8, strokeWidthPt * 0.85);
    innerSvg = `<line x1="0" y1="${(midY - 1.6).toFixed(1)}" x2="${spanWidthPt}" y2="${(midY - 1.6).toFixed(1)}" stroke="${escapeXml(safeColor)}" stroke-width="${sw.toFixed(2)}"/>
  <line x1="0" y1="${(midY + 1.6).toFixed(1)}" x2="${spanWidthPt}" y2="${(midY + 1.6).toFixed(1)}" stroke="${escapeXml(safeColor)}" stroke-width="${sw.toFixed(2)}"/>`;
  } else if (dashStyle === 'wavy') {
    const step = 8;
    const amp = 2.6;
    let d = `M 0 ${midY}`;
    let x = 0;
    let dir = -1;
    while (x < spanWidthPt) {
      const nextX = Math.min(spanWidthPt, x + step / 2);
      const ctrlX = (x + nextX) / 2;
      const ctrlY = midY + dir * amp;
      d += ` Q ${ctrlX.toFixed(1)} ${ctrlY.toFixed(1)}, ${nextX.toFixed(1)} ${midY}`;
      x = nextX;
      dir = -dir;
    }
    innerSvg = `<path d="${d}" fill="none" stroke="${escapeXml(safeColor)}" stroke-width="${strokeWidthPt.toFixed(2)}" stroke-linecap="round"/>`;
  } else {
    const dashArrayMap: Record<Exclude<DocSeparatorDashStyle, 'double' | 'wavy'>, string> = {
      single: '',
      dot: '1.5,3.5',
      dashSmallGap: '6,3',
      dashLargeGap: '11,7',
      dashDot: '8,3.5,1.8,3.5',
      dashDotDot: '8,3,1.8,3,1.8,3',
    };
    const da = dashArrayMap[dashStyle] ?? '';
    const dashAttr = da ? ` stroke-dasharray="${da}"` : '';
    const capAttr = dashStyle === 'dot' ? ' stroke-linecap="round"' : '';
    innerSvg = `<line x1="0" y1="${midY}" x2="${spanWidthPt}" y2="${midY}" stroke="${escapeXml(safeColor)}" stroke-width="${strokeWidthPt.toFixed(2)}"${dashAttr}${capAttr}/>`;
  }

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" data-separator-style="${escapeXml(dashStyle)}" width="${spanWidthPt}" height="${heightPt}" viewBox="0 0 ${spanWidthPt} ${heightPt}">
  ${innerSvg}
</svg>`;

  return {
    svg,
    dataUri: encodeUtf8Base64DataUri('image/svg+xml', svg),
    widthPt: spanWidthPt,
    heightPt,
    strokeWidthPt,
  };
}

export function insertStyledSeparatorInSnapshot(
  sourceSnapshot: IDocumentData,
  dashStyle: DocSeparatorDashStyle = 'single',
  color = '#7D8698',
  widthPt?: number,
  offset?: number
): { snapshot: IDocumentData; separator: IDocStyledSeparatorEntry; endOffset: number } | null {
  if (!sourceSnapshot.body) return null;

  const id = `sep_${generateRandomId(6)}`;
  const safeColor = color?.trim() || '#7D8698';
  const rendered = renderStyledSeparatorSvg(dashStyle, safeColor, widthPt);

  // Create a dedicated paragraph line holding the inline SVG separator block
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body!;
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const insertAt = clampSafeInsertOffset(body, offset);
  const hostIdx = sortedParas.findIndex((p) => p.startIndex >= insertAt);
  const hostPara = hostIdx >= 0 ? sortedParas[hostIdx] : undefined;
  const hostStart = hostIdx > 0 ? sortedParas[hostIdx - 1].startIndex + 1 : 0;

  let spliceAt = insertAt;
  let needsLeadingBreak = false;
  if (hostPara && insertAt === hostPara.startIndex && insertAt > hostStart) {
    spliceAt = hostPara.startIndex + 1;
    needsLeadingBreak = false;
  } else if (insertAt > hostStart) {
    needsLeadingBreak = true;
  }

  const preChunk = needsLeadingBreak
    ? `${DataStreamTreeTokenType.PARAGRAPH}${DataStreamTreeTokenType.PARAGRAPH}`
    : `${DataStreamTreeTokenType.PARAGRAPH}`;
  const withLine = spliceMultiParagraphBodySpan(body, spliceAt, spliceAt - 1, preChunk);
  if (needsLeadingBreak && hostPara && withLine.paragraphs) {
    const prevStyle = hostPara.paragraphStyle;
    withLine.paragraphs = withLine.paragraphs.map((p) =>
      p.startIndex === spliceAt && prevStyle
        ? { ...p, paragraphStyle: Tools.deepClone(prevStyle) }
        : p
    );
  }
  nextSnapshot.body = withLine;

  const blockInsertOffset = needsLeadingBreak ? spliceAt + 1 : spliceAt;
  const inserted = insertInlineDrawingIntoSnapshot(nextSnapshot, {
    offset: blockInsertOffset,
    blockId: id,
    dataUri: rendered.dataUri,
    widthPt: rendered.widthPt,
    heightPt: rendered.heightPt,
    title: `Separator (${dashStyle})`,
  });

  const sepCrOffset = inserted.insertOffset + 1;
  let sepParaId = `p_${id}`;
  const entry: IDocStyledSeparatorEntry = {
    id,
    dashStyle,
    color: safeColor,
    strokeWidthPt: rendered.strokeWidthPt,
    spanWidthPt: rendered.widthPt,
    paragraphId: sepParaId,
  };

  if (inserted.snapshot.body?.paragraphs) {
    inserted.snapshot.body.paragraphs = inserted.snapshot.body.paragraphs.map((p) => {
      if (p.startIndex !== sepCrOffset) return p;
      sepParaId = p.paragraphId || sepParaId;
      entry.paragraphId = sepParaId;
      return {
        ...p,
        paragraphId: sepParaId,
        paragraphStyle: {
          ...((p.paragraphStyle as Record<string, unknown>) ?? {}),
          spaceAbove: { v: 3 },
          spaceBelow: { v: 3 },
          yudaoStyledSeparator: Tools.deepClone(entry),
        } as any,
      };
    });
  }

  attachDrawingMetaRangeOnBody(
    inserted.snapshot.body!,
    id,
    inserted.insertOffset,
    'styledSeparator',
    entry
  );

  const meta = readDocTemplateMetadataFromSnapshot(inserted.snapshot);
  writeDocTemplateMetadataToSnapshot(inserted.snapshot, {
    ...meta,
    styledSeparators: {
      ...(meta.styledSeparators ?? {}),
      [id]: entry,
    },
  });

  return {
    snapshot: inserted.snapshot,
    separator: entry,
    endOffset: Math.min(
      Math.max(0, inserted.snapshot.body!.dataStream.length - 2),
      sepCrOffset + 1
    ),
  };
}

export { insertStyledSeparatorInSnapshot as insertStyledSeparator };

export function getStyledSeparatorsFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocStyledSeparatorEntry[] {
  const body = snapshot?.body;
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  if (!body) return Object.values(meta.styledSeparators ?? {});

  const result: IDocStyledSeparatorEntry[] = [];
  const seen = new Set<string>();
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  for (const p of sortedParas) {
    const sep = (p.paragraphStyle as any)?.yudaoStyledSeparator as
      | IDocStyledSeparatorEntry
      | undefined;
    if (sep && !seen.has(sep.id)) {
      seen.add(sep.id);
      result.push(Tools.deepClone(sep));
    }
  }
  const liveBlockIds = new Set((body.customBlocks ?? []).map((b) => b.blockId));
  for (const [id, sep] of Object.entries(meta.styledSeparators ?? {})) {
    if (!seen.has(id) && liveBlockIds.has(id)) {
      seen.add(id);
      result.push(Tools.deepClone(sep));
    }
  }
  return result;
}

// ============================================================================
// 3. Embedded `iframe` & `video` Blocks (`insertDocEmbedBlock`)
// ============================================================================

export function sanitizeDocEmbedUrl(rawUrl: string): string {
  const trimmed = (rawUrl || '').trim();
  if (!trimmed) return 'about:blank';
  if (/^(?:https?:\/\/|\/|blob:|data:video\/)/i.test(trimmed)) {
    return trimmed;
  }
  return 'about:blank';
}

export function renderDocEmbedBlockCardSvg(
  block: IDocEmbedBlock
): { svg: string; dataUri: string; widthPt: number; heightPt: number } {
  const widthPt = Math.max(180, Math.round(block.widthPt || 420));
  const heightPt = Math.max(72, Math.round(block.heightPt || 180));
  const badgeText = block.kind === 'video' ? 'VIDEO' : 'IFRAME';
  const titleText = (block.title || (block.kind === 'video' ? '嵌入视频媒体' : '嵌入网页视图')).slice(
    0,
    42
  );
  const urlText = sanitizeDocEmbedUrl(block.url).slice(0, 64);

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${widthPt}" height="${heightPt}" viewBox="0 0 ${widthPt} ${heightPt}">
  <rect x="1" y="1" width="${widthPt - 2}" height="${heightPt - 2}" rx="6" ry="6" fill="#F9FAFB" stroke="#D2DAFA" stroke-width="1.2"/>
  <rect x="1" y="1" width="4" height="${heightPt - 2}" rx="2" fill="#2C53F1"/>
  <rect x="16" y="14" width="52" height="18" rx="4" fill="#F3F5FF" stroke="#D2DAFA" stroke-width="0.8"/>
  <text x="42" y="26.5" text-anchor="middle" fill="#2C53F1" font-family="ui-monospace, SFMono-Regular, Menlo, monospace" font-size="9" font-weight="700">${badgeText}</text>
  <text x="76" y="27" fill="#1B1C1F" font-family="PingFang SC, Microsoft YaHei, sans-serif" font-size="11.5" font-weight="600">${escapeXml(titleText)}</text>
  <text x="16" y="50" fill="#4E5565" font-family="ui-monospace, SFMono-Regular, Menlo, monospace" font-size="9.5">${escapeXml(urlText)}</text>
</svg>`;

  return {
    svg,
    dataUri: encodeUtf8Base64DataUri('image/svg+xml', svg),
    widthPt,
    heightPt,
  };
}

export function insertDocEmbedBlockInSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocInsertEmbedBlockSpec,
  offset?: number
): { snapshot: IDocumentData; embedBlock: IDocEmbedBlock; endOffset: number } | null {
  if (!sourceSnapshot.body || !spec?.url?.trim()) return null;

  const id = spec.id?.trim() || `embed_${generateRandomId(6)}`;
  const kind = spec.kind === 'video' ? 'video' : 'iframe';
  const safeUrl = sanitizeDocEmbedUrl(spec.url);
  const widthPt = Math.max(180, Math.round(spec.widthPt ?? 420));
  const heightPt = Math.max(72, Math.round(spec.heightPt ?? 180));
  const title =
    spec.title?.trim() || (kind === 'video' ? '嵌入视频媒体' : '嵌入网页视图');

  const embedBlock: IDocEmbedBlock = {
    id,
    kind,
    url: safeUrl,
    title,
    widthPt,
    heightPt,
    ...(spec.posterDataUrl ? { posterDataUrl: spec.posterDataUrl } : {}),
  };

  // Place each block-level `iframe` / `video` embed on its own dedicated paragraph line
  const workingSnapshot = Tools.deepClone(sourceSnapshot);
  const body = workingSnapshot.body!;
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const insertAt = clampSafeInsertOffset(body, offset);
  const hostIdx = sortedParas.findIndex((p) => p.startIndex >= insertAt);
  const hostPara = hostIdx >= 0 ? sortedParas[hostIdx] : undefined;
  const hostStart = hostIdx > 0 ? sortedParas[hostIdx - 1].startIndex + 1 : 0;
  const hostIsDividerLine = Boolean(
    (hostPara?.paragraphStyle as any)?.yudaoStyledSeparator ||
      (hostPara?.paragraphStyle as any)?.yudaoHorizontalDivider
  );

  let blockInsertOffset = insertAt;
  if (hostPara && (insertAt > hostStart || hostIsDividerLine)) {
    let spliceAt = insertAt;
    let needsLeadingBreak = false;
    if (insertAt === hostPara.startIndex) {
      spliceAt = hostPara.startIndex + 1;
      needsLeadingBreak = false;
    } else {
      needsLeadingBreak = true;
    }
    const preChunk = needsLeadingBreak
      ? `${DataStreamTreeTokenType.PARAGRAPH}${DataStreamTreeTokenType.PARAGRAPH}`
      : `${DataStreamTreeTokenType.PARAGRAPH}`;
    const withLine = spliceMultiParagraphBodySpan(body, spliceAt, spliceAt - 1, preChunk);
    if (needsLeadingBreak && hostPara.paragraphStyle && withLine.paragraphs) {
      const prevStyle = hostPara.paragraphStyle;
      withLine.paragraphs = withLine.paragraphs.map((p) =>
        p.startIndex === spliceAt ? { ...p, paragraphStyle: Tools.deepClone(prevStyle) } : p
      );
    }
    workingSnapshot.body = withLine;
    blockInsertOffset = needsLeadingBreak ? spliceAt + 1 : spliceAt;
  }

  const rendered = renderDocEmbedBlockCardSvg(embedBlock);
  const inserted = insertInlineDrawingIntoSnapshot(workingSnapshot, {
    offset: blockInsertOffset,
    blockId: id,
    dataUri: rendered.dataUri,
    widthPt: rendered.widthPt,
    heightPt: rendered.heightPt,
    title: `${embedBlock.title} (${embedBlock.url})`,
  });

  attachDrawingMetaRangeOnBody(
    inserted.snapshot.body!,
    id,
    inserted.insertOffset,
    'embedBlock',
    embedBlock
  );

  const meta = readDocTemplateMetadataFromSnapshot(inserted.snapshot);
  if (meta.revisions?.length) {
    meta.revisions = shiftTrackRevisions(meta.revisions, inserted.insertOffset, 0, 1);
  }
  writeDocTemplateMetadataToSnapshot(inserted.snapshot, {
    ...meta,
    embedBlocks: {
      ...(meta.embedBlocks ?? {}),
      [id]: embedBlock,
    },
  });

  return {
    snapshot: inserted.snapshot,
    embedBlock,
    endOffset: inserted.endOffset,
  };
}

export { insertDocEmbedBlockInSnapshot as insertDocEmbedBlock };

export function getDocEmbedBlocksFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocEmbedBlock[] {
  const body = snapshot?.body;
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const metaMap = meta.embedBlocks ?? {};
  if (!body?.customBlocks?.length) return [];

  const liveBlockIds = new Set(body.customBlocks.map((b) => b.blockId));
  const byId = new Map<string, IDocEmbedBlock>();

  for (const r of body.customRanges ?? []) {
    const props = r.properties as Record<string, any> | undefined;
    if (props?.yudaoBlockKind === 'embedBlock' && props.blockId && liveBlockIds.has(props.blockId)) {
      byId.set(String(props.blockId), Tools.deepClone(props.spec as IDocEmbedBlock));
    }
  }
  for (const [id, blk] of Object.entries(metaMap)) {
    if (liveBlockIds.has(id) && !byId.has(id)) {
      byId.set(id, Tools.deepClone(blk));
    }
  }

  return [...body.customBlocks]
    .sort((a, b) => a.startIndex - b.startIndex)
    .map((b) => byId.get(b.blockId))
    .filter((e): e is IDocEmbedBlock => Boolean(e));
}

export { getDocEmbedBlocksFromSnapshot as getDocEmbedBlocks };

export function removeDocEmbedBlockFromSnapshot(
  sourceSnapshot: IDocumentData,
  id: string
): IDocumentData | null {
  if (!sourceSnapshot.body || !id) return null;
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const nextBody = removeInlineDrawingBlockFromBody(nextSnapshot.body!, id);
  if (!nextBody) return null;

  nextSnapshot.body = nextBody;
  if (nextSnapshot.drawings) {
    delete (nextSnapshot.drawings as Record<string, unknown>)[id];
  }
  if (nextSnapshot.drawingsOrder) {
    nextSnapshot.drawingsOrder = nextSnapshot.drawingsOrder.filter((d) => d !== id);
  }

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextMap = { ...(meta.embedBlocks ?? {}) };
  delete nextMap[id];
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    embedBlocks: nextMap,
  });
  return nextSnapshot;
}

export { removeDocEmbedBlockFromSnapshot as removeDocEmbedBlock };

// ============================================================================
// 4. Document Macro Variables (`registerDocMacro` & `applyDocMacros`)
// ============================================================================

const SHARED_MACRO_REGISTRIES_KEY = Symbol.for('yudao.docs.macro.registries');
const sharedMacroStore: {
  global: Map<string, DocMacroResolver>;
  units: Map<string, Map<string, DocMacroResolver>>;
} =
  ((globalThis as Record<symbol, unknown>)[SHARED_MACRO_REGISTRIES_KEY] as {
    global: Map<string, DocMacroResolver>;
    units: Map<string, Map<string, DocMacroResolver>>;
  }) ??
  (((globalThis as Record<symbol, unknown>)[SHARED_MACRO_REGISTRIES_KEY] = {
    global: new Map<string, DocMacroResolver>(),
    units: new Map<string, Map<string, DocMacroResolver>>(),
  }) as {
    global: Map<string, DocMacroResolver>;
    units: Map<string, Map<string, DocMacroResolver>>;
  });

const GLOBAL_MACRO_REGISTRY = sharedMacroStore.global;
const UNIT_MACRO_REGISTRIES = sharedMacroStore.units;

export function normalizeMacroName(rawName: string): string {
  return (rawName || '').replace(/^\{\{\s*|\s*\}\}$/g, '').trim();
}

export function registerDocMacro(
  name: string,
  resolverOrValue: DocMacroResolver,
  unitId?: string
): void {
  const key = normalizeMacroName(name);
  if (!key) return;
  if (unitId) {
    let map = UNIT_MACRO_REGISTRIES.get(unitId);
    if (!map) {
      map = new Map<string, DocMacroResolver>();
      UNIT_MACRO_REGISTRIES.set(unitId, map);
    }
    map.set(key, resolverOrValue);
  } else {
    GLOBAL_MACRO_REGISTRY.set(key, resolverOrValue);
  }
}

export function unregisterDocMacro(name: string, unitId?: string): boolean {
  const key = normalizeMacroName(name);
  if (!key) return false;
  if (unitId) {
    return UNIT_MACRO_REGISTRIES.get(unitId)?.delete(key) ?? false;
  }
  return GLOBAL_MACRO_REGISTRY.delete(key);
}

export function clearRegisteredDocMacros(unitId?: string): void {
  if (unitId) {
    UNIT_MACRO_REGISTRIES.delete(unitId);
  } else {
    GLOBAL_MACRO_REGISTRY.clear();
  }
}

export function getRegisteredDocMacros(unitId?: string): Record<string, DocMacroResolver> {
  const out: Record<string, DocMacroResolver> = {};
  for (const [k, v] of GLOBAL_MACRO_REGISTRY.entries()) {
    out[k] = v;
  }
  if (unitId) {
    const unitMap = UNIT_MACRO_REGISTRIES.get(unitId);
    if (unitMap) {
      for (const [k, v] of unitMap.entries()) {
        out[k] = v;
      }
    }
  }
  return out;
}

const MACRO_TOKEN_RE = /\{\{\s*([\p{L}\p{N}_.-]+)\s*\}\}/gu;

export function applyDocMacrosInSnapshot(
  sourceSnapshot: IDocumentData,
  options?: {
    unitId?: string;
    extraMacros?: Record<string, DocMacroResolver>;
    now?: Date;
  }
): { snapshot: IDocumentData; replacedCount: number; resolvedValues: Record<string, string> } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  if (!nextSnapshot.body) {
    return { snapshot: nextSnapshot, replacedCount: 0, resolvedValues: {} };
  }

  const now = options?.now ?? new Date();
  const yyyy = String(now.getFullYear());
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const dd = String(now.getDate()).padStart(2, '0');
  const isoDate = `${yyyy}-${mm}-${dd}`;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const mergedResolvers: Record<string, DocMacroResolver> = {
    TODAY: isoDate,
    CURRENT_DATE: isoDate,
    CURRENT_YEAR: yyyy,
    DOC_TITLE: nextSnapshot.title || '',
    ...(meta.macros ?? {}),
    ...getRegisteredDocMacros(options?.unitId),
    ...(options?.extraMacros ?? {}),
  };

  let replacedCount = 0;
  const resolvedValues: Record<string, string> = {};

  const resolveSingleMacro = (macroKey: string): string | null => {
    if (!Object.prototype.hasOwnProperty.call(mergedResolvers, macroKey)) {
      return null;
    }
    const entry = mergedResolvers[macroKey];
    const rawVal =
      typeof entry === 'function'
        ? entry({ unitId: options?.unitId, snapshot: nextSnapshot, now })
        : entry;
    if (rawVal === undefined || rawVal === null) return null;
    const str = String(rawVal);
    resolvedValues[macroKey] = str;
    return str;
  };

  const replaceInStoryBody = (
    targetBody: IDocumentBody,
    isMainBody: boolean
  ): IDocumentBody => {
    MACRO_TOKEN_RE.lastIndex = 0;
    const matches: Array<{ start: number; endInclusive: number; replacement: string }> = [];
    let m: RegExpExecArray | null;
    while ((m = MACRO_TOKEN_RE.exec(targetBody.dataStream)) !== null) {
      const resolved = resolveSingleMacro(m[1]);
      if (resolved !== null) {
        matches.push({
          start: m.index,
          endInclusive: m.index + m[0].length - 1,
          replacement: resolved,
        });
      }
    }
    if (matches.length === 0) return targetBody;

    let working = targetBody;
    for (let idx = matches.length - 1; idx >= 0; idx--) {
      const hit = matches[idx];
      const origStyle = working.textRuns?.find((r) => r.st <= hit.start && r.ed > hit.start)?.ts;
      const oldLen = hit.endInclusive - hit.start + 1;
      working = spliceDocumentBodySpan(working, hit.start, hit.endInclusive, hit.replacement, {
        textStyle: origStyle,
      });
      replacedCount++;
      if (isMainBody && meta.revisions?.length && hit.replacement.length !== oldLen) {
        meta.revisions = shiftTrackRevisions(
          meta.revisions,
          hit.start,
          oldLen,
          hit.replacement.length
        );
      }
    }
    return working;
  };

  nextSnapshot.body = replaceInStoryBody(nextSnapshot.body, true);

  if (nextSnapshot.headers) {
    for (const hdr of Object.values(nextSnapshot.headers)) {
      if (hdr?.body) hdr.body = replaceInStoryBody(hdr.body, false);
    }
  }
  if (nextSnapshot.footers) {
    for (const ftr of Object.values(nextSnapshot.footers)) {
      if (ftr?.body) ftr.body = replaceInStoryBody(ftr.body, false);
    }
  }

  writeDocTemplateMetadataToSnapshot(nextSnapshot, meta);
  return {
    snapshot: nextSnapshot,
    replacedCount,
    resolvedValues,
  };
}

export { applyDocMacrosInSnapshot as applyDocMacros };

// ============================================================================
// 5. Freehand Graffiti Vector Annotation Layer (`IDocGraffitiStroke`)
// ============================================================================

export function addDocGraffitiStrokeInSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocAddGraffitiStrokeSpec
): { snapshot: IDocumentData; stroke: IDocGraffitiStroke } | null {
  if (!Array.isArray(spec?.points) || spec.points.length === 0) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const stroke: IDocGraffitiStroke = {
    id: spec.id?.trim() || `grf_${generateRandomId(6)}`,
    pageIndex: Math.max(0, Math.floor(Number(spec.pageIndex) || 0)),
    points: spec.points.map((pt) => ({
      xPt: Number(pt.xPt) || 0,
      yPt: Number(pt.yPt) || 0,
    })),
    color: spec.color?.trim() || '#2C53F1',
    widthPt: Math.max(0.5, Number(spec.widthPt) || 1.8),
  };

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextStrokes = [...(meta.graffitiStrokes ?? []).filter((s) => s.id !== stroke.id), stroke];
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    graffitiStrokes: nextStrokes,
  });

  return {
    snapshot: nextSnapshot,
    stroke,
  };
}

export { addDocGraffitiStrokeInSnapshot as addDocGraffitiStroke };

export function getDocGraffitiStrokesFromSnapshot(
  snapshot: Partial<IDocumentData> | null | undefined,
  pageIndex?: number
): IDocGraffitiStroke[] {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const strokes = Tools.deepClone(meta.graffitiStrokes ?? []);
  if (typeof pageIndex === 'number') {
    return strokes.filter((s) => s.pageIndex === pageIndex);
  }
  return strokes;
}

export { getDocGraffitiStrokesFromSnapshot as getDocGraffitiStrokes };

export function clearDocGraffitiStrokesInSnapshot(
  sourceSnapshot: IDocumentData,
  pageIndex?: number
): IDocumentData {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const remaining =
    typeof pageIndex === 'number'
      ? (meta.graffitiStrokes ?? []).filter((s) => s.pageIndex !== pageIndex)
      : [];
  const nextMeta = { ...meta };
  if (remaining.length > 0) {
    nextMeta.graffitiStrokes = remaining;
  } else {
    delete nextMeta.graffitiStrokes;
  }
  writeDocTemplateMetadataToSnapshot(nextSnapshot, nextMeta);
  return nextSnapshot;
}

export { clearDocGraffitiStrokesInSnapshot as clearDocGraffitiStrokes };
