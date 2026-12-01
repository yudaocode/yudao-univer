import {
  type IPdfCircleMarkElement,
  type IPdfListElement,
  type IPdfPageElement,
  type IPdfRichTextSpan,
  type IPdfTextElement,
  mmToPt,
  type PdfDateTimeKind,
  PdfElementType,
  PT_PER_MM,
  ptToMm,
} from '../types/pdf-data';

// ============================================================================
// 1. CIRCLE_MARK Pre-Printed Form Oval Marker & 4-Arc Cubic Bezier Geometry
// ============================================================================

/** Exact 4-arc cubic Bezier circular/elliptical approximation constant `4 * (sqrt(2) - 1) / 3` */
export const CIRCLE_MARK_BEZIER_KAPPA = 0.5522847498;

export interface ICircleMarkBezierEllipse {
  cx: number;
  cy: number;
  rx: number;
  ry: number;
  strokeWidthPt: number;
  start: [number, number];
  /** Four `[x1, y1, x2, y2, x3, y3]` cubic Bezier arc segments counter-clockwise around center */
  segments: [
    [number, number, number, number, number, number],
    [number, number, number, number, number, number],
    [number, number, number, number, number, number],
    [number, number, number, number, number, number],
  ];
}

export function isCircleMarkChecked(
  element: Pick<IPdfCircleMarkElement, 'checked' | 'content'>,
  boundValue?: unknown
): boolean {
  if (boundValue !== undefined && boundValue !== null) {
    return boundValue === true || boundValue === 'true' || boundValue === '1' || boundValue === 1;
  }
  if (typeof element.checked === 'boolean') {
    return element.checked;
  }
  if (typeof element.content === 'string') {
    const normalized = element.content.trim().toLowerCase();
    return normalized === 'true' || normalized === '1';
  }
  return false;
}

export function toggleCircleMarkState(
  element: Pick<IPdfCircleMarkElement, 'checked' | 'content'>
): { checked: boolean; content: 'true' | 'false' } {
  const next = !isCircleMarkChecked(element);
  return {
    checked: next,
    content: next ? 'true' : 'false',
  };
}

function roundCoord(val: number): number {
  return Math.round(val * 10000) / 10000;
}

/**
 * Computes a true 4-arc cubic Bezier ellipse (`kappa = 0.5522847498`) inset by `strokeWidthPt / 2`
 * in PDF page bottom-left coordinates `(x, y, width, height)`.
 */
export function computeCircleMarkBezierEllipse(
  box: { x: number; y: number; width: number; height: number },
  strokeWidthMm = 0.6
): ICircleMarkBezierEllipse {
  const rawSwPt = mmToPt(Math.max(0.1, strokeWidthMm));
  const maxAllowedSwPt = Math.max(0.4, Math.min(box.width, box.height) * 0.45);
  const strokeWidthPt = roundCoord(Math.min(rawSwPt, maxAllowedSwPt));

  const cx = roundCoord(box.x + box.width / 2);
  const cy = roundCoord(box.y + box.height / 2);
  const rx = roundCoord(Math.max(0.5, box.width / 2 - strokeWidthPt / 2));
  const ry = roundCoord(Math.max(0.5, box.height / 2 - strokeWidthPt / 2));
  const ox = rx * CIRCLE_MARK_BEZIER_KAPPA;
  const oy = ry * CIRCLE_MARK_BEZIER_KAPPA;

  return {
    cx,
    cy,
    rx,
    ry,
    strokeWidthPt,
    start: [roundCoord(cx + rx), cy],
    segments: [
      [roundCoord(cx + rx), roundCoord(cy + oy), roundCoord(cx + ox), roundCoord(cy + ry), cx, roundCoord(cy + ry)],
      [roundCoord(cx - ox), roundCoord(cy + ry), roundCoord(cx - rx), roundCoord(cy + oy), roundCoord(cx - rx), cy],
      [roundCoord(cx - rx), roundCoord(cy - oy), roundCoord(cx - ox), roundCoord(cy - ry), cx, roundCoord(cy - ry)],
      [roundCoord(cx + ox), roundCoord(cy - ry), roundCoord(cx + rx), roundCoord(cy - oy), roundCoord(cx + rx), cy],
    ],
  };
}

// ============================================================================
// 2. Linear O(n) Template Variable Scanner & Prototype-Safe Multi-Variable Merge
// ============================================================================

const DANGEROUS_PROTO_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

export interface ITemplateVariableMatch {
  name: string;
  rawToken: string;
  start: number;
  end: number;
  syntax: 'brace' | 'dollar' | 'hash';
}

/**
 * Fast O(1)-amortized boundary precheck for JSON object strings without regex substring pinning.
 */
export function mayBeJson(raw: unknown): raw is string {
  if (typeof raw !== 'string') return false;
  const len = raw.length;
  if (len < 2) return false;

  let start = 0;
  while (start < len && raw.charCodeAt(start) <= 0x20) {
    start++;
  }
  let end = len - 1;
  while (end > start && raw.charCodeAt(end) <= 0x20) {
    end--;
  }
  return end - start >= 1 && raw.charCodeAt(start) === 0x7b && raw.charCodeAt(end) === 0x7d;
}

function isValidBraceVarName(candidate: string, allowSpacesOrBrackets: boolean): boolean {
  if (!candidate) return false;
  if (candidate === 'page' || candidate === 'currentPage' || candidate === 'totalPages') return false;
  for (let i = 0; i < candidate.length; i++) {
    const code = candidate.charCodeAt(i);
    const isAsciiAlpha = (code >= 65 && code <= 90) || (code >= 97 && code <= 122);
    const isDigit = code >= 48 && code <= 57;
    const isIdentPunct = code === 95 /* _ */ || code === 46 /* . */ || code === 45 /* - */;
    const isBracket = allowSpacesOrBrackets && (code === 91 /* [ */ || code === 93 /* ] */);
    const isNonAscii = code > 127;
    if (i === 0 && isDigit) return false;
    if (!isAsciiAlpha && !isDigit && !isIdentPunct && !isBracket && !isNonAscii) {
      return false;
    }
  }
  return true;
}

/**
 * Linear O(n) non-backtracking scanner for `{var}`, `${var}`, and `#{var}` placeholders.
 * Skips double-brace page tokens (`{{page}}`, `{{totalPages}}`) and never backtracks on unclosed `{`.
 */
export function visitTemplateVariables(
  template: string,
  visitor?: (match: ITemplateVariableMatch) => void
): ITemplateVariableMatch[] {
  const matches: ITemplateVariableMatch[] = [];
  if (!template) return matches;

  const n = template.length;
  let i = 0;

  while (i < n) {
    const ch = template.charCodeAt(i);

    // Case 1: `${var}` or `#{var}`
    if ((ch === 0x24 /* $ */ || ch === 0x23 /* # */) && i + 2 < n && template.charCodeAt(i + 1) === 0x7b /* { */) {
      let j = i + 2;
      while (j < n) {
        const cj = template.charCodeAt(j);
        if (
          cj === 0x7d /* } */ ||
          cj === 0x7b /* { */ ||
          cj === 0x24 /* $ */ ||
          cj === 0x23 /* # */ ||
          cj === 0x0a /* \n */ ||
          cj === 0x0d /* \r */
        ) {
          break;
        }
        j++;
      }
      if (j < n && template.charCodeAt(j) === 0x7d /* } */) {
        const inner = String(template.slice(i + 2, j)).trim();
        if (isValidBraceVarName(inner, true)) {
          const item: ITemplateVariableMatch = {
            name: inner,
            rawToken: String(template.slice(i, j + 1)),
            start: i,
            end: j + 1,
            syntax: ch === 0x24 ? 'dollar' : 'hash',
          };
          matches.push(item);
          visitor?.(item);
        }
        i = j + 1;
        continue;
      }
      // Unclosed `${...` up to `j`: jump directly to `j` (which may start a new `$`, `#`, or `{`) in O(1) amortized
      i = Math.max(i + 2, j);
      continue;
    }

    // Case 2: `{var}` (ignoring balanced `{{...}}` double-brace system tokens)
    if (ch === 0x7b /* { */) {
      if (i + 1 < n && template.charCodeAt(i + 1) === 0x7b /* {{ */) {
        let k = i + 2;
        while (k < n) {
          const ck = template.charCodeAt(k);
          if (ck === 0x7d || ck === 0x7b || ck === 0x0a || ck === 0x0d) break;
          k++;
        }
        if (k > i + 2 && k + 1 < n && template.charCodeAt(k) === 0x7d && template.charCodeAt(k + 1) === 0x7d) {
          i = k + 2;
          continue;
        }
        i++;
        continue;
      }

      let j = i + 1;
      while (j < n) {
        const cj = template.charCodeAt(j);
        if (
          cj === 0x7d /* } */ ||
          cj === 0x7b /* { */ ||
          cj === 0x24 /* $ */ ||
          cj === 0x23 /* # */ ||
          cj === 0x0a /* \n */ ||
          cj === 0x0d /* \r */
        ) {
          break;
        }
        j++;
      }

      if (
        j < n &&
        template.charCodeAt(j) === 0x7d /* } */ &&
        (j + 1 >= n || template.charCodeAt(j + 1) !== 0x7d)
      ) {
        const inner = String(template.slice(i + 1, j)).trim();
        if (isValidBraceVarName(inner, false)) {
          const item: ITemplateVariableMatch = {
            name: inner,
            rawToken: String(template.slice(i, j + 1)),
            start: i,
            end: j + 1,
            syntax: 'brace',
          };
          matches.push(item);
          visitor?.(item);
        }
        i = j + 1;
        continue;
      }

      i = j;
      continue;
    }

    i++;
  }

  return matches;
}

function cloneSafeValue(val: unknown, depth = 0): unknown {
  if (val === null || val === undefined || typeof val !== 'object') {
    return val;
  }
  if (depth > 8) return undefined;
  if (Array.isArray(val)) {
    return val.map((item) => cloneSafeValue(item, depth + 1));
  }
  const safeObj: Record<string, unknown> = Object.create(null);
  for (const key of Object.keys(val as Record<string, unknown>)) {
    if (DANGEROUS_PROTO_KEYS.has(key)) continue;
    safeObj[key] = cloneSafeValue((val as Record<string, unknown>)[key], depth + 1);
  }
  return safeObj;
}

function mergeIntoSafeDict(target: Record<string, unknown>, source: unknown): void {
  if (!source || typeof source !== 'object' || Array.isArray(source)) return;
  for (const key of Object.keys(source as Record<string, unknown>)) {
    if (DANGEROUS_PROTO_KEYS.has(key)) continue;
    target[key] = cloneSafeValue((source as Record<string, unknown>)[key], 0);
  }
}

/**
 * Safely parses a JSON key-value string or plain record into a prototype-pollution-free
 * null-prototype lookup map (`__proto__`, `constructor`, `prototype` stripped at all levels).
 */
export function parseSafeKeyValueRecord(
  rawInput: unknown,
  fallbackData?: Record<string, unknown>
): Record<string, unknown> {
  const dict: Record<string, unknown> = Object.create(null);
  if (fallbackData) {
    mergeIntoSafeDict(dict, fallbackData);
  }
  if (mayBeJson(rawInput)) {
    try {
      const parsed: unknown = JSON.parse(rawInput);
      mergeIntoSafeDict(dict, parsed);
    } catch {
      // Malformed JSON string is safely ignored
    }
  } else if (rawInput && typeof rawInput === 'object' && !Array.isArray(rawInput)) {
    mergeIntoSafeDict(dict, rawInput);
  }
  return dict;
}

export function safeLookupVariablePath(dict: Record<string, unknown>, path: string): unknown {
  if (!dict || !path || DANGEROUS_PROTO_KEYS.has(path)) return undefined;
  if (Object.prototype.hasOwnProperty.call(dict, path)) {
    return dict[path];
  }
  const segments = path.split('.');
  let cur: unknown = dict;
  for (const seg of segments) {
    if (!seg || DANGEROUS_PROTO_KEYS.has(seg) || cur === null || cur === undefined || typeof cur !== 'object') {
      return undefined;
    }
    if (!Object.prototype.hasOwnProperty.call(cur, seg)) {
      return undefined;
    }
    cur = (cur as Record<string, unknown>)[seg];
  }
  return cur;
}

const RESERVED_SYSTEM_BRACE_NAMES = new Set(['page', 'currentPage', 'totalPages']);

type SafeExprToken =
  | { kind: 'num'; value: number }
  | { kind: 'str'; value: string }
  | { kind: 'bool'; value: boolean }
  | { kind: 'null'; value: null | undefined }
  | { kind: 'ident'; name: string }
  | { kind: 'op'; op: string }
  | { kind: 'punc'; ch: '(' | ')' | ',' | '?' | ':' };

function tokenizeSafeExpression(expr: string): SafeExprToken[] | null {
  const tokens: SafeExprToken[] = [];
  const n = expr.length;
  let i = 0;

  while (i < n) {
    const ch = expr[i];
    if (ch <= ' ') {
      i++;
      continue;
    }

    // String literal ('...' or "...")
    if (ch === "'" || ch === '"') {
      const quote = ch;
      i++;
      let buf = '';
      let closed = false;
      while (i < n) {
        const c = expr[i++];
        if (c === quote) {
          closed = true;
          break;
        }
        if (c === '\\' && i < n) {
          const esc = expr[i++];
          if (esc === 'n') buf += '\n';
          else if (esc === 'r') buf += '\r';
          else if (esc === 't') buf += '\t';
          else buf += esc;
        } else {
          buf += c;
        }
      }
      if (!closed) return null;
      tokens.push({ kind: 'str', value: buf });
      continue;
    }

    // Numeric literal
    const code = ch.charCodeAt(0);
    if ((code >= 48 && code <= 57) || (ch === '.' && i + 1 < n && expr.charCodeAt(i + 1) >= 48 && expr.charCodeAt(i + 1) <= 57)) {
      let numStr = '';
      let hasDot = false;
      while (i < n) {
        const nc = expr[i];
        const nCode = nc.charCodeAt(0);
        if (nCode >= 48 && nCode <= 57) {
          numStr += nc;
          i++;
        } else if (nc === '.' && !hasDot) {
          hasDot = true;
          numStr += nc;
          i++;
        } else {
          break;
        }
      }
      const parsed = Number(numStr);
      if (!Number.isFinite(parsed)) return null;
      tokens.push({ kind: 'num', value: parsed });
      continue;
    }

    // 3-char & 2-char operators
    const three = expr.slice(i, i + 3);
    if (three === '===' || three === '!==') {
      tokens.push({ kind: 'op', op: three });
      i += 3;
      continue;
    }
    const two = expr.slice(i, i + 2);
    if (two === '==' || two === '!=' || two === '>=' || two === '<=' || two === '&&' || two === '||') {
      tokens.push({ kind: 'op', op: two });
      i += 2;
      continue;
    }

    // Single-char operators & punctuation
    if (ch === '+' || ch === '-' || ch === '*' || ch === '/' || ch === '%' || ch === '>' || ch === '<' || ch === '!') {
      tokens.push({ kind: 'op', op: ch });
      i++;
      continue;
    }
    if (ch === '(' || ch === ')' || ch === ',' || ch === '?' || ch === ':') {
      tokens.push({ kind: 'punc', ch });
      i++;
      continue;
    }

    // Identifier or dotted path (ASCII alpha, `_`, `$`, non-ASCII, digits, `.`, `[0]`)
    const isStart =
      (code >= 65 && code <= 90) ||
      (code >= 97 && code <= 122) ||
      ch === '_' ||
      ch === '$' ||
      code > 127;
    if (isStart) {
      let ident = '';
      while (i < n) {
        const ic = expr[i];
        const iCode = ic.charCodeAt(0);
        const ok =
          (iCode >= 65 && iCode <= 90) ||
          (iCode >= 97 && iCode <= 122) ||
          (iCode >= 48 && iCode <= 57) ||
          ic === '_' ||
          ic === '$' ||
          ic === '.' ||
          iCode > 127;
        if (!ok) break;
        ident += ic;
        i++;
      }
      if (ident === 'true') tokens.push({ kind: 'bool', value: true });
      else if (ident === 'false') tokens.push({ kind: 'bool', value: false });
      else if (ident === 'null') tokens.push({ kind: 'null', value: null });
      else if (ident === 'undefined') tokens.push({ kind: 'null', value: undefined });
      else tokens.push({ kind: 'ident', name: ident });
      continue;
    }

    return null;
  }

  return tokens;
}

function coerceFiniteNumber(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  if (typeof val === 'boolean') return val ? 1 : 0;
  if (val === null || val === undefined || val === '') return 0;
  const n = Number(val);
  return Number.isFinite(n) ? n : 0;
}

const SAFE_MATH_FUNCTIONS: Record<string, (...args: number[]) => number> = {
  'Math.round': (x = 0) => Math.round(x),
  'Math.floor': (x = 0) => Math.floor(x),
  'Math.ceil': (x = 0) => Math.ceil(x),
  'Math.abs': (x = 0) => Math.abs(x),
  'Math.min': (...xs) => (xs.length > 0 ? Math.min(...xs) : 0),
  'Math.max': (...xs) => (xs.length > 0 ? Math.max(...xs) : 0),
  round: (x = 0) => Math.round(x),
  floor: (x = 0) => Math.floor(x),
  ceil: (x = 0) => Math.ceil(x),
  abs: (x = 0) => Math.abs(x),
  min: (...xs) => (xs.length > 0 ? Math.min(...xs) : 0),
  max: (...xs) => (xs.length > 0 ? Math.max(...xs) : 0),
};

/**
 * Zero-`eval` safe recursive-descent expression evaluator supporting variable paths,
 * `+ - * / %`, `== != > >= < <= && ||`, ternary `? :`, string concatenation, and
 * `Math.round / floor / ceil / min / max / abs` with full prototype-pollution protection.
 */
export function evaluateSafeTemplateExpression(
  rawExpr: string,
  dict: Record<string, unknown>
): { ok: boolean; value: unknown } {
  const expr = rawExpr.trim();
  if (!expr) return { ok: false, value: undefined };
  if (DANGEROUS_PROTO_KEYS.has(expr)) {
    return { ok: true, value: undefined };
  }
  if (isValidBraceVarName(expr, true)) {
    if (expr === 'true') {
      return Object.prototype.hasOwnProperty.call(dict, 'true')
        ? { ok: true, value: dict.true }
        : { ok: true, value: true };
    }
    if (expr === 'false') {
      return Object.prototype.hasOwnProperty.call(dict, 'false')
        ? { ok: true, value: dict.false }
        : { ok: true, value: false };
    }
    return { ok: true, value: safeLookupVariablePath(dict, expr) };
  }

  const tokens = tokenizeSafeExpression(expr);
  if (!tokens || tokens.length === 0) {
    return { ok: false, value: undefined };
  }

  let pos = 0;
  let aborted = false;
  const peek = () => tokens[pos];
  const consume = () => tokens[pos++];

  const parseTernary = (): unknown => {
    const cond = parseLogicalOr();
    const next = peek();
    if (next?.kind === 'punc' && next.ch === '?') {
      consume();
      const truthyBranch = parseTernary();
      const colon = peek();
      if (!colon || colon.kind !== 'punc' || colon.ch !== ':') {
        aborted = true;
        return undefined;
      }
      consume();
      const falsyBranch = parseTernary();
      return cond ? truthyBranch : falsyBranch;
    }
    return cond;
  };

  const parseLogicalOr = (): unknown => {
    let left = parseLogicalAnd();
    while (peek()?.kind === 'op' && (peek() as { op: string }).op === '||') {
      consume();
      const right = parseLogicalAnd();
      left = left || right;
    }
    return left;
  };

  const parseLogicalAnd = (): unknown => {
    let left = parseEquality();
    while (peek()?.kind === 'op' && (peek() as { op: string }).op === '&&') {
      consume();
      const right = parseEquality();
      left = left && right;
    }
    return left;
  };

  const parseEquality = (): unknown => {
    let left = parseRelational();
    while (peek()?.kind === 'op') {
      const op = (peek() as { op: string }).op;
      if (op !== '==' && op !== '===' && op !== '!=' && op !== '!==') break;
      consume();
      const right = parseRelational();
      if (op === '===') left = left === right;
      else if (op === '!==') left = left !== right;
      else if (op === '==') left = left == right; // eslint-disable-line eqeqeq
      else left = left != right; // eslint-disable-line eqeqeq
    }
    return left;
  };

  const parseRelational = (): unknown => {
    let left = parseAdditive();
    while (peek()?.kind === 'op') {
      const op = (peek() as { op: string }).op;
      if (op !== '>' && op !== '>=' && op !== '<' && op !== '<=') break;
      consume();
      const right = parseAdditive();
      const bothStrings = typeof left === 'string' && typeof right === 'string' && Number.isNaN(Number(left));
      const lv = bothStrings ? (left as string) : coerceFiniteNumber(left);
      const rv = bothStrings ? (right as string) : coerceFiniteNumber(right);
      if (op === '>') left = lv > rv;
      else if (op === '>=') left = lv >= rv;
      else if (op === '<') left = lv < rv;
      else left = lv <= rv;
    }
    return left;
  };

  const parseAdditive = (): unknown => {
    let left = parseMultiplicative();
    while (peek()?.kind === 'op') {
      const op = (peek() as { op: string }).op;
      if (op !== '+' && op !== '-') break;
      consume();
      const right = parseMultiplicative();
      if (op === '+') {
        const leftIsNumeric =
          typeof left === 'number' ||
          (typeof left === 'string' && left.trim() !== '' && !Number.isNaN(Number(left)));
        const rightIsNumeric =
          typeof right === 'number' ||
          (typeof right === 'string' && right.trim() !== '' && !Number.isNaN(Number(right)));
        if (typeof left === 'string' && typeof right === 'string' && (!leftIsNumeric || !rightIsNumeric)) {
          left = `${left}${right}`;
        } else if ((typeof left === 'string' && !leftIsNumeric) || (typeof right === 'string' && !rightIsNumeric)) {
          left = `${left ?? ''}${right ?? ''}`;
        } else {
          const sum = coerceFiniteNumber(left) + coerceFiniteNumber(right);
          left = Math.round(sum * 1e10) / 1e10;
        }
      } else {
        const diff = coerceFiniteNumber(left) - coerceFiniteNumber(right);
        left = Math.round(diff * 1e10) / 1e10;
      }
    }
    return left;
  };

  const parseMultiplicative = (): unknown => {
    let left = parseUnary();
    while (peek()?.kind === 'op') {
      const op = (peek() as { op: string }).op;
      if (op !== '*' && op !== '/' && op !== '%') break;
      consume();
      const right = parseUnary();
      const lv = coerceFiniteNumber(left);
      const rv = coerceFiniteNumber(right);
      if (op === '*') {
        left = Math.round(lv * rv * 1e10) / 1e10;
      } else if (op === '/') {
        left = rv === 0 ? 0 : Math.round((lv / rv) * 1e10) / 1e10;
      } else {
        left = rv === 0 ? 0 : Math.round((lv % rv) * 1e10) / 1e10;
      }
    }
    return left;
  };

  const parseUnary = (): unknown => {
    const tok = peek();
    if (tok?.kind === 'op') {
      if (tok.op === '!') {
        consume();
        return !parseUnary();
      }
      if (tok.op === '-') {
        consume();
        return -coerceFiniteNumber(parseUnary());
      }
      if (tok.op === '+') {
        consume();
        return coerceFiniteNumber(parseUnary());
      }
    }
    return parsePrimary();
  };

  const parsePrimary = (): unknown => {
    const tok = peek();
    if (!tok) {
      aborted = true;
      return undefined;
    }
    if (tok.kind === 'num' || tok.kind === 'str' || tok.kind === 'bool' || tok.kind === 'null') {
      consume();
      return tok.value;
    }
    if (tok.kind === 'punc' && tok.ch === '(') {
      consume();
      const inner = parseTernary();
      const close = peek();
      if (!close || close.kind !== 'punc' || close.ch !== ')') {
        aborted = true;
        return undefined;
      }
      consume();
      return inner;
    }
    if (tok.kind === 'ident') {
      consume();
      if (tok.name.split('.').some((seg) => DANGEROUS_PROTO_KEYS.has(seg))) {
        return undefined;
      }
      if (peek()?.kind === 'punc' && (peek() as { ch: string }).ch === '(') {
        consume(); // '('
        const args: number[] = [];
        if (!(peek()?.kind === 'punc' && (peek() as { ch: string }).ch === ')')) {
          args.push(coerceFiniteNumber(parseTernary()));
          while (peek()?.kind === 'punc' && (peek() as { ch: string }).ch === ',') {
            consume();
            args.push(coerceFiniteNumber(parseTernary()));
          }
        }
        const closeParen = peek();
        if (!closeParen || closeParen.kind !== 'punc' || closeParen.ch !== ')') {
          aborted = true;
          return undefined;
        }
        consume();
        const fn = Object.prototype.hasOwnProperty.call(SAFE_MATH_FUNCTIONS, tok.name)
          ? SAFE_MATH_FUNCTIONS[tok.name]
          : undefined;
        if (!fn) {
          aborted = true;
          return undefined;
        }
        const res = fn(...args);
        return Number.isFinite(res) ? Math.round(res * 1e10) / 1e10 : 0;
      }
      if (tok.name === 'Math.PI') return Math.PI;
      return safeLookupVariablePath(dict, tok.name);
    }

    aborted = true;
    return undefined;
  };

  const value = parseTernary();
  if (aborted || pos !== tokens.length) {
    return { ok: false, value: undefined };
  }
  return { ok: true, value };
}

/**
 * Linear O(n) non-backtracking scanner for `{expr}`, `${expr}`, and `#{expr}` tokens
 * (both simple variable paths and safe arithmetic/ternary expressions).
 */
export function scanTemplateExpressionTokens(template: string): ITemplateVariableMatch[] {
  const matches: ITemplateVariableMatch[] = [];
  if (!template) return matches;

  const n = template.length;
  let i = 0;

  const findClosingBrace = (startIdx: number): number => {
    let j = startIdx;
    let inQuote = 0;
    while (j < n) {
      const cj = template.charCodeAt(j);
      if (cj === 0x0a /* \n */ || cj === 0x0d /* \r */) return -j;
      if (inQuote) {
        if (cj === 0x5c /* \ */ && j + 1 < n) {
          j += 2;
          continue;
        }
        if (cj === inQuote) inQuote = 0;
        j++;
        continue;
      }
      if (cj === 0x27 /* ' */ || cj === 0x22 /* " */) {
        inQuote = cj;
        j++;
        continue;
      }
      if (cj === 0x7d /* } */) return j;
      if (cj === 0x7b /* { */ || ((cj === 0x24 || cj === 0x23) && j + 1 < n && template.charCodeAt(j + 1) === 0x7b)) {
        return -j;
      }
      j++;
    }
    return -n;
  };

  while (i < n) {
    const ch = template.charCodeAt(i);

    if ((ch === 0x24 /* $ */ || ch === 0x23 /* # */) && i + 2 < n && template.charCodeAt(i + 1) === 0x7b /* { */) {
      const closeIdx = findClosingBrace(i + 2);
      if (closeIdx > i + 1) {
        const inner = String(template.slice(i + 2, closeIdx)).trim();
        if (inner && !RESERVED_SYSTEM_BRACE_NAMES.has(inner)) {
          matches.push({
            name: inner,
            rawToken: String(template.slice(i, closeIdx + 1)),
            start: i,
            end: closeIdx + 1,
            syntax: ch === 0x24 ? 'dollar' : 'hash',
          });
        }
        i = closeIdx + 1;
        continue;
      }
      i = Math.max(i + 2, -closeIdx);
      continue;
    }

    if (ch === 0x7b /* { */) {
      if (i + 1 < n && template.charCodeAt(i + 1) === 0x7b /* {{ */) {
        let k = i + 2;
        while (k < n) {
          const ck = template.charCodeAt(k);
          if (ck === 0x7d || ck === 0x7b || ck === 0x0a || ck === 0x0d) break;
          k++;
        }
        if (k > i + 2 && k + 1 < n && template.charCodeAt(k) === 0x7d && template.charCodeAt(k + 1) === 0x7d) {
          i = k + 2;
          continue;
        }
        i++;
        continue;
      }

      const closeIdx = findClosingBrace(i + 1);
      if (closeIdx > i && (closeIdx + 1 >= n || template.charCodeAt(closeIdx + 1) !== 0x7d)) {
        const inner = String(template.slice(i + 1, closeIdx)).trim();
        if (inner && !RESERVED_SYSTEM_BRACE_NAMES.has(inner)) {
          matches.push({
            name: inner,
            rawToken: String(template.slice(i, closeIdx + 1)),
            start: i,
            end: closeIdx + 1,
            syntax: 'brace',
          });
        }
        i = closeIdx + 1;
        continue;
      }

      i = Math.max(i + 1, -closeIdx);
      continue;
    }

    i++;
  }

  return matches;
}

/**
 * Substitutes `{var}`, `${var}`, `#{var}`, and safe expressions (`{price * qty}`, `{a > b ? 'Y' : 'N'}`)
 * in `template` using either a JSON-encoded key-value string (`{"name":"Alice"}`) or a record object,
 * with O(n) scanning, zero `eval`, and prototype-pollution protection.
 */
export function resolveMultiVariableText(
  template: string,
  rawInput: unknown,
  fallbackData?: Record<string, unknown>
): string {
  if (!template) return '';
  const tokens = scanTemplateExpressionTokens(template);
  if (tokens.length === 0) return template;

  const hasValidRawSource =
    mayBeJson(rawInput) || (Boolean(rawInput) && typeof rawInput === 'object' && !Array.isArray(rawInput));
  if (!hasValidRawSource && !fallbackData) {
    return template;
  }

  const dict = parseSafeKeyValueRecord(rawInput, fallbackData);
  const chunks: string[] = [];
  let cursor = 0;

  for (const tok of tokens) {
    if (tok.start > cursor) {
      chunks.push(template.slice(cursor, tok.start));
    }
    const evaluated = evaluateSafeTemplateExpression(tok.name, dict);
    if (!evaluated.ok) {
      chunks.push(tok.rawToken);
    } else if (evaluated.value !== undefined && evaluated.value !== null && typeof evaluated.value !== 'object') {
      chunks.push(String(evaluated.value));
    } else {
      chunks.push('');
    }
    cursor = tok.end;
  }

  if (cursor < template.length) {
    chunks.push(template.slice(cursor));
  }
  return chunks.join('');
}

// ============================================================================
// 3. `overflow: 'expand'` Dynamic Text Wrapping & Cross-Page Split Ranges
// ============================================================================

export function wrapPdfTextLines(
  text: string,
  innerWidthPt: number,
  fontSizePt = 12,
  bold = false,
  characterSpacingPt = 0
): string[] {
  const safeMaxW = Math.max(8, innerWidthPt);
  const paragraphs = (text ?? '').split('\n');
  const lines: string[] = [];

  for (const para of paragraphs) {
    if (!para) {
      lines.push('');
      continue;
    }
    let curLine = '';
    let curW = 0;
    for (const ch of para) {
      const cp = ch.codePointAt(0) ?? 0x20;
      const charW = cp > 127 ? fontSizePt : fontSizePt * (bold ? 0.58 : 0.56);
      const spacingDelta = curLine.length > 0 ? characterSpacingPt : 0;
      if (curW + spacingDelta + charW > safeMaxW && curLine.length > 0) {
        lines.push(curLine);
        curLine = ch;
        curW = charW;
      } else {
        curLine += ch;
        curW += spacingDelta + charW;
      }
    }
    if (curLine) {
      lines.push(curLine);
    }
  }

  return lines.length > 0 ? lines : [''];
}

export function computeExpandedTextHeightPt(
  element: Pick<IPdfTextElement, 'transform' | 'style' | 'columns' | 'columnGapPt' | 'overflow'>,
  resolvedText: string
): number {
  const baseHeightPt = element.transform.height;
  if (element.overflow && element.overflow !== 'expand') {
    return baseHeightPt;
  }

  const fontSizePt = element.style?.fontSize ?? 12;
  const lineHeightRatio = element.style?.lineHeight ?? 1.4;
  const lineHeightPt = fontSizePt * lineHeightRatio;
  const padPt = element.style?.padding ?? 4;
  const bold = element.style?.fontWeight === 'bold';
  const colCount = Math.min(3, Math.max(1, Math.floor(element.columns ?? 1)));
  const gapPt = Math.max(0, element.columnGapPt ?? 12);

  const innerW = Math.max(8, element.transform.width - padPt * 2);
  const colW = Math.max(8, (innerW - (colCount - 1) * gapPt) / colCount);
  const wrapped = wrapPdfTextLines(
    resolvedText,
    colW,
    fontSizePt,
    bold,
    element.style?.characterSpacing ?? 0
  );
  const linesPerCol = Math.max(1, Math.ceil(wrapped.length / colCount));
  const neededHeightPt = linesPerCol * lineHeightPt + padPt * 2;

  return Math.round(Math.max(baseHeightPt, neededHeightPt) * 100) / 100;
}

/**
 * Computes expanded height in millimeters (`mm`) for an `overflow: 'expand'` text element
 * so all wrapped lines fit without shrinking font size.
 */
export function computeExpandedTextHeightMm(
  element: Pick<IPdfTextElement, 'transform' | 'style' | 'columns' | 'columnGapPt' | 'overflow'>,
  resolvedText: string
): number {
  const heightPt = computeExpandedTextHeightPt(element, resolvedText);
  return Math.round((heightPt / PT_PER_MM) * 100) / 100;
}

export interface IDynamicLayoutItemInput {
  id: string;
  topMm: number;
  heightMm: number;
  expandedHeightMm?: number;
  lineHeightMm?: number;
  splittable?: boolean;
}

export interface IDynamicLayoutPlacement {
  id: string;
  origTopMm: number;
  origHeightMm: number;
  layoutTopMm: number;
  layoutHeightMm: number;
  layoutBottomMm: number;
  shiftYMm: number;
  lineHeightMm?: number;
  splittable: boolean;
}

export interface IDynamicLayoutSplitRange {
  pageIndex: number;
  startYMm: number;
  endYMm: number;
  heightMm: number;
  elementIds: string[];
  placements: IDynamicLayoutPlacement[];
}

export interface IDynamicLayoutSplitOptions {
  marginTopMm?: number;
  marginBottomMm?: number;
  resolvedTextsById?: Record<string, string>;
}

/**
 * Computes vertical dynamic layout shifts and clean cross-page split ranges (`[startYMm, endYMm]`)
 * when `overflow: 'expand'` elements expand beyond their initial template box or page height.
 */
export function computeDynamicLayoutSplitRanges(
  items: ReadonlyArray<IDynamicLayoutItemInput | IPdfPageElement>,
  pageHeightMm: number,
  optionsOrPadding?: IDynamicLayoutSplitOptions | [number, number, number, number]
): IDynamicLayoutSplitRange[] {
  let marginTopMm = 0;
  let marginBottomMm = 0;
  let resolvedTextsById: Record<string, string> | undefined;

  if (Array.isArray(optionsOrPadding)) {
    marginTopMm = Math.max(0, Number(optionsOrPadding[0]) || 0);
    marginBottomMm = Math.max(0, Number(optionsOrPadding[2]) || 0);
  } else if (optionsOrPadding) {
    marginTopMm = Math.max(0, optionsOrPadding.marginTopMm ?? 0);
    marginBottomMm = Math.max(0, optionsOrPadding.marginBottomMm ?? 0);
    resolvedTextsById = optionsOrPadding.resolvedTextsById;
  }

  const usableHeightMm = Math.max(10, pageHeightMm - marginTopMm - marginBottomMm);

  const normalized = items.map((item) => {
    if ('transform' in item) {
      const topMm = ptToMm(item.transform.top);
      const heightMm = ptToMm(item.transform.height);
      if (item.type === PdfElementType.TEXT && item.overflow === 'expand') {
        const resolved = resolvedTextsById?.[item.id] ?? item.content ?? '';
        const expandedHeightMm = computeExpandedTextHeightMm(item, resolved);
        const fsPt = item.style?.fontSize ?? 12;
        const lhPt = fsPt * (item.style?.lineHeight ?? 1.4);
        return {
          id: item.id,
          topMm,
          heightMm,
          expandedHeightMm,
          lineHeightMm: ptToMm(lhPt),
          splittable: true,
        };
      }
      if (item.type === PdfElementType.LIST && item.overflow === 'expand') {
        const fsPt = item.style?.fontSize ?? 10.5;
        const lhPt = fsPt * (item.style?.lineHeight ?? 1.55);
        const padPt = item.style?.padding ?? 6;
        const innerW = Math.max(8, item.transform.width - padPt * 2);
        let totalLines = 0;
        for (let idx = 0; idx < (item.items?.length ?? 0); idx++) {
          const prefix = item.listType === 'ordered' ? `${idx + 1}. ` : item.listType === 'check' ? '[x] ' : '* ';
          totalLines += wrapPdfTextLines(`${prefix}${item.items[idx] ?? ''}`, innerW, fsPt, false).length;
        }
        const neededPt = Math.max(item.transform.height, totalLines * lhPt + padPt * 2);
        return {
          id: item.id,
          topMm,
          heightMm,
          expandedHeightMm: ptToMm(neededPt),
          lineHeightMm: ptToMm(lhPt),
          splittable: true,
        };
      }
      return {
        id: item.id,
        topMm,
        heightMm,
        expandedHeightMm: heightMm,
        splittable: false,
      };
    }

    const expanded = Math.max(item.heightMm, item.expandedHeightMm ?? item.heightMm);
    return {
      id: item.id,
      topMm: item.topMm,
      heightMm: item.heightMm,
      expandedHeightMm: expanded,
      lineHeightMm: item.lineHeightMm,
      splittable: item.splittable ?? (expanded > item.heightMm || Boolean(item.lineHeightMm)),
    };
  });

  if (normalized.length === 0) {
    return [
      {
        pageIndex: 0,
        startYMm: marginTopMm,
        endYMm: marginTopMm + usableHeightMm,
        heightMm: usableHeightMm,
        elementIds: [],
        placements: [],
      },
    ];
  }

  const sorted = [...normalized].sort((a, b) => a.topMm - b.topMm || a.id.localeCompare(b.id));
  const placements: IDynamicLayoutPlacement[] = [];

  for (const cur of sorted) {
    let shiftYMm = 0;
    for (const prev of placements) {
      const prevOrigBottom = prev.origTopMm + prev.origHeightMm;
      const prevDelta = prev.layoutHeightMm - prev.origHeightMm;
      if (prevOrigBottom <= cur.topMm + 0.05 && (prev.shiftYMm + prevDelta) > shiftYMm) {
        shiftYMm = prev.shiftYMm + prevDelta;
      }
    }
    const layoutTopMm = Math.round((cur.topMm + shiftYMm) * 100) / 100;
    const layoutHeightMm = Math.round(cur.expandedHeightMm * 100) / 100;
    placements.push({
      id: cur.id,
      origTopMm: cur.topMm,
      origHeightMm: cur.heightMm,
      layoutTopMm,
      layoutHeightMm,
      layoutBottomMm: Math.round((layoutTopMm + layoutHeightMm) * 100) / 100,
      shiftYMm: Math.round(shiftYMm * 100) / 100,
      lineHeightMm: cur.lineHeightMm,
      splittable: cur.splittable,
    });
  }

  const maxBottomMm = Math.max(...placements.map((p) => p.layoutBottomMm));
  const ranges: IDynamicLayoutSplitRange[] = [];
  let cursorYMm = marginTopMm;
  let pageIndex = 0;

  while (cursorYMm < maxBottomMm - 0.05 || pageIndex === 0) {
    let sliceEndMm = cursorYMm + usableHeightMm;

    if (sliceEndMm < maxBottomMm - 0.05) {
      for (const pl of placements) {
        if (pl.layoutTopMm < sliceEndMm - 0.05 && pl.layoutBottomMm > sliceEndMm + 0.05) {
          if (!pl.splittable && pl.layoutTopMm > cursorYMm + 0.5 && pl.layoutHeightMm <= usableHeightMm) {
            sliceEndMm = Math.min(sliceEndMm, pl.layoutTopMm);
          } else if (pl.splittable && pl.lineHeightMm && pl.lineHeightMm > 0.5) {
            if (pl.layoutTopMm > cursorYMm + 0.5 && sliceEndMm - pl.layoutTopMm < pl.lineHeightMm) {
              sliceEndMm = Math.min(sliceEndMm, pl.layoutTopMm);
            } else {
              const insideMm = sliceEndMm - pl.layoutTopMm;
              const wholeLines = Math.max(1, Math.floor(insideMm / pl.lineHeightMm));
              const snappedEnd = pl.layoutTopMm + wholeLines * pl.lineHeightMm;
              if (snappedEnd > cursorYMm + 0.5 && snappedEnd < sliceEndMm) {
                sliceEndMm = snappedEnd;
              }
            }
          } else if (pl.layoutTopMm > cursorYMm + 0.5 && pl.layoutHeightMm <= usableHeightMm) {
            sliceEndMm = Math.min(sliceEndMm, pl.layoutTopMm);
          }
        }
      }
    }

    if (sliceEndMm <= cursorYMm + 0.1) {
      sliceEndMm = cursorYMm + usableHeightMm;
    }

    const roundedStart = Math.round(cursorYMm * 100) / 100;
    const roundedEnd = Math.round(sliceEndMm * 100) / 100;
    const overlapping = placements.filter(
      (pl) => pl.layoutBottomMm > roundedStart + 0.02 && pl.layoutTopMm < roundedEnd - 0.02
    );

    ranges.push({
      pageIndex,
      startYMm: roundedStart,
      endYMm: roundedEnd,
      heightMm: Math.round((roundedEnd - roundedStart) * 100) / 100,
      elementIds: overlapping.map((p) => p.id),
      placements: overlapping,
    });

    cursorYMm = sliceEndMm;
    pageIndex++;
    if (pageIndex > 500) break;
  }

  return ranges;
}

// ============================================================================
// 4. Dedicated `DATE` / `TIME` / `DATE_TIME` Formatting Engine
// ============================================================================

interface IParsedDateTimeParts {
  year: number;
  month: number; // 1..12
  day: number; // 1..31
  hours: number; // 0..23
  minutes: number; // 0..59
  seconds: number; // 0..59
}

const EN_MONTH_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const EN_MONTH_FULL = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
];

function parseDateTimeComponents(raw: string, dateKind?: PdfDateTimeKind): IParsedDateTimeParts | null {
  const trimmed = (raw ?? '').trim();
  if (!trimmed) return null;

  // 1. Pure time strings: `HH:mm`, `HH:mm:ss`, `hh:mm AM/PM`
  const timeOnlyMatch = /^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?(?:\.\d+)?(?:\s*(AM|PM|am|pm))?$/.exec(trimmed);
  if (timeOnlyMatch) {
    let hours = parseInt(timeOnlyMatch[1], 10);
    const minutes = parseInt(timeOnlyMatch[2], 10);
    const seconds = timeOnlyMatch[3] ? parseInt(timeOnlyMatch[3], 10) : 0;
    const meridiem = timeOnlyMatch[4]?.toUpperCase();
    if (meridiem === 'PM' && hours < 12) hours += 12;
    if (meridiem === 'AM' && hours === 12) hours = 0;
    if (hours >= 0 && hours <= 23 && minutes >= 0 && minutes <= 59 && seconds >= 0 && seconds <= 59) {
      return { year: 1970, month: 1, day: 1, hours, minutes, seconds };
    }
  }

  // 2. ISO / slash / CJK calendar date + optional wall-clock time:
  //    e.g. `2026-12-01`, `2026/12/01 14:30`, `2026-12-01T14:30:05Z`, `2026年12月01日 09:15:00`
  const lexicalMatch =
    /^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})日?(?:[T\s]+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?)?$/.exec(
      trimmed
    );
  if (lexicalMatch) {
    const year = parseInt(lexicalMatch[1], 10);
    const month = parseInt(lexicalMatch[2], 10);
    const day = parseInt(lexicalMatch[3], 10);
    const hours = lexicalMatch[4] ? parseInt(lexicalMatch[4], 10) : 0;
    const minutes = lexicalMatch[5] ? parseInt(lexicalMatch[5], 10) : 0;
    const seconds = lexicalMatch[6] ? parseInt(lexicalMatch[6], 10) : 0;
    if (
      month >= 1 &&
      month <= 12 &&
      day >= 1 &&
      day <= 31 &&
      hours >= 0 &&
      hours <= 23 &&
      minutes >= 0 &&
      minutes <= 59 &&
      seconds >= 0 &&
      seconds <= 59
    ) {
      return { year, month, day, hours, minutes, seconds };
    }
  }

  // 3. Epoch millisecond / second numeric string
  if (/^\d{10,13}$/.test(trimmed)) {
    const num = Number(trimmed);
    const ms = trimmed.length === 10 ? num * 1000 : num;
    const d = new Date(ms);
    if (!Number.isNaN(d.getTime())) {
      return {
        year: d.getUTCFullYear(),
        month: d.getUTCMonth() + 1,
        day: d.getUTCDate(),
        hours: d.getUTCHours(),
        minutes: d.getUTCMinutes(),
        seconds: d.getUTCSeconds(),
      };
    }
  }

  // 4. Fallback `Date.parse`
  const fallbackDate = new Date(trimmed);
  if (!Number.isNaN(fallbackDate.getTime())) {
    const useUtc = trimmed.endsWith('Z') || dateKind === 'date';
    return {
      year: useUtc ? fallbackDate.getUTCFullYear() : fallbackDate.getFullYear(),
      month: (useUtc ? fallbackDate.getUTCMonth() : fallbackDate.getMonth()) + 1,
      day: useUtc ? fallbackDate.getUTCDate() : fallbackDate.getDate(),
      hours: useUtc ? fallbackDate.getUTCHours() : fallbackDate.getHours(),
      minutes: useUtc ? fallbackDate.getUTCMinutes() : fallbackDate.getMinutes(),
      seconds: useUtc ? fallbackDate.getUTCSeconds() : fallbackDate.getSeconds(),
    };
  }

  return null;
}

export function getDefaultDateTimeFormat(dateKind: PdfDateTimeKind = 'dateTime'): string {
  if (dateKind === 'date') return 'YYYY/MM/DD';
  if (dateKind === 'time') return 'HH:mm';
  return 'YYYY/MM/DD HH:mm';
}

/**
 * Formats ISO dates, timestamps, or `HH:mm` strings according to `format`
 * (supporting both `YYYY/MM/DD HH:mm:ss` and `yyyy/MM/dd HH:mm:ss` tokens).
 */
export function formatPdfDateTimeValue(
  raw: string,
  format?: string,
  dateKind: PdfDateTimeKind = 'dateTime',
  locale?: string
): string {
  if (!raw || !raw.trim()) return '';
  const parts = parseDateTimeComponents(raw, dateKind);
  if (!parts) return raw;

  const pattern = format && format.trim() ? format : getDefaultDateTimeFormat(dateKind);
  const pad2 = (n: number) => String(n).padStart(2, '0');
  const pad4 = (n: number) => String(n).padStart(4, '0');
  const hour12 = parts.hours % 12 === 0 ? 12 : parts.hours % 12;
  const isPm = parts.hours >= 12;
  const loc = (locale || '').toLowerCase();
  const isZh = loc.startsWith('zh');
  const isJa = loc.startsWith('ja');

  const meridiemUpper = isZh ? (isPm ? '下午' : '上午') : isJa ? (isPm ? '午後' : '午前') : isPm ? 'PM' : 'AM';
  const meridiemLower = isZh || isJa ? meridiemUpper : isPm ? 'pm' : 'am';

  return pattern.replace(
    /YYYY|yyyy|YY|yy|MMMM|MMM|MM|M|DD|dd|D|d|HH|H|hh|h|mm|m|ss|s|A|a/g,
    (token) => {
      switch (token) {
        case 'YYYY':
        case 'yyyy':
          return pad4(parts.year);
        case 'YY':
        case 'yy':
          return pad2(parts.year % 100);
        case 'MMMM':
          return isZh || isJa ? `${parts.month}月` : (EN_MONTH_FULL[parts.month - 1] ?? pad2(parts.month));
        case 'MMM':
          return isZh || isJa ? `${parts.month}月` : (EN_MONTH_SHORT[parts.month - 1] ?? pad2(parts.month));
        case 'MM':
          return pad2(parts.month);
        case 'M':
          return String(parts.month);
        case 'DD':
        case 'dd':
          return pad2(parts.day);
        case 'D':
        case 'd':
          return String(parts.day);
        case 'HH':
          return pad2(parts.hours);
        case 'H':
          return String(parts.hours);
        case 'hh':
          return pad2(hour12);
        case 'h':
          return String(hour12);
        case 'mm':
          return pad2(parts.minutes);
        case 'm':
          return String(parts.minutes);
        case 'ss':
          return pad2(parts.seconds);
        case 's':
          return String(parts.seconds);
        case 'A':
          return meridiemUpper;
        case 'a':
          return meridiemLower;
        default:
          return token;
      }
    }
  );
}

/**
 * Normalizes a date/time value for HTML `<input type="date" | "time" | "datetime-local">`.
 */
export function toHtmlDateTimeInputValue(raw: string, dateKind: PdfDateTimeKind): string {
  const parts = parseDateTimeComponents(raw, dateKind);
  if (!parts) return '';
  const p2 = (n: number) => String(n).padStart(2, '0');
  const p4 = (n: number) => String(n).padStart(4, '0');
  if (dateKind === 'date') {
    return `${p4(parts.year)}-${p2(parts.month)}-${p2(parts.day)}`;
  }
  if (dateKind === 'time') {
    return parts.seconds > 0
      ? `${p2(parts.hours)}:${p2(parts.minutes)}:${p2(parts.seconds)}`
      : `${p2(parts.hours)}:${p2(parts.minutes)}`;
  }
  return `${p4(parts.year)}-${p2(parts.month)}-${p2(parts.day)}T${p2(parts.hours)}:${p2(parts.minutes)}`;
}

// ============================================================================
// 5. JPEG EXIF Orientation Parser (`II` & `MM` TIFF IFD `0x0112`) & Matrix
// ============================================================================

export type PdfExifOrientation = 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8;

export type PdfExifMatrixTuple = [number, number, number, number, number, number];

/**
 * Parses JPEG APP1 (`0xFFE1`) `Exif\0\0` TIFF IFD0 tag `0x0112` in both little-endian (`II`)
 * and big-endian (`MM`) byte orders, returning EXIF orientation `1..8` (`1` when absent/non-JPEG).
 */
export function readJpegExifOrientation(jpegBytes: Uint8Array): PdfExifOrientation {
  if (!jpegBytes || jpegBytes.length < 4) return 1;
  if (jpegBytes[0] !== 0xff || jpegBytes[1] !== 0xd8) return 1;

  let offset = 2;
  const len = jpegBytes.length;

  while (offset + 1 < len) {
    if (jpegBytes[offset] !== 0xff) return 1;
    while (offset + 1 < len && jpegBytes[offset + 1] === 0xff) {
      offset++;
    }
    if (offset + 1 >= len) return 1;

    const marker = jpegBytes[offset + 1];
    // EOI (0xD9) or SOS (0xDA) ends metadata markers
    if (marker === 0xd9 || marker === 0xda) return 1;
    // Standalone markers without payload length
    if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
      offset += 2;
      continue;
    }

    if (offset + 3 >= len) return 1;
    const segLen = (jpegBytes[offset + 2] << 8) | jpegBytes[offset + 3];
    if (segLen < 2 || offset + 2 + segLen > len) return 1;

    if (marker === 0xe1 && segLen >= 16) {
      const payloadStart = offset + 4;
      const isExifHeader =
        jpegBytes[payloadStart] === 0x45 && // 'E'
        jpegBytes[payloadStart + 1] === 0x78 && // 'x'
        jpegBytes[payloadStart + 2] === 0x69 && // 'i'
        jpegBytes[payloadStart + 3] === 0x66 && // 'f'
        jpegBytes[payloadStart + 4] === 0x00 &&
        jpegBytes[payloadStart + 5] === 0x00;

      if (isExifHeader) {
        const tiffStart = payloadStart + 6;
        const tiffEnd = offset + 2 + segLen;
        if (tiffStart + 8 <= tiffEnd) {
          const b0 = jpegBytes[tiffStart];
          const b1 = jpegBytes[tiffStart + 1];
          const isLittleEndian = b0 === 0x49 && b1 === 0x49; // 'II'
          const isBigEndian = b0 === 0x4d && b1 === 0x4d; // 'MM'

          if (isLittleEndian || isBigEndian) {
            const readU16 = (pos: number): number =>
              isLittleEndian
                ? jpegBytes[pos] | (jpegBytes[pos + 1] << 8)
                : (jpegBytes[pos] << 8) | jpegBytes[pos + 1];

            const readU32 = (pos: number): number =>
              isLittleEndian
                ? (jpegBytes[pos] |
                    (jpegBytes[pos + 1] << 8) |
                    (jpegBytes[pos + 2] << 16) |
                    (jpegBytes[pos + 3] << 24)) >>>
                  0
                : ((jpegBytes[pos] << 24) |
                    (jpegBytes[pos + 1] << 16) |
                    (jpegBytes[pos + 2] << 8) |
                    jpegBytes[pos + 3]) >>>
                  0;

            const tiffMagic = readU16(tiffStart + 2);
            if (tiffMagic === 0x002a) {
              const ifd0Offset = readU32(tiffStart + 4);
              const ifd0Pos = tiffStart + ifd0Offset;
              if (ifd0Pos + 2 <= tiffEnd) {
                const entryCount = readU16(ifd0Pos);
                for (let e = 0; e < entryCount; e++) {
                  const entryPos = ifd0Pos + 2 + e * 12;
                  if (entryPos + 12 > tiffEnd) break;
                  const tag = readU16(entryPos);
                  if (tag === 0x0112) {
                    const fieldType = readU16(entryPos + 2);
                    let val: number;
                    if (fieldType === 3) {
                      val = readU16(entryPos + 8);
                    } else if (fieldType === 4) {
                      val = readU32(entryPos + 8);
                    } else {
                      val = jpegBytes[entryPos + 8];
                    }
                    if (val >= 1 && val <= 8) {
                      return val as PdfExifOrientation;
                    }
                    return 1;
                  }
                }
              }
            }
          }
        }
      }
    }

    offset += 2 + segLen;
  }

  return 1;
}

export function isExifDimensionsSwapped(orientation: PdfExifOrientation): boolean {
  return orientation >= 5 && orientation <= 8;
}

/**
 * Computes the PDF 6-element affine transformation matrix `[a, b, c, d, e, f]` (`cm` operator)
 * mapping a unit `[0, 1] x [0, 1]` PDF Image XObject upright onto target rectangle `(x, y, width, height)`.
 */
export function computeExifTransformMatrix(orientation: PdfExifOrientation): PdfExifMatrixTuple;
export function computeExifTransformMatrix(
  orientation: PdfExifOrientation,
  width: number,
  height: number
): PdfExifMatrixTuple;
export function computeExifTransformMatrix(
  orientation: PdfExifOrientation,
  x: number,
  y: number,
  width: number,
  height: number
): PdfExifMatrixTuple;
export function computeExifTransformMatrix(
  orientation: PdfExifOrientation,
  arg1?: number,
  arg2?: number,
  arg3?: number,
  arg4?: number
): PdfExifMatrixTuple {
  let x = 0;
  let y = 0;
  let w = 1;
  let h = 1;

  if (arg3 !== undefined && arg4 !== undefined) {
    x = arg1 ?? 0;
    y = arg2 ?? 0;
    w = arg3;
    h = arg4;
  } else if (arg1 !== undefined && arg2 !== undefined) {
    w = arg1;
    h = arg2;
  }

  const norm = (v: number) => (Object.is(v, -0) ? 0 : Math.round(v * 10000) / 10000);

  switch (orientation) {
    case 2: // Mirror horizontal
      return [norm(-w), 0, 0, norm(h), norm(x + w), norm(y)];
    case 3: // Rotate 180 deg
      return [norm(-w), 0, 0, norm(-h), norm(x + w), norm(y + h)];
    case 4: // Mirror vertical
      return [norm(w), 0, 0, norm(-h), norm(x), norm(y + h)];
    case 5: // Transpose (mirror horizontal + 270 CW)
      return [0, norm(-h), norm(-w), 0, norm(x + w), norm(y + h)];
    case 6: // Rotate 90 deg CW to stand upright
      return [0, norm(-h), norm(w), 0, norm(x), norm(y + h)];
    case 7: // Transverse (mirror horizontal + 90 CW)
      return [0, norm(h), norm(w), 0, norm(x), norm(y)];
    case 8: // Rotate 270 deg CW (90 CCW) to stand upright
      return [0, norm(h), norm(-w), 0, norm(x + w), norm(y)];
    case 1:
    default:
      return [norm(w), 0, 0, norm(h), norm(x), norm(y)];
  }
}

// ============================================================================
// 6. Inline Markdown Span Parser (`**bold**`, `*italic*`, `~~strike~~`, `` `code` ``, `[label](url|#dest)`)
// ============================================================================

export function parseInlineMarkdownToSpans(rawText: string): IPdfRichTextSpan[] {
  if (!rawText) return [];
  const spans: IPdfRichTextSpan[] = [];

  const pushPlain = (
    text: string,
    ctx: { bold?: boolean; italic?: boolean; strikethrough?: boolean; linkUrl?: string; linkDest?: string; linkPageIndex?: number }
  ) => {
    if (!text) return;
    const prev = spans[spans.length - 1];
    if (
      prev &&
      !prev.code &&
      Boolean(prev.bold) === Boolean(ctx.bold) &&
      Boolean(prev.italic) === Boolean(ctx.italic) &&
      Boolean(prev.strikethrough) === Boolean(ctx.strikethrough) &&
      prev.linkUrl === ctx.linkUrl &&
      prev.linkDest === ctx.linkDest &&
      prev.linkPageIndex === ctx.linkPageIndex
    ) {
      prev.text += text;
      return;
    }
    spans.push({
      text,
      ...(ctx.bold ? { bold: true } : {}),
      ...(ctx.italic ? { italic: true } : {}),
      ...(ctx.strikethrough ? { strikethrough: true } : {}),
      ...(ctx.linkUrl || ctx.linkDest || ctx.linkPageIndex !== undefined ? { underline: true, color: '#2C53F1' } : {}),
      ...(ctx.linkUrl ? { linkUrl: ctx.linkUrl } : {}),
      ...(ctx.linkDest ? { linkDest: ctx.linkDest } : {}),
      ...(ctx.linkPageIndex !== undefined ? { linkPageIndex: ctx.linkPageIndex } : {}),
    });
  };

  const parseSegment = (
    src: string,
    ctx: { bold?: boolean; italic?: boolean; strikethrough?: boolean; linkUrl?: string; linkDest?: string; linkPageIndex?: number }
  ) => {
    let i = 0;
    const len = src.length;
    let plainBuf = '';

    const flush = () => {
      if (plainBuf) {
        pushPlain(plainBuf, ctx);
        plainBuf = '';
      }
    };

    while (i < len) {
      // Inline code: `...`
      if (src[i] === '`') {
        const end = src.indexOf('`', i + 1);
        if (end > i + 1) {
          flush();
          spans.push({
            text: src.slice(i + 1, end),
            code: true,
            backgroundColor: '#F3F5FF',
            ...(ctx.bold ? { bold: true } : {}),
            ...(ctx.italic ? { italic: true } : {}),
            ...(ctx.strikethrough ? { strikethrough: true } : {}),
          });
          i = end + 1;
          continue;
        }
      }

      // Link: [label](target)
      if (src[i] === '[') {
        const closeBracket = src.indexOf(']', i + 1);
        if (closeBracket > i && src[closeBracket + 1] === '(') {
          const closeParen = src.indexOf(')', closeBracket + 2);
          if (closeParen > closeBracket + 1) {
            const label = src.slice(i + 1, closeBracket);
            const target = src.slice(closeBracket + 2, closeParen).trim();
            flush();
            let linkUrl: string | undefined;
            let linkDest: string | undefined;
            let linkPageIndex: number | undefined;
            if (target.startsWith('#')) {
              const anchor = target.slice(1).trim();
              linkDest = anchor;
              const pageMatch = /^(?:page[=_-]?|p)?(\d+)$/i.exec(anchor);
              if (pageMatch) {
                linkPageIndex = Math.max(0, parseInt(pageMatch[1], 10) - 1);
              }
            } else if (target) {
              linkUrl = target;
            }
            parseSegment(label || target, {
              ...ctx,
              linkUrl,
              linkDest,
              linkPageIndex,
            });
            i = closeParen + 1;
            continue;
          }
        }
      }

      // Bold + Italic: ***...***
      if (src.startsWith('***', i)) {
        const end = src.indexOf('***', i + 3);
        if (end > i + 3) {
          flush();
          parseSegment(src.slice(i + 3, end), { ...ctx, bold: true, italic: true });
          i = end + 3;
          continue;
        }
      }

      // Bold: **...** or __...__
      if (src.startsWith('**', i) || src.startsWith('__', i)) {
        const delim = src.slice(i, i + 2);
        const end = src.indexOf(delim, i + 2);
        if (end > i + 2) {
          flush();
          parseSegment(src.slice(i + 2, end), { ...ctx, bold: true });
          i = end + 2;
          continue;
        }
      }

      // Strikethrough: ~~...~~
      if (src.startsWith('~~', i)) {
        const end = src.indexOf('~~', i + 2);
        if (end > i + 2) {
          flush();
          parseSegment(src.slice(i + 2, end), { ...ctx, strikethrough: true });
          i = end + 2;
          continue;
        }
      }

      // Italic: *...* or _..._
      if (src[i] === '*' || src[i] === '_') {
        const delim = src[i];
        const end = src.indexOf(delim, i + 1);
        if (end > i + 1 && src[end - 1] !== ' ' && src[i + 1] !== ' ') {
          flush();
          parseSegment(src.slice(i + 1, end), { ...ctx, italic: true });
          i = end + 1;
          continue;
        }
      }

      plainBuf += src[i];
      i++;
    }
    flush();
  };

  parseSegment(rawText, {});
  return spans;
}

// ============================================================================
// 7. 4/8-Digit Hex Alpha (`#RGBA` / `#RRGGBBAA`) & CMYK Color Space Conversion
// ============================================================================

export interface IParsedPdfColor {
  r: number;
  g: number;
  b: number;
  a: number;
  c: number;
  m: number;
  y: number;
  k: number;
  sourceSpace: 'rgb' | 'cmyk';
}

function clamp01(v: number): number {
  if (!Number.isFinite(v)) return 0;
  return Math.max(0, Math.min(1, v));
}

export function rgbToCmyk(r: number, g: number, b: number): { c: number; m: number; y: number; k: number } {
  const cr = clamp01(r);
  const cg = clamp01(g);
  const cb = clamp01(b);
  const k = 1 - Math.max(cr, cg, cb);
  if (k >= 1 - 1e-6) {
    return { c: 0, m: 0, y: 0, k: 1 };
  }
  const denom = 1 - k;
  return {
    c: Math.round(((1 - cr - k) / denom) * 10000) / 10000,
    m: Math.round(((1 - cg - k) / denom) * 10000) / 10000,
    y: Math.round(((1 - cb - k) / denom) * 10000) / 10000,
    k: Math.round(k * 10000) / 10000,
  };
}

export function cmykToRgb(c: number, m: number, y: number, k: number): { r: number; g: number; b: number } {
  const cc = clamp01(c);
  const cm = clamp01(m);
  const cy = clamp01(y);
  const ck = clamp01(k);
  return {
    r: Math.round((1 - cc) * (1 - ck) * 10000) / 10000,
    g: Math.round((1 - cm) * (1 - ck) * 10000) / 10000,
    b: Math.round((1 - cy) * (1 - ck) * 10000) / 10000,
  };
}

const NAMED_SVG_COLORS: Record<string, string> = {
  black: '#000000',
  white: '#ffffff',
  red: '#ef4444',
  green: '#16a34a',
  blue: '#2563eb',
  yellow: '#facc15',
  orange: '#f97316',
  purple: '#9333ea',
  gray: '#6b7280',
  grey: '#6b7280',
  navy: '#1e3a8a',
  teal: '#0d9488',
  cyan: '#06b6d4',
  magenta: '#db2777',
  currentcolor: '#1b1c1f',
};

/**
 * Parses `#RGB`, `#RGBA`, `#RRGGBB`, `#RRGGBBAA`, `rgb(...)`, `rgba(...)`, `cmyk(...)`, and common named SVG colors
 * into normalized `[0..1]` RGB + alpha + CMYK components.
 */
export function parsePdfColorWithAlpha(raw?: string): IParsedPdfColor | null {
  if (!raw) return null;
  let trimmed = raw.trim();
  if (!trimmed || trimmed.toLowerCase() === 'transparent' || trimmed.toLowerCase() === 'none') {
    return null;
  }

  const lower = trimmed.toLowerCase();
  if (NAMED_SVG_COLORS[lower]) {
    trimmed = NAMED_SVG_COLORS[lower];
  }

  if (lower.startsWith('cmyk(') && lower.endsWith(')')) {
    const inner = lower.slice(5, -1).trim();
    const parts = inner.split(/[\s,/]+/).filter(Boolean);
    if (parts.length >= 4) {
      const parseComp = (s: string) => {
        if (s.endsWith('%')) return clamp01(parseFloat(s) / 100);
        const v = parseFloat(s);
        return v > 1 ? clamp01(v / 100) : clamp01(v);
      };
      const c = parseComp(parts[0]);
      const m = parseComp(parts[1]);
      const y = parseComp(parts[2]);
      const k = parseComp(parts[3]);
      const a = parts[4] !== undefined ? clamp01(parseFloat(parts[4])) : 1;
      const rgbOut = cmykToRgb(c, m, y, k);
      return { ...rgbOut, a, c, m, y, k, sourceSpace: 'cmyk' };
    }
  }

  if ((lower.startsWith('rgb(') || lower.startsWith('rgba(')) && lower.endsWith(')')) {
    const inner = lower.slice(lower.indexOf('(') + 1, -1).trim();
    const parts = inner.split(/[\s,/]+/).filter(Boolean);
    if (parts.length >= 3) {
      const parseRgbByte = (s: string) =>
        s.endsWith('%') ? clamp01(parseFloat(s) / 100) : clamp01(parseFloat(s) / 255);
      const r = parseRgbByte(parts[0]);
      const g = parseRgbByte(parts[1]);
      const b = parseRgbByte(parts[2]);
      const a = parts[3] !== undefined ? (parts[3].endsWith('%') ? clamp01(parseFloat(parts[3]) / 100) : clamp01(parseFloat(parts[3]))) : 1;
      const cmykOut = rgbToCmyk(r, g, b);
      return { r, g, b, a, ...cmykOut, sourceSpace: 'rgb' };
    }
  }

  const cleaned = trimmed.startsWith('#') ? trimmed.slice(1).trim() : trimmed;
  if (/^[0-9a-fA-F]{3}$/.test(cleaned)) {
    const r = parseInt(cleaned[0] + cleaned[0], 16) / 255;
    const g = parseInt(cleaned[1] + cleaned[1], 16) / 255;
    const b = parseInt(cleaned[2] + cleaned[2], 16) / 255;
    return { r, g, b, a: 1, ...rgbToCmyk(r, g, b), sourceSpace: 'rgb' };
  }
  if (/^[0-9a-fA-F]{4}$/.test(cleaned)) {
    const r = parseInt(cleaned[0] + cleaned[0], 16) / 255;
    const g = parseInt(cleaned[1] + cleaned[1], 16) / 255;
    const b = parseInt(cleaned[2] + cleaned[2], 16) / 255;
    const a = parseInt(cleaned[3] + cleaned[3], 16) / 255;
    if (a <= 0) return null;
    return { r, g, b, a: Math.round(a * 10000) / 10000, ...rgbToCmyk(r, g, b), sourceSpace: 'rgb' };
  }
  if (/^[0-9a-fA-F]{6}$/.test(cleaned)) {
    const r = parseInt(cleaned.slice(0, 2), 16) / 255;
    const g = parseInt(cleaned.slice(2, 4), 16) / 255;
    const b = parseInt(cleaned.slice(4, 6), 16) / 255;
    return { r, g, b, a: 1, ...rgbToCmyk(r, g, b), sourceSpace: 'rgb' };
  }
  if (/^[0-9a-fA-F]{8}$/.test(cleaned)) {
    const r = parseInt(cleaned.slice(0, 2), 16) / 255;
    const g = parseInt(cleaned.slice(2, 4), 16) / 255;
    const b = parseInt(cleaned.slice(4, 6), 16) / 255;
    const a = parseInt(cleaned.slice(6, 8), 16) / 255;
    if (a <= 0) return null;
    return { r, g, b, a: Math.round(a * 10000) / 10000, ...rgbToCmyk(r, g, b), sourceSpace: 'rgb' };
  }

  return null;
}

// ============================================================================
// 8. Dynamic Cross-Page `LIST` Item Splitting
// ============================================================================

export interface IPdfListPageChunk {
  chunkIndex: number;
  startIndex: number;
  items: string[];
}

export function paginatePdfListItems(
  el: Pick<IPdfListElement, 'items' | 'listType' | 'style' | 'transform'>,
  resolvedItems: string[],
  pageHeightPt: number,
  marginTopPt = 36,
  marginBottomPt = 36
): IPdfListPageChunk[] {
  if (resolvedItems.length === 0) {
    return [{ chunkIndex: 0, startIndex: 0, items: [] }];
  }

  const fsPt = el.style?.fontSize ?? 10.5;
  const lhPt = fsPt * (el.style?.lineHeight ?? 1.55);
  const padPt = el.style?.padding ?? 6;
  const innerW = Math.max(8, el.transform.width - padPt * 2);

  const firstPageBudgetPt = Math.max(lhPt + padPt * 2, pageHeightPt - marginBottomPt - el.transform.top);
  const nextPageBudgetPt = Math.max(lhPt + padPt * 2, pageHeightPt - marginTopPt - marginBottomPt);

  const chunks: IPdfListPageChunk[] = [];
  let curItems: string[] = [];
  let curStartIdx = 0;
  let usedPt = padPt * 2;
  let budgetPt = firstPageBudgetPt;

  for (let idx = 0; idx < resolvedItems.length; idx++) {
    const prefix = el.listType === 'ordered' ? `${idx + 1}. ` : el.listType === 'check' ? '[x] ' : '* ';
    const lineCount = Math.max(1, wrapPdfTextLines(`${prefix}${resolvedItems[idx]}`, innerW, fsPt, false).length);
    const itemHeightPt = lineCount * lhPt;

    if (curItems.length > 0 && usedPt + itemHeightPt > budgetPt + 0.5) {
      chunks.push({
        chunkIndex: chunks.length,
        startIndex: curStartIdx,
        items: curItems,
      });
      curItems = [resolvedItems[idx]];
      curStartIdx = idx;
      usedPt = padPt * 2 + itemHeightPt;
      budgetPt = nextPageBudgetPt;
    } else {
      curItems.push(resolvedItems[idx]);
      usedPt += itemHeightPt;
    }
  }

  if (curItems.length > 0) {
    chunks.push({
      chunkIndex: chunks.length,
      startIndex: curStartIdx,
      items: curItems,
    });
  }

  return chunks;
}

// ============================================================================
// 9. Equal-Gap Distribution Snap Guides, Cascade Paste & Signature Smoothing
// ============================================================================

export interface ISnapGuideLine {
  axis: 'x' | 'y';
  posPt: number;
  kind?: 'align' | 'gap';
  gapStartPt?: number;
  gapEndPt?: number;
  crossPosPt?: number;
  gapValuePt?: number;
}

export interface ISmartSnapBox {
  id: string;
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface IComputeSmartSnapParams {
  stationaryBoxes: ReadonlyArray<ISmartSnapBox>;
  candidateLeft: number;
  candidateTop: number;
  width: number;
  height: number;
  pageWidth: number;
  pageHeight: number;
  snapEnabled?: boolean;
  thresholdPt?: number;
}

/**
 * Computes magnetic edge/center alignment snap guides AND equal-spacing distribution guides
 * (`gap(A, B) === gap(B, C)` along both horizontal and vertical axes).
 */
export function computeSmartSnapWithEqualGap(
  params: IComputeSmartSnapParams
): { left: number; top: number; guides: ISnapGuideLine[] } {
  const {
    stationaryBoxes,
    candidateLeft,
    candidateTop,
    width,
    height,
    pageWidth,
    pageHeight,
    snapEnabled = true,
    thresholdPt = 4,
  } = params;

  if (!snapEnabled) {
    return { left: candidateLeft, top: candidateTop, guides: [] };
  }

  const guides: ISnapGuideLine[] = [];
  const marginPt = mmToPt(10);
  const xTargets = [0, pageWidth / 2, pageWidth, marginPt, pageWidth - marginPt];
  const yTargets = [0, pageHeight / 2, pageHeight, marginPt, pageHeight - marginPt];

  for (const other of stationaryBoxes) {
    xTargets.push(other.left, other.left + other.width / 2, other.left + other.width);
    yTargets.push(other.top, other.top + other.height / 2, other.top + other.height);
  }

  // 1. Horizontal edge/center alignment + equal-gap distribution (`gap(A,B) === gap(B,C)`)
  let snappedLeft = candidateLeft;
  let bestDx = thresholdPt + 1;
  let alignXGuide: ISnapGuideLine | null = null;
  let gapXGuides: ISnapGuideLine[] | null = null;

  const xAnchors = [
    { offset: 0, val: candidateLeft },
    { offset: width / 2, val: candidateLeft + width / 2 },
    { offset: width, val: candidateLeft + width },
  ];
  for (const anchor of xAnchors) {
    for (const t of xTargets) {
      const dist = Math.abs(anchor.val - t);
      if (dist < bestDx && dist <= thresholdPt) {
        bestDx = dist;
        snappedLeft = t - anchor.offset;
        alignXGuide = { axis: 'x', posPt: t, kind: 'align' };
        gapXGuides = null;
      }
    }
  }

  const sortedX = [...stationaryBoxes].sort((a, b) => a.left - b.left || a.top - b.top);
  for (let i = 0; i < sortedX.length; i++) {
    const a = sortedX[i];
    const aRight = a.left + a.width;
    for (let j = i + 1; j < sortedX.length; j++) {
      const b = sortedX[j];
      if (b.left < aRight - 0.01) continue;
      const bRight = b.left + b.width;
      const gap = b.left - aRight;
      const crossY = (a.top + a.height / 2 + b.top + b.height / 2 + candidateTop + height / 2) / 3;

      // Case X1: A --gap-- B --gap-- Moving
      const targetAfterB = bRight + gap;
      const distAfter = Math.abs(candidateLeft - targetAfterB);
      if (distAfter < bestDx && distAfter <= thresholdPt) {
        bestDx = distAfter;
        snappedLeft = Math.round(targetAfterB * 100) / 100;
        alignXGuide = null;
        gapXGuides = [
          {
            axis: 'x',
            posPt: (aRight + b.left) / 2,
            kind: 'gap',
            gapStartPt: aRight,
            gapEndPt: b.left,
            crossPosPt: crossY,
            gapValuePt: Math.round(gap * 100) / 100,
          },
          {
            axis: 'x',
            posPt: (bRight + snappedLeft) / 2,
            kind: 'gap',
            gapStartPt: bRight,
            gapEndPt: snappedLeft,
            crossPosPt: crossY,
            gapValuePt: Math.round(gap * 100) / 100,
          },
        ];
      }

      // Case X2: Moving --gap-- A --gap-- B
      const targetBeforeA = a.left - gap - width;
      const distBefore = Math.abs(candidateLeft - targetBeforeA);
      if (distBefore < bestDx && distBefore <= thresholdPt) {
        bestDx = distBefore;
        snappedLeft = Math.round(targetBeforeA * 100) / 100;
        alignXGuide = null;
        gapXGuides = [
          {
            axis: 'x',
            posPt: (snappedLeft + width + a.left) / 2,
            kind: 'gap',
            gapStartPt: snappedLeft + width,
            gapEndPt: a.left,
            crossPosPt: crossY,
            gapValuePt: Math.round(gap * 100) / 100,
          },
          {
            axis: 'x',
            posPt: (aRight + b.left) / 2,
            kind: 'gap',
            gapStartPt: aRight,
            gapEndPt: b.left,
            crossPosPt: crossY,
            gapValuePt: Math.round(gap * 100) / 100,
          },
        ];
      }

      // Case X3: A --gapMid-- Moving --gapMid-- B
      if (gap > width) {
        const targetMid = (aRight + b.left - width) / 2;
        const distMid = Math.abs(candidateLeft - targetMid);
        if (distMid < bestDx && distMid <= thresholdPt) {
          bestDx = distMid;
          snappedLeft = Math.round(targetMid * 100) / 100;
          const midGap = (gap - width) / 2;
          alignXGuide = null;
          gapXGuides = [
            {
              axis: 'x',
              posPt: (aRight + snappedLeft) / 2,
              kind: 'gap',
              gapStartPt: aRight,
              gapEndPt: snappedLeft,
              crossPosPt: crossY,
              gapValuePt: Math.round(midGap * 100) / 100,
            },
            {
              axis: 'x',
              posPt: (snappedLeft + width + b.left) / 2,
              kind: 'gap',
              gapStartPt: snappedLeft + width,
              gapEndPt: b.left,
              crossPosPt: crossY,
              gapValuePt: Math.round(midGap * 100) / 100,
            },
          ];
        }
      }
    }
  }
  if (alignXGuide) guides.push(alignXGuide);
  if (gapXGuides) guides.push(...gapXGuides);

  // 2. Vertical edge/center alignment + equal-gap distribution (`gap(A,B) === gap(B,C)`)
  let snappedTop = candidateTop;
  let bestDy = thresholdPt + 1;
  let alignYGuide: ISnapGuideLine | null = null;
  let gapYGuides: ISnapGuideLine[] | null = null;

  const yAnchors = [
    { offset: 0, val: candidateTop },
    { offset: height / 2, val: candidateTop + height / 2 },
    { offset: height, val: candidateTop + height },
  ];
  for (const anchor of yAnchors) {
    for (const t of yTargets) {
      const dist = Math.abs(anchor.val - t);
      if (dist < bestDy && dist <= thresholdPt) {
        bestDy = dist;
        snappedTop = t - anchor.offset;
        alignYGuide = { axis: 'y', posPt: t, kind: 'align' };
        gapYGuides = null;
      }
    }
  }

  const sortedY = [...stationaryBoxes].sort((a, b) => a.top - b.top || a.left - b.left);
  for (let i = 0; i < sortedY.length; i++) {
    const a = sortedY[i];
    const aBottom = a.top + a.height;
    for (let j = i + 1; j < sortedY.length; j++) {
      const b = sortedY[j];
      if (b.top < aBottom - 0.01) continue;
      const bBottom = b.top + b.height;
      const gap = b.top - aBottom;
      const crossX = (a.left + a.width / 2 + b.left + b.width / 2 + snappedLeft + width / 2) / 3;

      // Case Y1: A --gap-- B --gap-- Moving
      const targetBelowB = bBottom + gap;
      const distBelow = Math.abs(candidateTop - targetBelowB);
      if (distBelow < bestDy && distBelow <= thresholdPt) {
        bestDy = distBelow;
        snappedTop = Math.round(targetBelowB * 100) / 100;
        alignYGuide = null;
        gapYGuides = [
          {
            axis: 'y',
            posPt: (aBottom + b.top) / 2,
            kind: 'gap',
            gapStartPt: aBottom,
            gapEndPt: b.top,
            crossPosPt: crossX,
            gapValuePt: Math.round(gap * 100) / 100,
          },
          {
            axis: 'y',
            posPt: (bBottom + snappedTop) / 2,
            kind: 'gap',
            gapStartPt: bBottom,
            gapEndPt: snappedTop,
            crossPosPt: crossX,
            gapValuePt: Math.round(gap * 100) / 100,
          },
        ];
      }

      // Case Y2: Moving --gap-- A --gap-- B
      const targetAboveA = a.top - gap - height;
      const distAbove = Math.abs(candidateTop - targetAboveA);
      if (distAbove < bestDy && distAbove <= thresholdPt) {
        bestDy = distAbove;
        snappedTop = Math.round(targetAboveA * 100) / 100;
        alignYGuide = null;
        gapYGuides = [
          {
            axis: 'y',
            posPt: (snappedTop + height + a.top) / 2,
            kind: 'gap',
            gapStartPt: snappedTop + height,
            gapEndPt: a.top,
            crossPosPt: crossX,
            gapValuePt: Math.round(gap * 100) / 100,
          },
          {
            axis: 'y',
            posPt: (aBottom + b.top) / 2,
            kind: 'gap',
            gapStartPt: aBottom,
            gapEndPt: b.top,
            crossPosPt: crossX,
            gapValuePt: Math.round(gap * 100) / 100,
          },
        ];
      }

      // Case Y3: A --gapMid-- Moving --gapMid-- B
      if (gap > height) {
        const targetMid = (aBottom + b.top - height) / 2;
        const distMid = Math.abs(candidateTop - targetMid);
        if (distMid < bestDy && distMid <= thresholdPt) {
          bestDy = distMid;
          snappedTop = Math.round(targetMid * 100) / 100;
          const midGap = (gap - height) / 2;
          alignYGuide = null;
          gapYGuides = [
            {
              axis: 'y',
              posPt: (aBottom + snappedTop) / 2,
              kind: 'gap',
              gapStartPt: aBottom,
              gapEndPt: snappedTop,
              crossPosPt: crossX,
              gapValuePt: Math.round(midGap * 100) / 100,
            },
            {
              axis: 'y',
              posPt: (snappedTop + height + b.top) / 2,
              kind: 'gap',
              gapStartPt: snappedTop + height,
              gapEndPt: b.top,
              crossPosPt: crossX,
              gapValuePt: Math.round(midGap * 100) / 100,
            },
          ];
        }
      }
    }
  }
  if (alignYGuide) guides.push(alignYGuide);
  if (gapYGuides) guides.push(...gapYGuides);

  return { left: snappedLeft, top: snappedTop, guides };
}

/**
 * Computes cascade paste offset `(14 * pasteStep, 14 * pasteStep)` in points so repeated
 * `Ctrl+V` pastes stagger cleanly without stacking on top of each other.
 */
export function computePasteCascadeOffset(
  pasteStep: number,
  baseStepPt = 14
): { dx: number; dy: number } {
  const step = Math.max(1, Math.floor(pasteStep || 1));
  const delta = Math.round(step * baseStepPt * 100) / 100;
  return { dx: delta, dy: delta };
}

export type SignatureQuadraticSegment =
  | { type: 'M'; x: number; y: number }
  | { type: 'L'; x: number; y: number }
  | { type: 'Q'; cx: number; cy: number; x: number; y: number };

/**
 * Converts a raw pointer stroke into midpoint-interpolated quadratic Bezier segments
 * for silky-smooth handwritten signature rendering on HTML5 `<canvas>`.
 */
export function smoothSignatureStrokeQuadratic(
  points: ReadonlyArray<{ x: number; y: number }>
): SignatureQuadraticSegment[] {
  if (!points || points.length === 0) return [];
  if (points.length === 1) {
    return [
      { type: 'M', x: points[0].x, y: points[0].y },
      { type: 'L', x: points[0].x + 0.1, y: points[0].y + 0.1 },
    ];
  }
  if (points.length === 2) {
    return [
      { type: 'M', x: points[0].x, y: points[0].y },
      { type: 'L', x: points[1].x, y: points[1].y },
    ];
  }
  const cmds: SignatureQuadraticSegment[] = [{ type: 'M', x: points[0].x, y: points[0].y }];
  for (let i = 1; i < points.length - 1; i++) {
    const midX = (points[i].x + points[i + 1].x) / 2;
    const midY = (points[i].y + points[i + 1].y) / 2;
    cmds.push({
      type: 'Q',
      cx: points[i].x,
      cy: points[i].y,
      x: midX,
      y: midY,
    });
  }
  const penult = points[points.length - 2];
  const last = points[points.length - 1];
  cmds.push({
    type: 'Q',
    cx: penult.x,
    cy: penult.y,
    x: last.x,
    y: last.y,
  });
  return cmds;
}
