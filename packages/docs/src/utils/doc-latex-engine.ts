import type { IDocLatexRenderOptions, IDocLatexRenderResult } from '../types/doc-sdt';
import { encodeUtf8Base64DataUri } from './doc-medical-and-blocks';

function escapeSvg(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function fmt(n: number): string {
  return (Math.round(n * 100) / 100).toFixed(2).replace(/\.?0+$/, '');
}

const LATEX_GREEK_AND_SYMBOLS: Readonly<Record<string, string>> = {
  // Lowercase Greek
  alpha: 'α',
  beta: 'β',
  gamma: 'γ',
  delta: 'δ',
  epsilon: 'ε',
  varepsilon: 'ε',
  zeta: 'ζ',
  eta: 'η',
  theta: 'θ',
  vartheta: 'ϑ',
  iota: 'ι',
  kappa: 'κ',
  lambda: 'λ',
  mu: 'μ',
  nu: 'ν',
  xi: 'ξ',
  pi: 'π',
  rho: 'ρ',
  sigma: 'σ',
  tau: 'τ',
  upsilon: 'υ',
  phi: 'φ',
  varphi: 'ϕ',
  chi: 'χ',
  psi: 'ψ',
  omega: 'ω',
  // Uppercase Greek
  Gamma: 'Γ',
  Delta: 'Δ',
  Theta: 'Θ',
  Lambda: 'Λ',
  Xi: 'Ξ',
  Pi: 'Π',
  Sigma: 'Σ',
  Upsilon: 'Υ',
  Phi: 'Φ',
  Psi: 'Ψ',
  Omega: 'Ω',
  // Binary operators & relations
  pm: '±',
  mp: '∓',
  times: '×',
  div: '÷',
  cdot: '·',
  ast: '∗',
  star: '⋆',
  leq: '≤',
  le: '≤',
  geq: '≥',
  ge: '≥',
  neq: '≠',
  ne: '≠',
  approx: '≈',
  equiv: '≡',
  sim: '∼',
  propto: '∝',
  infty: '∞',
  rightarrow: '→',
  to: '→',
  leftarrow: '←',
  leftrightarrow: '\u2194',
  Rightarrow: '⇒',
  Leftarrow: '⇐',
  Leftrightarrow: '⇔',
  mapsto: '↦',
  partial: '∂',
  nabla: '∇',
  in: '∈',
  notin: '∉',
  ni: '∋',
  subset: '⊂',
  supset: '⊃',
  subseteq: '⊆',
  supseteq: '⊇',
  cup: '∪',
  cap: '∩',
  emptyset: '∅',
  forall: '∀',
  exists: '∃',
  neg: '¬',
  land: '∧',
  lor: '∨',
  perp: '⊥',
  parallel: '∥',
  angle: '∠',
  degree: '°',
  prime: '′',
  dots: '⋯',
  cdots: '⋯',
  ldots: '…',
  vdots: '⋮',
  ddots: '⋱',
};

const LATEX_BIG_OPS: Readonly<Record<string, string>> = {
  sum: '∑',
  prod: '∏',
  coprod: '∐',
  int: '∫',
  iint: '∬',
  oint: '∮',
  lim: 'lim',
  limsup: 'lim sup',
  liminf: 'lim inf',
  bigcup: '⋃',
  bigcap: '⋂',
};

const LATEX_NAMED_FUNCTIONS = new Set([
  'sin',
  'cos',
  'tan',
  'cot',
  'sec',
  'csc',
  'arcsin',
  'arccos',
  'arctan',
  'sinh',
  'cosh',
  'tanh',
  'log',
  'ln',
  'lg',
  'exp',
  'max',
  'min',
  'sup',
  'inf',
  'det',
  'dim',
  'ker',
  'deg',
  'gcd',
  'mod',
]);

export type LatexAstNode =
  | { type: 'row'; items: LatexAstNode[] }
  | { type: 'atom'; value: string; italic?: boolean; bold?: boolean; isOperator?: boolean }
  | { type: 'space'; em: number }
  | { type: 'frac'; num: LatexAstNode; den: LatexAstNode }
  | { type: 'sqrt'; index?: LatexAstNode; radicand: LatexAstNode }
  | { type: 'bigop'; op: string; symbol: string; isTextOp: boolean }
  | { type: 'subsup'; base: LatexAstNode; sup?: LatexAstNode; sub?: LatexAstNode }
  | { type: 'delim'; left: string; right: string; body: LatexAstNode }
  | {
      type: 'matrix';
      env: 'matrix' | 'pmatrix' | 'bmatrix' | 'Bmatrix' | 'vmatrix' | 'Vmatrix';
      rows: LatexAstNode[][];
    };

class LatexMathParser {
  private pos = 0;

  constructor(private readonly src: string) {}

  parseRoot(): LatexAstNode {
    return this.parseSequence(() => this.pos >= this.src.length);
  }

  private skipSpaces(): void {
    while (this.pos < this.src.length && /\s/.test(this.src[this.pos])) {
      this.pos++;
    }
  }

  private peek(): string {
    return this.src[this.pos] ?? '';
  }

  private parseSequence(shouldStop: () => boolean): LatexAstNode {
    const items: LatexAstNode[] = [];
    while (this.pos < this.src.length && !shouldStop()) {
      this.skipSpaces();
      if (this.pos >= this.src.length || shouldStop()) break;
      const node = this.parseScriptedAtom();
      if (node) items.push(node);
    }
    if (items.length === 1) return items[0];
    return { type: 'row', items };
  }

  private parseScriptedAtom(): LatexAstNode | null {
    const base = this.parsePrimaryAtom();
    if (!base) return null;

    let sup: LatexAstNode | undefined;
    let sub: LatexAstNode | undefined;

    while (this.pos < this.src.length) {
      this.skipSpaces();
      const ch = this.peek();
      if (ch === '^' && !sup) {
        this.pos++;
        sup = this.parseRequiredGroupOrAtom();
      } else if (ch === '_' && !sub) {
        this.pos++;
        sub = this.parseRequiredGroupOrAtom();
      } else if (ch === "'") {
        let primes = '';
        while (this.peek() === "'") {
          primes += '′';
          this.pos++;
        }
        const primeNode: LatexAstNode = { type: 'atom', value: primes };
        sup = sup ? { type: 'row', items: [sup, primeNode] } : primeNode;
      } else {
        break;
      }
    }

    if (sup || sub) {
      return { type: 'subsup', base, sup, sub };
    }
    return base;
  }

  private parseRequiredGroupOrAtom(): LatexAstNode {
    this.skipSpaces();
    if (this.peek() === '{') {
      this.pos++;
      const inner = this.parseSequence(() => this.peek() === '}');
      if (this.peek() === '}') this.pos++;
      return inner;
    }
    const single = this.parsePrimaryAtom();
    return single ?? { type: 'atom', value: '' };
  }

  private parseOptionalBracketGroup(): LatexAstNode | undefined {
    this.skipSpaces();
    if (this.peek() !== '[') return undefined;
    this.pos++;
    const inner = this.parseSequence(() => this.peek() === ']');
    if (this.peek() === ']') this.pos++;
    return inner;
  }

  private readRawBraceText(): string {
    this.skipSpaces();
    if (this.peek() !== '{') {
      const ch = this.peek();
      if (ch) this.pos++;
      return ch;
    }
    this.pos++;
    let depth = 1;
    let out = '';
    while (this.pos < this.src.length && depth > 0) {
      const c = this.src[this.pos++];
      if (c === '{') {
        depth++;
        if (depth > 1) out += c;
      } else if (c === '}') {
        depth--;
        if (depth > 0) out += c;
      } else {
        out += c;
      }
    }
    return out;
  }

  private parseDelimiterToken(): string {
    this.skipSpaces();
    if (this.pos >= this.src.length) return '';
    if (this.src.startsWith('\\{', this.pos)) {
      this.pos += 2;
      return '{';
    }
    if (this.src.startsWith('\\}', this.pos)) {
      this.pos += 2;
      return '}';
    }
    if (this.src.startsWith('\\|', this.pos)) {
      this.pos += 2;
      return '‖';
    }
    if (this.src.startsWith('\\langle', this.pos)) {
      this.pos += 7;
      return '⟨';
    }
    if (this.src.startsWith('\\rangle', this.pos)) {
      this.pos += 7;
      return '⟩';
    }
    const ch = this.src[this.pos++];
    return ch === '.' ? '' : ch;
  }

  private parseMatrixEnvironment(envRaw: string): LatexAstNode {
    const validEnvs = ['matrix', 'pmatrix', 'bmatrix', 'Bmatrix', 'vmatrix', 'Vmatrix'] as const;
    const env = (validEnvs.includes(envRaw as any) ? envRaw : 'matrix') as (typeof validEnvs)[number];
    const endMarker = `\\end{${envRaw}}`;

    const rows: LatexAstNode[][] = [];
    let currentRow: LatexAstNode[] = [];

    while (this.pos < this.src.length && !this.src.startsWith(endMarker, this.pos)) {
      const cellNode = this.parseSequence(
        () =>
          this.src.startsWith(endMarker, this.pos) ||
          this.src.startsWith('\\\\', this.pos) ||
          this.peek() === '&'
      );
      currentRow.push(cellNode);

      if (this.src.startsWith(endMarker, this.pos)) {
        break;
      }
      if (this.peek() === '&') {
        this.pos++;
      } else if (this.src.startsWith('\\\\', this.pos)) {
        this.pos += 2;
        rows.push(currentRow);
        currentRow = [];
      } else {
        break;
      }
    }

    if (currentRow.length > 0 || rows.length === 0) {
      // Avoid pushing a trailing empty row if matrix ended right after `\\`
      const isTrailingBlank =
        rows.length > 0 &&
        currentRow.length === 1 &&
        currentRow[0].type === 'row' &&
        currentRow[0].items.length === 0;
      if (!isTrailingBlank) {
        rows.push(currentRow);
      }
    }

    if (this.src.startsWith(endMarker, this.pos)) {
      this.pos += endMarker.length;
    }

    return {
      type: 'matrix',
      env,
      rows,
    };
  }

  private parsePrimaryAtom(): LatexAstNode | null {
    this.skipSpaces();
    if (this.pos >= this.src.length) return null;

    const ch = this.src[this.pos];
    if (ch === '}' || ch === ']' || ch === '&') {
      return null;
    }

    if (ch === '{') {
      this.pos++;
      const inner = this.parseSequence(() => this.peek() === '}');
      if (this.peek() === '}') this.pos++;
      return inner;
    }

    if (ch === '\\') {
      this.pos++;
      if (this.pos >= this.src.length) return null;
      const next = this.src[this.pos];

      // Escaped single-char commands (`\{`, `\}`, `\,`, `\;`, `\!`, `\\`, `\%`, `\_`, `\$`)
      if (!/[A-Za-z]/.test(next)) {
        this.pos++;
        if (next === ',' || next === ':') return { type: 'space', em: 0.2 };
        if (next === ';') return { type: 'space', em: 0.3 };
        if (next === '!') return { type: 'space', em: 0 };
        if (next === ' ') return { type: 'space', em: 0.35 };
        return { type: 'atom', value: next };
      }

      const start = this.pos;
      while (this.pos < this.src.length && /[A-Za-z]/.test(this.src[this.pos])) {
        this.pos++;
      }
      const cmd = this.src.slice(start, this.pos);

      if (cmd === 'frac' || cmd === 'dfrac' || cmd === 'tfrac' || cmd === 'cfrac') {
        const num = this.parseRequiredGroupOrAtom();
        const den = this.parseRequiredGroupOrAtom();
        return { type: 'frac', num, den };
      }

      if (cmd === 'sqrt') {
        const index = this.parseOptionalBracketGroup();
        const radicand = this.parseRequiredGroupOrAtom();
        return { type: 'sqrt', index, radicand };
      }

      if (cmd === 'left') {
        const leftDelim = this.parseDelimiterToken();
        const body = this.parseSequence(() => this.src.startsWith('\\right', this.pos));
        let rightDelim = '';
        if (this.src.startsWith('\\right', this.pos)) {
          this.pos += 6;
          rightDelim = this.parseDelimiterToken();
        }
        return { type: 'delim', left: leftDelim, right: rightDelim, body };
      }

      if (cmd === 'begin') {
        const envName = this.readRawBraceText().trim();
        return this.parseMatrixEnvironment(envName);
      }

      if (cmd === 'text' || cmd === 'mathrm' || cmd === 'textrm' || cmd === 'operatorname') {
        const raw = this.readRawBraceText();
        return { type: 'atom', value: raw, italic: false };
      }

      if (cmd === 'mathbf' || cmd === 'textbf' || cmd === 'bm') {
        const raw = this.readRawBraceText();
        return { type: 'atom', value: raw, bold: true, italic: false };
      }

      if (cmd === 'quad') return { type: 'space', em: 0.8 };
      if (cmd === 'qquad') return { type: 'space', em: 1.5 };

      if (Object.prototype.hasOwnProperty.call(LATEX_BIG_OPS, cmd)) {
        return {
          type: 'bigop',
          op: cmd,
          symbol: LATEX_BIG_OPS[cmd],
          isTextOp: cmd.startsWith('lim'),
        };
      }

      if (LATEX_NAMED_FUNCTIONS.has(cmd)) {
        return { type: 'atom', value: cmd, italic: false, isOperator: true };
      }

      if (Object.prototype.hasOwnProperty.call(LATEX_GREEK_AND_SYMBOLS, cmd)) {
        const sym = LATEX_GREEK_AND_SYMBOLS[cmd];
        const isLowerGreek = /^[a-z]/.test(cmd) && sym >= 'α' && sym <= 'ω';
        return {
          type: 'atom',
          value: sym,
          italic: isLowerGreek,
          isOperator: !isLowerGreek && !/^[A-Z]/.test(cmd),
        };
      }

      // Unknown command fallback: render command name cleanly
      return { type: 'atom', value: cmd, italic: false };
    }

    // Consume contiguous digits/decimal
    if (/[0-9]/.test(ch)) {
      const start = this.pos;
      while (this.pos < this.src.length && /[0-9.]/.test(this.src[this.pos])) {
        this.pos++;
      }
      return { type: 'atom', value: this.src.slice(start, this.pos), italic: false };
    }

    // Single Latin letter -> italic math variable
    if (/[A-Za-z]/.test(ch)) {
      this.pos++;
      return { type: 'atom', value: ch, italic: true };
    }

    // Binary/relational ASCII operators
    this.pos++;
    const mapped = ch === '-' ? '−' : ch;
    const isOp = '+-=<>*/'.includes(ch) || mapped === '−';
    return { type: 'atom', value: mapped, italic: false, isOperator: isOp };
  }
}

export function parseLatexMathAst(rawLatex: string): { ast: LatexAstNode; inferredDisplayMode: boolean } {
  let s = (rawLatex ?? '').trim();
  let inferredDisplayMode = false;
  if (s.startsWith('$$') && s.endsWith('$$') && s.length >= 4) {
    s = s.slice(2, -2).trim();
    inferredDisplayMode = true;
  } else if (s.startsWith('\\[') && s.endsWith('\\]') && s.length >= 4) {
    s = s.slice(2, -2).trim();
    inferredDisplayMode = true;
  } else if (s.startsWith('\\(') && s.endsWith('\\)') && s.length >= 4) {
    s = s.slice(2, -2).trim();
  } else if (s.startsWith('$') && s.endsWith('$') && s.length >= 2) {
    s = s.slice(1, -1).trim();
  }
  const parser = new LatexMathParser(s);
  return { ast: parser.parseRoot(), inferredDisplayMode };
}

interface ILatexBox {
  width: number;
  ascent: number;
  descent: number;
  render: (x: number, baselineY: number) => string;
}

function measureGlyphRunWidth(text: string, fontSize: number): number {
  let w = 0;
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code >= 0x20 && code <= 0x7e) {
      if ('il1.,:;!|\'()[]{}'.includes(text[i])) w += fontSize * 0.36;
      else if ('mwMW'.includes(text[i])) w += fontSize * 0.78;
      else w += fontSize * 0.58;
    } else if (code >= 0x0370 && code <= 0x03ff) {
      // Greek
      w += fontSize * 0.64;
    } else if (code >= 0x2190 && code <= 0x22ff) {
      // Math symbols & operators
      w += fontSize * 0.76;
    } else {
      w += fontSize * 0.98;
    }
  }
  return w;
}

function renderScalableDelimiterSvg(
  delim: string,
  x: number,
  topY: number,
  bottomY: number,
  strokeColor: string
): { width: number; svg: string } {
  if (!delim) return { width: 0, svg: '' };
  const h = Math.max(12, bottomY - topY);
  const w = Math.max(5, Math.min(10, h * 0.22));
  const stroke = escapeSvg(strokeColor);

  if (delim === '(') {
    const d = `M ${fmt(x + w - 1)} ${fmt(topY)} Q ${fmt(x + 0.8)} ${fmt((topY + bottomY) / 2)} ${fmt(x + w - 1)} ${fmt(bottomY)}`;
    return {
      width: w + 1,
      svg: `<path d="${d}" fill="none" stroke="${stroke}" stroke-width="1.25" stroke-linecap="round"/>`,
    };
  }
  if (delim === ')') {
    const d = `M ${fmt(x + 1)} ${fmt(topY)} Q ${fmt(x + w - 0.8)} ${fmt((topY + bottomY) / 2)} ${fmt(x + 1)} ${fmt(bottomY)}`;
    return {
      width: w + 1,
      svg: `<path d="${d}" fill="none" stroke="${stroke}" stroke-width="1.25" stroke-linecap="round"/>`,
    };
  }
  if (delim === '[') {
    const d = `M ${fmt(x + w - 1)} ${fmt(topY)} L ${fmt(x + 1.5)} ${fmt(topY)} L ${fmt(x + 1.5)} ${fmt(bottomY)} L ${fmt(x + w - 1)} ${fmt(bottomY)}`;
    return {
      width: w + 1,
      svg: `<path d="${d}" fill="none" stroke="${stroke}" stroke-width="1.25"/>`,
    };
  }
  if (delim === ']') {
    const d = `M ${fmt(x + 1)} ${fmt(topY)} L ${fmt(x + w - 1.5)} ${fmt(topY)} L ${fmt(x + w - 1.5)} ${fmt(bottomY)} L ${fmt(x + 1)} ${fmt(bottomY)}`;
    return {
      width: w + 1,
      svg: `<path d="${d}" fill="none" stroke="${stroke}" stroke-width="1.25"/>`,
    };
  }
  if (delim === '|') {
    const mx = x + 2.5;
    return {
      width: 5,
      svg: `<line x1="${fmt(mx)}" y1="${fmt(topY)}" x2="${fmt(mx)}" y2="${fmt(bottomY)}" stroke="${stroke}" stroke-width="1.2"/>`,
    };
  }
  if (delim === '‖') {
    return {
      width: 7,
      svg: `<line x1="${fmt(x + 2)}" y1="${fmt(topY)}" x2="${fmt(x + 2)}" y2="${fmt(bottomY)}" stroke="${stroke}" stroke-width="1.15"/><line x1="${fmt(x + 5)}" y1="${fmt(topY)}" x2="${fmt(x + 5)}" y2="${fmt(bottomY)}" stroke="${stroke}" stroke-width="1.15"/>`,
    };
  }
  if (delim === '{') {
    const midY = (topY + bottomY) / 2;
    const d = `M ${fmt(x + w - 1)} ${fmt(topY)} Q ${fmt(x + 2.5)} ${fmt(topY)} ${fmt(x + 2.5)} ${fmt(topY + h * 0.25)} L ${fmt(x + 2.5)} ${fmt(midY - 2)} L ${fmt(x + 0.8)} ${fmt(midY)} L ${fmt(x + 2.5)} ${fmt(midY + 2)} L ${fmt(x + 2.5)} ${fmt(bottomY - h * 0.25)} Q ${fmt(x + 2.5)} ${fmt(bottomY)} ${fmt(x + w - 1)} ${fmt(bottomY)}`;
    return {
      width: w + 1,
      svg: `<path d="${d}" fill="none" stroke="${stroke}" stroke-width="1.2" stroke-linejoin="round"/>`,
    };
  }
  if (delim === '}') {
    const midY = (topY + bottomY) / 2;
    const d = `M ${fmt(x + 1)} ${fmt(topY)} Q ${fmt(x + w - 2.5)} ${fmt(topY)} ${fmt(x + w - 2.5)} ${fmt(topY + h * 0.25)} L ${fmt(x + w - 2.5)} ${fmt(midY - 2)} L ${fmt(x + w - 0.8)} ${fmt(midY)} L ${fmt(x + w - 2.5)} ${fmt(midY + 2)} L ${fmt(x + w - 2.5)} ${fmt(bottomY - h * 0.25)} Q ${fmt(x + w - 2.5)} ${fmt(bottomY)} ${fmt(x + 1)} ${fmt(bottomY)}`;
    return {
      width: w + 1,
      svg: `<path d="${d}" fill="none" stroke="${stroke}" stroke-width="1.2" stroke-linejoin="round"/>`,
    };
  }

  return {
    width: w + 2,
    svg: `<text x="${fmt(x + 1)}" y="${fmt((topY + bottomY) / 2 + 4)}" font-size="${fmt(Math.min(22, h * 0.8))}" fill="${stroke}" font-family="'Times New Roman',Georgia,serif">${escapeSvg(delim)}</text>`,
  };
}

function layoutAstNode(node: LatexAstNode, fontSize: number, color: string, displayMode: boolean): ILatexBox {
  const safeColor = escapeSvg(color);
  const mathFont = `'Times New Roman','Cambria Math','STIX Two Math',Georgia,serif`;
  const axisShift = fontSize * 0.31;

  if (node.type === 'space') {
    return {
      width: Math.max(0, node.em * fontSize),
      ascent: fontSize * 0.5,
      descent: 0,
      render: () => '',
    };
  }

  if (node.type === 'atom') {
    if (!node.value) {
      return { width: 0, ascent: fontSize * 0.72, descent: fontSize * 0.2, render: () => '' };
    }
    const padX = node.isOperator ? fontSize * 0.16 : 0;
    const glyphW = measureGlyphRunWidth(node.value, fontSize);
    const totalW = glyphW + padX * 2;
    const styleAttrs = [
      `font-family="${mathFont}"`,
      `font-size="${fmt(fontSize)}"`,
      `fill="${safeColor}"`,
      node.italic ? 'font-style="italic"' : '',
      node.bold ? 'font-weight="700"' : '',
    ]
      .filter(Boolean)
      .join(' ');
    return {
      width: totalW,
      ascent: fontSize * 0.78,
      descent: fontSize * 0.24,
      render: (x, baselineY) =>
        `<text x="${fmt(x + padX)}" y="${fmt(baselineY)}" ${styleAttrs}>${escapeSvg(node.value)}</text>`,
    };
  }

  if (node.type === 'row') {
    if (node.items.length === 0) {
      return { width: 0, ascent: fontSize * 0.72, descent: fontSize * 0.2, render: () => '' };
    }
    const boxes = node.items.map((child) => layoutAstNode(child, fontSize, color, displayMode));
    const totalW = boxes.reduce((acc, b) => acc + b.width, 0);
    const ascent = Math.max(...boxes.map((b) => b.ascent));
    const descent = Math.max(...boxes.map((b) => b.descent));
    return {
      width: totalW,
      ascent,
      descent,
      render: (x, baselineY) => {
        let curX = x;
        const parts: string[] = [];
        for (const b of boxes) {
          const markup = b.render(curX, baselineY);
          if (markup) parts.push(markup);
          curX += b.width;
        }
        return parts.join('');
      },
    };
  }

  if (node.type === 'frac') {
    const childFs = Math.max(8.5, fontSize * (displayMode ? 0.86 : 0.76));
    const numBox = layoutAstNode(node.num, childFs, color, false);
    const denBox = layoutAstNode(node.den, childFs, color, false);
    const barPad = 4;
    const totalW = Math.max(numBox.width, denBox.width) + barPad * 2 + 2;
    const gapTop = 3;
    const gapBottom = 3.5;

    // Bar sits at `baselineY - axisShift`
    const ascent = axisShift + gapTop + numBox.descent + numBox.ascent;
    const descent = Math.max(fontSize * 0.24, gapBottom + denBox.ascent + denBox.descent - axisShift);

    return {
      width: totalW,
      ascent,
      descent,
      render: (x, baselineY) => {
        const barY = baselineY - axisShift;
        const numX = x + (totalW - numBox.width) / 2;
        const numBaseline = barY - gapTop - numBox.descent;
        const denX = x + (totalW - denBox.width) / 2;
        const denBaseline = barY + gapBottom + denBox.ascent;
        return [
          numBox.render(numX, numBaseline),
          `<line x1="${fmt(x + 1)}" y1="${fmt(barY)}" x2="${fmt(x + totalW - 1)}" y2="${fmt(barY)}" stroke="${safeColor}" stroke-width="1.15"/>`,
          denBox.render(denX, denBaseline),
        ].join('');
      },
    };
  }

  if (node.type === 'sqrt') {
    const innerBox = layoutAstNode(node.radicand, fontSize, color, false);
    const idxBox = node.index
      ? layoutAstNode(node.index, Math.max(7.5, fontSize * 0.58), color, false)
      : null;

    const topPad = 3;
    const hookBaseW = Math.max(9, fontSize * 0.65);
    const idxExtraLeft = idxBox ? Math.max(0, idxBox.width - hookBaseW * 0.55 + 2) : 0;
    const radLeftW = idxExtraLeft + hookBaseW;
    const overlineW = innerBox.width + 4;
    const totalW = radLeftW + overlineW + 1;

    const vinculumOffsetAboveBaseline = innerBox.ascent + topPad;
    const idxAscent = idxBox ? vinculumOffsetAboveBaseline * 0.45 + idxBox.ascent : 0;
    const ascent = Math.max(vinculumOffsetAboveBaseline + 1.5, idxAscent);
    const descent = innerBox.descent + 2;

    return {
      width: totalW,
      ascent,
      descent,
      render: (x, baselineY) => {
        const topY = baselineY - vinculumOffsetAboveBaseline;
        const bottomY = baselineY + innerBox.descent + 1;
        const midHookY = topY + (bottomY - topY) * 0.58;
        const hookStartX = x + idxExtraLeft;
        const apexX = hookStartX + hookBaseW * 0.42;
        const barStartX = x + radLeftW;
        const barEndX = barStartX + overlineW;

        const pathD = `M ${fmt(hookStartX + 0.5)} ${fmt(midHookY)} L ${fmt(hookStartX + 2.4)} ${fmt(midHookY - 1.5)} L ${fmt(apexX)} ${fmt(bottomY)} L ${fmt(barStartX)} ${fmt(topY)} L ${fmt(barEndX)} ${fmt(topY)}`;
        const parts = [
          `<path d="${pathD}" fill="none" stroke="${safeColor}" stroke-width="1.2" stroke-linejoin="round" stroke-linecap="round"/>`,
          innerBox.render(barStartX + 2, baselineY),
        ];
        if (idxBox) {
          parts.unshift(idxBox.render(x + 1, midHookY - 3));
        }
        return parts.join('');
      },
    };
  }

  if (node.type === 'bigop') {
    const opFs = node.isTextOp ? fontSize : fontSize * (displayMode ? 1.48 : 1.22);
    const w = measureGlyphRunWidth(node.symbol, opFs) + 4;
    return {
      width: w,
      ascent: opFs * 0.78,
      descent: opFs * (node.isTextOp ? 0.24 : 0.34),
      render: (x, baselineY) =>
        `<text x="${fmt(x + w / 2)}" y="${fmt(baselineY + (node.isTextOp ? 0 : opFs * 0.08))}" text-anchor="middle" font-family="${mathFont}" font-size="${fmt(opFs)}" fill="${safeColor}">${escapeSvg(node.symbol)}</text>`,
    };
  }

  if (node.type === 'subsup') {
    const scriptFs = Math.max(8, fontSize * 0.68);
    const supBox = node.sup ? layoutAstNode(node.sup, scriptFs, color, false) : null;
    const subBox = node.sub ? layoutAstNode(node.sub, scriptFs, color, false) : null;

    // Limits stacking above/below for `\sum`, `\prod`, `\lim`, and display-mode `\int`
    const stackLimits =
      node.base.type === 'bigop' &&
      (node.base.isTextOp || displayMode || node.base.op === 'sum' || node.base.op === 'prod');

    const baseBox = layoutAstNode(node.base, fontSize, color, displayMode);

    if (stackLimits) {
      const totalW = Math.max(baseBox.width, supBox?.width ?? 0, subBox?.width ?? 0) + 4;
      const ascent =
        baseBox.ascent + (supBox ? supBox.ascent + supBox.descent + 2 : 0);
      const descent =
        baseBox.descent + (subBox ? subBox.ascent + subBox.descent + 2 : 0);

      return {
        width: totalW,
        ascent,
        descent,
        render: (x, baselineY) => {
          const parts: string[] = [
            baseBox.render(x + (totalW - baseBox.width) / 2, baselineY),
          ];
          if (supBox) {
            const supY = baselineY - baseBox.ascent - 2 - supBox.descent;
            parts.push(supBox.render(x + (totalW - supBox.width) / 2, supY));
          }
          if (subBox) {
            const subY = baselineY + baseBox.descent + 2 + subBox.ascent;
            parts.push(subBox.render(x + (totalW - subBox.width) / 2, subY));
          }
          return parts.join('');
        },
      };
    }

    // Standard side superscript / subscript
    const supShift = Math.max(fontSize * 0.42, baseBox.ascent - scriptFs * 0.45);
    const subShift = Math.max(fontSize * 0.24, baseBox.descent + scriptFs * 0.32);
    const scriptsW = Math.max(supBox?.width ?? 0, subBox?.width ?? 0) + 1.5;
    const totalW = baseBox.width + scriptsW;
    const ascent = Math.max(baseBox.ascent, supBox ? supShift + supBox.ascent : 0);
    const descent = Math.max(baseBox.descent, subBox ? subShift + subBox.descent : 0);

    return {
      width: totalW,
      ascent,
      descent,
      render: (x, baselineY) => {
        const parts: string[] = [baseBox.render(x, baselineY)];
        const sx = x + baseBox.width + 0.8;
        if (supBox) {
          parts.push(supBox.render(sx, baselineY - supShift));
        }
        if (subBox) {
          parts.push(subBox.render(sx, baselineY + subShift));
        }
        return parts.join('');
      },
    };
  }

  if (node.type === 'delim') {
    const inner = layoutAstNode(node.body, fontSize, color, displayMode);
    const ascent = Math.max(fontSize * 0.8, inner.ascent + 2);
    const descent = Math.max(fontSize * 0.28, inner.descent + 2);
    const probeH = ascent + descent;
    const leftW = node.left ? Math.max(6, Math.min(11, probeH * 0.22) + 1) : 0;
    const rightW = node.right ? Math.max(6, Math.min(11, probeH * 0.22) + 1) : 0;
    const totalW = leftW + inner.width + rightW + 2;

    return {
      width: totalW,
      ascent,
      descent,
      render: (x, baselineY) => {
        const topY = baselineY - ascent + 1;
        const bottomY = baselineY + descent - 1;
        const leftSvg = renderScalableDelimiterSvg(node.left, x, topY, bottomY, color);
        const innerSvg = inner.render(x + leftW + 1, baselineY);
        const rightSvg = renderScalableDelimiterSvg(
          node.right,
          x + leftW + 1 + inner.width,
          topY,
          bottomY,
          color
        );
        return `${leftSvg.svg}${innerSvg}${rightSvg.svg}`;
      },
    };
  }

  // `node.type === 'matrix'`
  const cellFs = Math.max(9, fontSize * 0.88);
  const rowCount = Math.max(1, node.rows.length);
  const colCount = Math.max(1, ...node.rows.map((r) => r.length));
  const cellBoxes: ILatexBox[][] = node.rows.map((r) =>
    Array.from({ length: colCount }, (_, cIdx) =>
      r[cIdx] ? layoutAstNode(r[cIdx], cellFs, color, false) : layoutAstNode({ type: 'atom', value: '' }, cellFs, color, false)
    )
  );

  const colWidths = Array.from({ length: colCount }, (_, c) =>
    Math.max(10, ...cellBoxes.map((row) => row[c].width))
  );
  const rowAscents = cellBoxes.map((row) => Math.max(cellFs * 0.75, ...row.map((b) => b.ascent)));
  const rowDescents = cellBoxes.map((row) => Math.max(cellFs * 0.25, ...row.map((b) => b.descent)));
  const colGap = 10;
  const rowGap = 5;

  const gridW = colWidths.reduce((a, b) => a + b, 0) + Math.max(0, colCount - 1) * colGap;
  const gridH =
    rowAscents.reduce((a, b) => a + b, 0) +
    rowDescents.reduce((a, b) => a + b, 0) +
    Math.max(0, rowCount - 1) * rowGap;

  const delimPair: [string, string] =
    node.env === 'pmatrix'
      ? ['(', ')']
      : node.env === 'bmatrix'
        ? ['[', ']']
        : node.env === 'Bmatrix'
          ? ['{', '}']
          : node.env === 'vmatrix'
            ? ['|', '|']
            : node.env === 'Vmatrix'
              ? ['‖', '‖']
              : ['', ''];

  const delimW = delimPair[0] ? Math.max(7, Math.min(11, gridH * 0.22) + 2) : 2;
  const totalW = delimW * 2 + gridW + 4;
  const halfH = gridH / 2;
  const ascent = halfH + axisShift + 2;
  const descent = Math.max(fontSize * 0.25, halfH - axisShift + 2);

  return {
    width: totalW,
    ascent,
    descent,
    render: (x, baselineY) => {
      const topY = baselineY - axisShift - halfH;
      const bottomY = topY + gridH;
      const parts: string[] = [];

      if (delimPair[0]) {
        parts.push(renderScalableDelimiterSvg(delimPair[0], x, topY, bottomY, color).svg);
      }

      let curRowTop = topY;
      for (let r = 0; r < rowCount; r++) {
        const rowBaseline = curRowTop + rowAscents[r];
        let curColLeft = x + delimW + 2;
        for (let c = 0; c < colCount; c++) {
          const box = cellBoxes[r][c];
          const cx = curColLeft + (colWidths[c] - box.width) / 2;
          parts.push(box.render(cx, rowBaseline));
          curColLeft += colWidths[c] + colGap;
        }
        curRowTop += rowAscents[r] + rowDescents[r] + rowGap;
      }

      if (delimPair[1]) {
        parts.push(
          renderScalableDelimiterSvg(delimPair[1], x + delimW + gridW + 3, topY, bottomY, color).svg
        );
      }

      return parts.join('');
    },
  };
}

/**
 * Layouts a general-purpose LaTeX mathematical expression into crisp vector `<svg>`, base64 data URI,
 * and intrinsic point dimensions (`widthPt`, `heightPt`).
 */
export function layoutLatexFormulaWidget(
  latex: string,
  options?: IDocLatexRenderOptions
): IDocLatexRenderResult {
  const { ast, inferredDisplayMode } = parseLatexMathAst(latex);
  const displayMode = options?.displayMode ?? inferredDisplayMode;
  const fontSize = options?.fontSize ?? (displayMode ? 16 : 14);
  const color = options?.color || '#1B1C1F';

  const rootBox = layoutAstNode(ast, fontSize, color, displayMode);
  const padX = displayMode ? 12 : 6;
  const padY = displayMode ? 8 : 5;
  const svgW = Math.max(24, Math.ceil(rootBox.width + padX * 2));
  const svgH = Math.max(22, Math.ceil(rootBox.ascent + rootBox.descent + padY * 2));
  const baselineY = padY + rootBox.ascent;

  const innerMarkup = rootBox.render(padX, baselineY);
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${svgW}" height="${svgH}" viewBox="0 0 ${svgW} ${svgH}" data-block-kind="latex-formula" data-display-mode="${displayMode ? 'block' : 'inline'}" data-latex="${escapeSvg(latex)}">
  <rect x="0" y="0" width="${svgW}" height="${svgH}" fill="#FFFFFF" fill-opacity="0.01"/>
  ${innerMarkup}
</svg>`;

  const scalePt = 0.8;
  return {
    svg,
    dataUri: encodeUtf8Base64DataUri('image/svg+xml', svg),
    widthPt: Math.max(20, Math.round(svgW * scalePt)),
    heightPt: Math.max(18, Math.round(svgH * scalePt)),
    plainSummary: `[LaTeX ${latex.trim()}]`,
  };
}

export function renderLatexToSvg(latex: string, options?: IDocLatexRenderOptions): string {
  return layoutLatexFormulaWidget(latex, options).svg;
}

export function renderLatexToSvgDataUri(latex: string, options?: IDocLatexRenderOptions): string {
  return layoutLatexFormulaWidget(latex, options).dataUri;
}
