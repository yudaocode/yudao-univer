export interface IBoardLatexRenderOptions {
  displayMode?: boolean;
  fontSize?: number;
  color?: string;
  backgroundColor?: string;
  padding?: number;
  maxWidth?: number;
  maxHeight?: number;
}

export interface IBoardLatexMeasuredSvg {
  svg: string;
  innerGroup: string;
  width: number;
  height: number;
  ascent: number;
  descent: number;
  plainText: string;
}

export interface IInlineLatexSegment {
  kind: 'text' | 'math';
  value: string;
  displayMode?: boolean;
}

export interface IRenderInlineLatexTextOptions {
  x?: number;
  y?: number;
  fontSize?: number;
  color?: string;
  fontWeight?: string | number;
  anchor?: 'start' | 'middle' | 'end';
  wrapSvg?: boolean;
}

const GREEK_AND_MATH_SYMBOLS: Record<string, string> = {
  // Lowercase Greek
  alpha: '\u03B1',
  beta: '\u03B2',
  gamma: '\u03B3',
  delta: '\u03B4',
  epsilon: '\u03F5',
  varepsilon: '\u03B5',
  zeta: '\u03B6',
  eta: '\u03B7',
  theta: '\u03B8',
  vartheta: '\u03D1',
  iota: '\u03B9',
  kappa: '\u03BA',
  lambda: '\u03BB',
  mu: '\u03BC',
  nu: '\u03BD',
  xi: '\u03BE',
  pi: '\u03C0',
  rho: '\u03C1',
  sigma: '\u03C3',
  varsigma: '\u03C2',
  tau: '\u03C4',
  upsilon: '\u03C5',
  phi: '\u03D5',
  varphi: '\u03C6',
  chi: '\u03C7',
  psi: '\u03C8',
  omega: '\u03C9',

  // Uppercase Greek
  Gamma: '\u0393',
  Delta: '\u0394',
  Theta: '\u0398',
  Lambda: '\u039B',
  Xi: '\u039E',
  Pi: '\u03A0',
  Sigma: '\u03A3',
  Upsilon: '\u03A5',
  Phi: '\u03A6',
  Psi: '\u03A8',
  Omega: '\u03A9',

  // Big operators
  sum: '\u2211',
  prod: '\u220F',
  int: '\u222B',
  oint: '\u222E',

  // Binary & relational operators
  pm: '\u00B1',
  mp: '\u2213',
  times: '\u00D7',
  div: '\u00F7',
  cdot: '\u00B7',
  ast: '\u2217',
  leq: '\u2264',
  le: '\u2264',
  geq: '\u2265',
  ge: '\u2265',
  neq: '\u2260',
  ne: '\u2260',
  approx: '\u2248',
  equiv: '\u2261',
  sim: '\u223C',
  propto: '\u221D',
  infty: '\u221E',
  partial: '\u2202',
  nabla: '\u2207',
  forall: '\u2200',
  exists: '\u2203',
  in: '\u2208',
  notin: '\u2209',
  subset: '\u2282',
  subseteq: '\u2286',
  supset: '\u2283',
  supseteq: '\u2287',
  cup: '\u222A',
  cap: '\u2229',
  emptyset: '\u2205',
  rightarrow: '\u2192',
  to: '\u2192',
  leftarrow: '\u2190',
  leftrightarrow: '\u2194',
  Rightarrow: '\u21D2',
  Leftarrow: '\u21D0',
  Leftrightarrow: '\u21D4',
  mapsto: '\u21A6',
  dots: '\u2026',
  ldots: '\u2026',
  cdots: '\u22EF',
  vdots: '\u22EE',
  ddots: '\u22F1',
  angle: '\u2220',
  perp: '\u22A5',
  parallel: '\u2225',
};

const BIG_OPERATOR_COMMANDS = new Set(['sum', 'prod', 'int', 'oint', 'lim']);

const NAMED_FUNCTIONS = new Set([
  'lim',
  'sin',
  'cos',
  'tan',
  'cot',
  'sec',
  'csc',
  'log',
  'ln',
  'exp',
  'max',
  'min',
  'sup',
  'inf',
  'det',
  'dim',
  'ker',
  'arg',
]);

const SPACED_OPERATORS = new Set([
  '+',
  '-',
  '=',
  '<',
  '>',
  '\u00B1',
  '\u2213',
  '\u00D7',
  '\u00F7',
  '\u2264',
  '\u2265',
  '\u2260',
  '\u2248',
  '\u2261',
  '\u2192',
  '\u2190',
  '\u2194',
  '\u21D2',
  '\u21D0',
  '\u21D4',
  '\u2208',
  '\u2209',
]);

function escSvg(raw: string): string {
  return String(raw ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function num(v: number): string {
  return Number(v.toFixed(2)).toString();
}

type LatexAstNode =
  | { type: 'row'; items: LatexAstNode[] }
  | {
      type: 'symbol';
      value: string;
      italic?: boolean;
      bold?: boolean;
      sans?: boolean;
      isBigOp?: boolean;
      isOperator?: boolean;
    }
  | { type: 'space'; em: number }
  | { type: 'frac'; num: LatexAstNode; den: LatexAstNode }
  | { type: 'sqrt'; radicand: LatexAstNode; index?: LatexAstNode }
  | {
      type: 'scripts';
      base: LatexAstNode;
      sub?: LatexAstNode;
      sup?: LatexAstNode;
      limitsMode?: boolean;
    }
  | {
      type: 'matrix';
      kind: 'bmatrix' | 'pmatrix' | 'vmatrix' | 'matrix';
      rows: LatexAstNode[][];
    };

class LatexParser {
  private _pos = 0;

  constructor(private readonly _src: string) {}

  parseExpression(stopAtRowBreak = false): LatexAstNode {
    const items: LatexAstNode[] = [];
    while (this._pos < this._src.length) {
      this._skipWhitespace();
      if (this._pos >= this._src.length) break;

      const ch = this._src[this._pos];
      if (ch === '}') {
        break;
      }
      if (stopAtRowBreak) {
        if (ch === '&') break;
        if (this._src.startsWith('\\\\', this._pos)) break;
        if (this._src.startsWith('\\end{', this._pos)) break;
      }

      const atom = this._parseAtom();
      if (!atom) continue;
      items.push(this._parseScripts(atom));
    }
    if (items.length === 1) return items[0];
    return { type: 'row', items };
  }

  private _skipWhitespace(): void {
    while (this._pos < this._src.length && /\s/.test(this._src[this._pos])) {
      this._pos += 1;
    }
  }

  private _parseGroup(): LatexAstNode {
    this._skipWhitespace();
    if (this._src[this._pos] === '{') {
      this._pos += 1;
      const node = this.parseExpression(false);
      if (this._src[this._pos] === '}') {
        this._pos += 1;
      }
      return node;
    }
    const single = this._parseAtom();
    return single ?? { type: 'row', items: [] };
  }

  private _parseOptionalBracketGroup(): LatexAstNode | undefined {
    this._skipWhitespace();
    if (this._src[this._pos] !== '[') return undefined;
    this._pos += 1;
    const start = this._pos;
    let depth = 1;
    while (this._pos < this._src.length && depth > 0) {
      if (this._src[this._pos] === '[') depth += 1;
      else if (this._src[this._pos] === ']') depth -= 1;
      if (depth > 0) this._pos += 1;
    }
    const content = this._src.slice(start, this._pos);
    if (this._src[this._pos] === ']') this._pos += 1;
    return new LatexParser(content).parseExpression(false);
  }

  private _readRawGroupText(): string {
    this._skipWhitespace();
    if (this._src[this._pos] !== '{') {
      const ch = this._src[this._pos] ?? '';
      if (ch) this._pos += 1;
      return ch;
    }
    this._pos += 1;
    let depth = 1;
    const start = this._pos;
    while (this._pos < this._src.length && depth > 0) {
      if (this._src[this._pos] === '{' && this._src[this._pos - 1] !== '\\') depth += 1;
      else if (this._src[this._pos] === '}' && this._src[this._pos - 1] !== '\\') depth -= 1;
      if (depth > 0) this._pos += 1;
    }
    const raw = this._src.slice(start, this._pos);
    if (this._src[this._pos] === '}') this._pos += 1;
    return raw;
  }

  private _parseMatrix(kind: 'bmatrix' | 'pmatrix' | 'vmatrix' | 'matrix'): LatexAstNode {
    const rows: LatexAstNode[][] = [];
    let currentRow: LatexAstNode[] = [];

    while (this._pos < this._src.length) {
      this._skipWhitespace();
      const endTag = `\\end{${kind}}`;
      if (this._src.startsWith(endTag, this._pos)) {
        this._pos += endTag.length;
        break;
      }
      if (this._src.startsWith('\\end{', this._pos)) {
        const closeBrace = this._src.indexOf('}', this._pos + 5);
        this._pos = closeBrace >= 0 ? closeBrace + 1 : this._src.length;
        break;
      }

      const cell = this.parseExpression(true);
      currentRow.push(cell);

      this._skipWhitespace();
      if (this._src[this._pos] === '&') {
        this._pos += 1;
      } else if (this._src.startsWith('\\\\', this._pos)) {
        this._pos += 2;
        rows.push(currentRow);
        currentRow = [];
      } else if (
        this._pos >= this._src.length ||
        this._src.startsWith('\\end{', this._pos)
      ) {
        // handled on next loop iteration
      } else {
        break;
      }
    }

    if (currentRow.length > 0) {
      const nonEmpty =
        rows.length === 0 ||
        currentRow.length > 1 ||
        !(currentRow[0].type === 'row' && currentRow[0].items.length === 0);
      if (nonEmpty) {
        rows.push(currentRow);
      }
    }

    return {
      type: 'matrix',
      kind,
      rows: rows.length > 0 ? rows : [[{ type: 'symbol', value: '' }]],
    };
  }

  private _parseAtom(): LatexAstNode | null {
    this._skipWhitespace();
    if (this._pos >= this._src.length) return null;

    const ch = this._src[this._pos];
    if (ch === '{') {
      return this._parseGroup();
    }

    if (ch === '\\') {
      this._pos += 1;
      if (this._pos >= this._src.length) return null;

      const next = this._src[this._pos];
      if (!/[a-zA-Z]/.test(next)) {
        this._pos += 1;
        if (next === ',' || next === ';') return { type: 'space', em: 0.22 };
        if (next === 'quad' || next === ' ') return { type: 'space', em: 0.35 };
        if (next === '{' || next === '}' || next === '|' || next === '%' || next === '$') {
          return { type: 'symbol', value: next };
        }
        return { type: 'symbol', value: next };
      }

      let cmd = '';
      while (this._pos < this._src.length && /[a-zA-Z]/.test(this._src[this._pos])) {
        cmd += this._src[this._pos];
        this._pos += 1;
      }

      if (cmd === 'frac' || cmd === 'dfrac' || cmd === 'tfrac') {
        const numNode = this._parseGroup();
        const denNode = this._parseGroup();
        return { type: 'frac', num: numNode, den: denNode };
      }

      if (cmd === 'sqrt') {
        const idx = this._parseOptionalBracketGroup();
        const rad = this._parseGroup();
        return { type: 'sqrt', radicand: rad, ...(idx ? { index: idx } : {}) };
      }

      if (cmd === 'text' || cmd === 'textrm' || cmd === 'mathrm' || cmd === 'operatorname') {
        const txt = this._readRawGroupText();
        return { type: 'symbol', value: txt, sans: cmd === 'text' };
      }

      if (cmd === 'mathbf' || cmd === 'boldsymbol' || cmd === 'mathbb') {
        const txt = this._readRawGroupText();
        return { type: 'symbol', value: txt, bold: true };
      }

      if (cmd === 'begin') {
        const env = this._readRawGroupText().trim();
        const matrixKind =
          env === 'bmatrix' || env === 'pmatrix' || env === 'vmatrix' || env === 'matrix'
            ? env
            : 'bmatrix';
        return this._parseMatrix(matrixKind);
      }

      if (cmd === 'left' || cmd === 'right') {
        this._skipWhitespace();
        if (this._pos < this._src.length) {
          if (this._src[this._pos] === '\\') {
            this._pos += 1;
            const escaped = this._src[this._pos] ?? '';
            if (escaped) this._pos += 1;
            if (escaped === '.' || !escaped) return { type: 'space', em: 0 };
            return { type: 'symbol', value: escaped };
          }
          const delim = this._src[this._pos];
          this._pos += 1;
          if (delim === '.') return { type: 'space', em: 0 };
          return { type: 'symbol', value: delim };
        }
        return { type: 'space', em: 0 };
      }

      if (cmd === 'quad') return { type: 'space', em: 0.8 };
      if (cmd === 'qquad') return { type: 'space', em: 1.5 };

      if (BIG_OPERATOR_COMMANDS.has(cmd)) {
        const glyph = cmd === 'lim' ? 'lim' : GREEK_AND_MATH_SYMBOLS[cmd] ?? cmd;
        return {
          type: 'symbol',
          value: glyph,
          isBigOp: true,
          bold: cmd !== 'lim',
        };
      }

      if (NAMED_FUNCTIONS.has(cmd)) {
        return { type: 'symbol', value: cmd, italic: false };
      }

      if (cmd in GREEK_AND_MATH_SYMBOLS) {
        const sym = GREEK_AND_MATH_SYMBOLS[cmd];
        const isLowerGreek =
          cmd.length > 0 &&
          cmd[0] === cmd[0].toLowerCase() &&
          sym.charCodeAt(0) >= 0x03b1 &&
          sym.charCodeAt(0) <= 0x03f5;
        return {
          type: 'symbol',
          value: sym,
          italic: isLowerGreek,
          isOperator: SPACED_OPERATORS.has(sym),
        };
      }

      return { type: 'symbol', value: cmd };
    }

    if (ch === '^' || ch === '_') {
      // Orphan script without base: attach empty base
      return { type: 'symbol', value: '' };
    }

    // Consume contiguous digits/decimal or single char
    if (/[0-9]/.test(ch)) {
      let digits = '';
      while (this._pos < this._src.length && /[0-9.]/.test(this._src[this._pos])) {
        digits += this._src[this._pos];
        this._pos += 1;
      }
      return { type: 'symbol', value: digits, italic: false };
    }

    this._pos += 1;
    const isAsciiVar = /[a-zA-Z]/.test(ch);
    return {
      type: 'symbol',
      value: ch,
      italic: isAsciiVar,
      isOperator: SPACED_OPERATORS.has(ch),
    };
  }

  private _parseScripts(base: LatexAstNode): LatexAstNode {
    let sub: LatexAstNode | undefined;
    let sup: LatexAstNode | undefined;

    for (let i = 0; i < 2; i += 1) {
      this._skipWhitespace();
      const marker = this._src[this._pos];
      if (marker === '_' && !sub) {
        this._pos += 1;
        sub = this._parseGroup();
      } else if (marker === '^' && !sup) {
        this._pos += 1;
        sup = this._parseGroup();
      } else {
        break;
      }
    }

    if (!sub && !sup) return base;
    const isBigOp = base.type === 'symbol' && Boolean(base.isBigOp);
    return {
      type: 'scripts',
      base,
      ...(sub ? { sub } : {}),
      ...(sup ? { sup } : {}),
      limitsMode: isBigOp,
    };
  }
}

interface ILatexBox {
  width: number;
  ascent: number;
  descent: number;
  render: (x: number, baselineY: number, color: string) => string;
}

function estimateTextWidth(str: string, fontSize: number): number {
  let total = 0;
  for (let i = 0; i < str.length; i += 1) {
    const code = str.charCodeAt(i);
    if (code > 0x2e80) {
      total += fontSize * 1.02;
    } else if (code >= 0x2200 && code <= 0x22ff) {
      total += fontSize * 0.84;
    } else if (str[i] === ' ') {
      total += fontSize * 0.3;
    } else if (/[A-Z\u0391-\u03A9]/.test(str[i])) {
      total += fontSize * 0.68;
    } else if (/[il1.,:;!|()[\]]/.test(str[i])) {
      total += fontSize * 0.36;
    } else {
      total += fontSize * 0.56;
    }
  }
  return Math.max(str.length > 0 ? fontSize * 0.35 : 0, total);
}

function layoutLatexAst(node: LatexAstNode, fontSize: number, displayMode: boolean): ILatexBox {
  switch (node.type) {
    case 'space':
      return {
        width: Math.max(0, node.em * fontSize),
        ascent: fontSize * 0.4,
        descent: fontSize * 0.1,
        render: () => '',
      };

    case 'symbol': {
      if (!node.value) {
        return { width: 0, ascent: fontSize * 0.5, descent: fontSize * 0.15, render: () => '' };
      }
      const isBig = Boolean(node.isBigOp);
      const effectiveSize = isBig
        ? node.value === 'lim'
          ? fontSize
          : displayMode
            ? fontSize * 1.48
            : fontSize * 1.18
        : fontSize;
      const opPad = node.isOperator ? fontSize * 0.18 : 0;
      const textW = estimateTextWidth(node.value, effectiveSize);
      const width = textW + opPad * 2;
      const ascent = effectiveSize * (isBig && node.value !== 'lim' ? 0.82 : 0.78);
      const descent = effectiveSize * (isBig && node.value !== 'lim' ? 0.3 : 0.24);
      const family = node.sans
        ? "Inter, -apple-system, 'PingFang SC', sans-serif"
        : "'Times New Roman', 'STIX Two Math', Georgia, serif";
      const fontStyle = node.italic ? ' font-style="italic"' : '';
      const fontWeight = node.bold ? ' font-weight="700"' : ' font-weight="500"';
      const yShift = isBig && node.value !== 'lim' ? effectiveSize * 0.08 : 0;

      return {
        width,
        ascent,
        descent,
        render: (x, baselineY, color) =>
          `<text x="${num(x + opPad)}" y="${num(baselineY + yShift)}" fill="${escSvg(color)}" font-family="${family}" font-size="${num(effectiveSize)}"${fontStyle}${fontWeight}>${escSvg(node.value)}</text>`,
      };
    }

    case 'row': {
      if (node.items.length === 0) {
        return { width: 0, ascent: fontSize * 0.6, descent: fontSize * 0.2, render: () => '' };
      }
      const boxes = node.items.map((child) => layoutLatexAst(child, fontSize, displayMode));
      const width = boxes.reduce((acc, b) => acc + b.width, 0);
      const ascent = Math.max(...boxes.map((b) => b.ascent), fontSize * 0.65);
      const descent = Math.max(...boxes.map((b) => b.descent), fontSize * 0.2);
      return {
        width,
        ascent,
        descent,
        render: (x, baselineY, color) => {
          let cursorX = x;
          const parts: string[] = [];
          for (const b of boxes) {
            const out = b.render(cursorX, baselineY, color);
            if (out) parts.push(out);
            cursorX += b.width;
          }
          return parts.join('');
        },
      };
    }

    case 'frac': {
      const childSize = Math.max(9, fontSize * (displayMode ? 0.86 : 0.74));
      const numBox = layoutLatexAst(node.num, childSize, false);
      const denBox = layoutLatexAst(node.den, childSize, false);
      const axisOffset = fontSize * 0.28;
      const gap = Math.max(2.5, fontSize * 0.18);
      const padX = Math.max(4, fontSize * 0.24);
      const barWidth = Math.max(numBox.width, denBox.width) + padX * 2;
      const ascent = axisOffset + gap + numBox.descent + numBox.ascent;
      const descent = Math.max(fontSize * 0.25, -axisOffset + gap + denBox.ascent + denBox.descent);
      const strokeW = Math.max(1.1, fontSize * 0.075);

      return {
        width: barWidth + 4,
        ascent,
        descent,
        render: (x, baselineY, color) => {
          const barX1 = x + 2;
          const barX2 = barX1 + barWidth;
          const barY = baselineY - axisOffset;
          const numX = barX1 + (barWidth - numBox.width) / 2;
          const numBaseline = barY - gap - numBox.descent;
          const denX = barX1 + (barWidth - denBox.width) / 2;
          const denBaseline = barY + gap + denBox.ascent;
          return [
            `<g class="board-latex-frac">`,
            numBox.render(numX, numBaseline, color),
            `<line class="board-latex-frac-bar" x1="${num(barX1)}" y1="${num(barY)}" x2="${num(barX2)}" y2="${num(barY)}" stroke="${escSvg(color)}" stroke-width="${num(strokeW)}" stroke-linecap="round"/>`,
            denBox.render(denX, denBaseline, color),
            `</g>`,
          ].join('');
        },
      };
    }

    case 'sqrt': {
      const radBox = layoutLatexAst(node.radicand, fontSize, displayMode);
      const idxBox = node.index
        ? layoutLatexAst(node.index, Math.max(8, fontSize * 0.56), false)
        : undefined;
      const topGap = Math.max(3, fontSize * 0.18);
      const hookW = Math.max(9, fontSize * 0.58);
      const indexExtraLeft = idxBox ? Math.max(0, idxBox.width - hookW * 0.45) : 0;
      const overbarPadRight = Math.max(3, fontSize * 0.16);
      const strokeW = Math.max(1.15, fontSize * 0.078);

      const radAscent = radBox.ascent + topGap + strokeW;
      const idxAscent = idxBox ? radBox.ascent * 0.45 + idxBox.ascent + idxBox.descent : 0;
      const ascent = Math.max(radAscent, idxAscent);
      const descent = radBox.descent + 2;
      const width = indexExtraLeft + hookW + radBox.width + overbarPadRight + 2;

      return {
        width,
        ascent,
        descent,
        render: (x, baselineY, color) => {
          const hookStartX = x + indexExtraLeft + 1;
          const topY = baselineY - radBox.ascent - topGap;
          const bottomY = baselineY + radBox.descent + 1;
          const midHookY = topY + (bottomY - topY) * 0.58;
          const valleyX = hookStartX + hookW * 0.42;
          const apexX = hookStartX + hookW;
          const barEndX = apexX + radBox.width + overbarPadRight;

          const pathD = [
            `M ${num(hookStartX)} ${num(midHookY)}`,
            `L ${num(hookStartX + hookW * 0.18)} ${num(midHookY - 2)}`,
            `L ${num(valleyX)} ${num(bottomY)}`,
            `L ${num(apexX)} ${num(topY)}`,
            `L ${num(barEndX)} ${num(topY)}`,
          ].join(' ');

          const idxSvg = idxBox
            ? idxBox.render(x + 1, midHookY - 3 - idxBox.descent, color)
            : '';

          return [
            `<g class="board-latex-sqrt">`,
            idxSvg,
            `<path class="board-latex-sqrt-sign" d="${pathD}" fill="none" stroke="${escSvg(color)}" stroke-width="${num(strokeW)}" stroke-linecap="round" stroke-linejoin="round"/>`,
            radBox.render(apexX + 1, baselineY, color),
            `</g>`,
          ].join('');
        },
      };
    }

    case 'scripts': {
      const baseBox = layoutLatexAst(node.base, fontSize, displayMode);
      const scriptSize = Math.max(8.5, fontSize * 0.68);
      const subBox = node.sub ? layoutLatexAst(node.sub, scriptSize, false) : undefined;
      const supBox = node.sup ? layoutLatexAst(node.sup, scriptSize, false) : undefined;

      if (node.limitsMode && displayMode) {
        const width =
          Math.max(baseBox.width, subBox?.width ?? 0, supBox?.width ?? 0) + fontSize * 0.2;
        const supGap = 2.5;
        const subGap = 3;
        const ascent =
          baseBox.ascent + (supBox ? supGap + supBox.ascent + supBox.descent : 0);
        const descent =
          baseBox.descent + (subBox ? subGap + subBox.ascent + subBox.descent : 0);

        return {
          width,
          ascent,
          descent,
          render: (x, baselineY, color) => {
            const parts: string[] = ['<g class="board-latex-limits">'];
            parts.push(baseBox.render(x + (width - baseBox.width) / 2, baselineY, color));
            if (supBox) {
              const supBase = baselineY - baseBox.ascent - supGap - supBox.descent;
              parts.push(supBox.render(x + (width - supBox.width) / 2, supBase, color));
            }
            if (subBox) {
              const subBase = baselineY + baseBox.descent + subGap + subBox.ascent;
              parts.push(subBox.render(x + (width - subBox.width) / 2, subBase, color));
            }
            parts.push('</g>');
            return parts.join('');
          },
        };
      }

      const supShift = Math.max(fontSize * 0.38, baseBox.ascent * 0.56);
      const subShift = Math.max(fontSize * 0.24, baseBox.descent + (subBox?.ascent ?? 0) * 0.42);
      const rightW = Math.max(subBox?.width ?? 0, supBox?.width ?? 0);
      const width = baseBox.width + rightW + 1.5;
      const ascent = Math.max(baseBox.ascent, supBox ? supShift + supBox.ascent : 0);
      const descent = Math.max(baseBox.descent, subBox ? subShift + subBox.descent : 0);

      return {
        width,
        ascent,
        descent,
        render: (x, baselineY, color) => {
          const parts: string[] = [baseBox.render(x, baselineY, color)];
          const sx = x + baseBox.width + 0.5;
          if (supBox) {
            parts.push(supBox.render(sx, baselineY - supShift, color));
          }
          if (subBox) {
            parts.push(subBox.render(sx, baselineY + subShift, color));
          }
          return parts.join('');
        },
      };
    }

    case 'matrix': {
      const cellSize = Math.max(9.5, fontSize * 0.86);
      const numRows = Math.max(1, node.rows.length);
      const numCols = Math.max(1, ...node.rows.map((r) => r.length));
      const cellBoxes: ILatexBox[][] = node.rows.map((row) =>
        Array.from({ length: numCols }, (_, cIdx) =>
          row[cIdx]
            ? layoutLatexAst(row[cIdx], cellSize, false)
            : { width: cellSize * 0.4, ascent: cellSize * 0.6, descent: cellSize * 0.2, render: () => '' }
        )
      );

      const colWidths = Array.from({ length: numCols }, (_, cIdx) =>
        Math.max(cellSize * 0.6, ...cellBoxes.map((r) => r[cIdx].width))
      );
      const rowAscents = cellBoxes.map((r) => Math.max(cellSize * 0.65, ...r.map((b) => b.ascent)));
      const rowDescents = cellBoxes.map((r) => Math.max(cellSize * 0.22, ...r.map((b) => b.descent)));

      const colGap = Math.max(8, fontSize * 0.55);
      const rowGap = Math.max(5, fontSize * 0.32);
      const delimW = node.kind === 'matrix' ? 2 : Math.max(6, fontSize * 0.42);

      const innerW =
        colWidths.reduce((a, b) => a + b, 0) + Math.max(0, numCols - 1) * colGap;
      const innerH =
        rowAscents.reduce((a, b) => a + b, 0) +
        rowDescents.reduce((a, b) => a + b, 0) +
        Math.max(0, numRows - 1) * rowGap +
        4;

      const axisOffset = fontSize * 0.28;
      const ascent = innerH / 2 + axisOffset;
      const descent = Math.max(fontSize * 0.25, innerH / 2 - axisOffset);
      const totalW = innerW + delimW * 2 + 6;
      const strokeW = Math.max(1.2, fontSize * 0.075);

      return {
        width: totalW,
        ascent,
        descent,
        render: (x, baselineY, color) => {
          const topY = baselineY - ascent + 1;
          const bottomY = baselineY + descent - 1;
          const leftX = x + 2;
          const rightX = x + totalW - 2;
          const parts: string[] = [`<g class="board-latex-matrix" data-matrix-kind="${node.kind}">`];

          if (node.kind === 'bmatrix') {
            const arm = Math.max(4, delimW * 0.68);
            parts.push(
              `<path d="M ${num(leftX + arm)} ${num(topY)} L ${num(leftX)} ${num(topY)} L ${num(leftX)} ${num(bottomY)} L ${num(leftX + arm)} ${num(bottomY)}" fill="none" stroke="${escSvg(color)}" stroke-width="${num(strokeW)}" stroke-linecap="square"/>`,
              `<path d="M ${num(rightX - arm)} ${num(topY)} L ${num(rightX)} ${num(topY)} L ${num(rightX)} ${num(bottomY)} L ${num(rightX - arm)} ${num(bottomY)}" fill="none" stroke="${escSvg(color)}" stroke-width="${num(strokeW)}" stroke-linecap="square"/>`
            );
          } else if (node.kind === 'pmatrix') {
            const arm = Math.max(4.5, delimW * 0.72);
            const midY = (topY + bottomY) / 2;
            parts.push(
              `<path d="M ${num(leftX + arm)} ${num(topY)} Q ${num(leftX - 1.5)} ${num(midY)}, ${num(leftX + arm)} ${num(bottomY)}" fill="none" stroke="${escSvg(color)}" stroke-width="${num(strokeW)}" stroke-linecap="round"/>`,
              `<path d="M ${num(rightX - arm)} ${num(topY)} Q ${num(rightX + 1.5)} ${num(midY)}, ${num(rightX - arm)} ${num(bottomY)}" fill="none" stroke="${escSvg(color)}" stroke-width="${num(strokeW)}" stroke-linecap="round"/>`
            );
          } else if (node.kind === 'vmatrix') {
            parts.push(
              `<line x1="${num(leftX + 2)}" y1="${num(topY)}" x2="${num(leftX + 2)}" y2="${num(bottomY)}" stroke="${escSvg(color)}" stroke-width="${num(strokeW)}"/>`,
              `<line x1="${num(rightX - 2)}" y1="${num(topY)}" x2="${num(rightX - 2)}" y2="${num(bottomY)}" stroke="${escSvg(color)}" stroke-width="${num(strokeW)}"/>`
            );
          }

          let currY = topY + 2;
          for (let r = 0; r < numRows; r += 1) {
            const rBase = currY + rowAscents[r];
            let currX = leftX + delimW + 1;
            for (let c = 0; c < numCols; c += 1) {
              const cell = cellBoxes[r][c];
              const cellX = currX + (colWidths[c] - cell.width) / 2;
              parts.push(cell.render(cellX, rBase, color));
              currX += colWidths[c] + colGap;
            }
            currY += rowAscents[r] + rowDescents[r] + rowGap;
          }

          parts.push('</g>');
          return parts.join('');
        },
      };
    }
  }
}

function astToPlainText(node: LatexAstNode): string {
  switch (node.type) {
    case 'space':
      return ' ';
    case 'symbol':
      return node.value;
    case 'row':
      return node.items.map(astToPlainText).join('');
    case 'frac':
      return `(${astToPlainText(node.num)})/(${astToPlainText(node.den)})`;
    case 'sqrt':
      return node.index
        ? `root[${astToPlainText(node.index)}](${astToPlainText(node.radicand)})`
        : `sqrt(${astToPlainText(node.radicand)})`;
    case 'scripts': {
      const base = astToPlainText(node.base);
      const sub = node.sub ? `_${astToPlainText(node.sub)}` : '';
      const sup = node.sup ? `^${astToPlainText(node.sup)}` : '';
      return `${base}${sub}${sup}`;
    }
    case 'matrix': {
      const rows = node.rows.map((r) => r.map(astToPlainText).join(', ')).join('; ');
      return `[${rows}]`;
    }
  }
}

export function latexToPlainText(latex: string): string {
  const cleaned = String(latex ?? '')
    .trim()
    .replace(/^\$\$([\s\S]*)\$\$$/, '$1')
    .replace(/^\$([\s\S]*)\$$/, '$1');
  if (!cleaned) return '';
  const ast = new LatexParser(cleaned).parseExpression(false);
  return astToPlainText(ast);
}

export function measureAndRenderBoardLatex(
  latex: string,
  options?: IBoardLatexRenderOptions
): IBoardLatexMeasuredSvg {
  const displayMode = options?.displayMode ?? true;
  const fontSize = Math.max(10, options?.fontSize ?? (displayMode ? 18 : 14));
  const color = options?.color ?? '#0F172A';
  const pad = options?.padding ?? (displayMode ? 10 : 3);

  const normalized = String(latex ?? '')
    .trim()
    .replace(/^\$\$([\s\S]*)\$\$$/, '$1')
    .replace(/^\$([\s\S]*)\$$/, '$1');

  const ast = new LatexParser(normalized || 'x').parseExpression(false);
  const box = layoutLatexAst(ast, fontSize, displayMode);
  const plainText = astToPlainText(ast);

  const width = Math.max(24, Math.ceil(box.width + pad * 2));
  const height = Math.max(20, Math.ceil(box.ascent + box.descent + pad * 2));
  const baselineY = pad + box.ascent;
  const innerGroup = `<g class="board-latex-math" data-latex="${escSvg(normalized)}">${box.render(pad, baselineY, color)}</g>`;

  const bgRect = options?.backgroundColor
    ? `<rect x="0" y="0" width="${num(width)}" height="${num(height)}" rx="6" fill="${escSvg(options.backgroundColor)}"/>`
    : '';

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${num(width)}" height="${num(height)}" viewBox="0 0 ${num(width)} ${num(height)}">${bgRect}${innerGroup}</svg>`;

  return {
    svg,
    innerGroup,
    width,
    height,
    ascent: box.ascent,
    descent: box.descent,
    plainText,
  };
}

/**
 * Pure-TS zero-dependency LaTeX formula vector SVG renderer.
 */
export function renderBoardLatexSvg(latex: string, options?: IBoardLatexRenderOptions): string {
  return measureAndRenderBoardLatex(latex, options).svg;
}

/**
 * Renders a LaTeX formula to a standalone `data:image/svg+xml;utf8,...` Data URI.
 */
export function renderBoardLatexDataUri(
  latex: string,
  options?: IBoardLatexRenderOptions
): string {
  const svg = renderBoardLatexSvg(latex, options);
  return `data:image/svg+xml;utf8,${encodeURIComponent(svg)}`;
}

const INLINE_LATEX_PATTERN = /\$\$([\s\S]+?)\$\$|\$(?!\s)((?:\\.|[^$\n\\])+?)(?<!\s)\$/g;

/**
 * Checks whether a plain text string contains inline `$...$` or display `$$...$$` LaTeX math.
 */
export function containsInlineLatexMath(text: string): boolean {
  if (!text || !text.includes('$')) return false;
  INLINE_LATEX_PATTERN.lastIndex = 0;
  return INLINE_LATEX_PATTERN.test(text);
}

/**
 * Splits a text line or paragraph into plain-text and inline/display LaTeX math segments.
 */
export function parseInlineLatexSegments(text: string): IInlineLatexSegment[] {
  const source = String(text ?? '');
  if (!source) return [];

  const segments: IInlineLatexSegment[] = [];
  INLINE_LATEX_PATTERN.lastIndex = 0;
  let lastIdx = 0;
  let match: RegExpExecArray | null = INLINE_LATEX_PATTERN.exec(source);

  while (match !== null) {
    if (match.index > lastIdx) {
      segments.push({ kind: 'text', value: source.slice(lastIdx, match.index) });
    }
    if (match[1] !== undefined) {
      segments.push({ kind: 'math', value: match[1].trim(), displayMode: true });
    } else if (match[2] !== undefined) {
      segments.push({ kind: 'math', value: match[2].trim(), displayMode: false });
    }
    lastIdx = match.index + match[0].length;
    match = INLINE_LATEX_PATTERN.exec(source);
  }

  if (lastIdx < source.length) {
    segments.push({ kind: 'text', value: source.slice(lastIdx) });
  }
  return segments;
}

/**
 * Replaces inline `$...$` / `$$...$$` expressions with clean human-readable math notation
 * for PDF / PPTX text fallback channels.
 */
export function formatInlineLatexPlainText(text: string): string {
  if (!containsInlineLatexMath(text)) return String(text ?? '');
  return parseInlineLatexSegments(text)
    .map((seg) => (seg.kind === 'math' ? latexToPlainText(seg.value) : seg.value))
    .join('');
}

/**
 * Renders single-line or multiline text containing inline `$...$` / `$$...$$` LaTeX math
 * as crisp vector SVG (standalone `<svg>` by default, or an embeddable `<g>` when `wrapSvg: false`).
 */
export function renderTextWithInlineLatexSvg(
  text: string,
  options?: IRenderInlineLatexTextOptions
): string {
  const fontSize = Math.max(9, options?.fontSize ?? 13);
  const color = options?.color ?? '#0F172A';
  const fontWeight = options?.fontWeight ?? 500;
  const anchor = options?.anchor ?? 'middle';
  const wrapSvg = options?.wrapSvg ?? (options?.x === undefined && options?.y === undefined);

  const lines = String(text ?? '').split(/\r?\n/);

  interface ILineLayout {
    width: number;
    ascent: number;
    descent: number;
    renderAt: (startX: number, baselineY: number) => string;
  }

  const laidOutLines: ILineLayout[] = lines.map((line) => {
    const segs = parseInlineLatexSegments(line);
    if (segs.length === 0) {
      return {
        width: 0,
        ascent: fontSize * 0.78,
        descent: fontSize * 0.24,
        renderAt: () => '',
      };
    }

    const items = segs.map((seg) => {
      if (seg.kind === 'math') {
        const ast = new LatexParser(seg.value || 'x').parseExpression(false);
        const box = layoutLatexAst(ast, fontSize * (seg.displayMode ? 1.08 : 0.98), Boolean(seg.displayMode));
        return {
          width: box.width + 4,
          ascent: box.ascent,
          descent: box.descent,
          renderItem: (ix: number, base: number) =>
            `<g class="board-inline-math" data-latex="${escSvg(seg.value)}">${box.render(ix + 2, base, color)}</g>`,
        };
      }
      const w = estimateTextWidth(seg.value, fontSize);
      return {
        width: w,
        ascent: fontSize * 0.78,
        descent: fontSize * 0.24,
        renderItem: (ix: number, base: number) =>
          `<text x="${num(ix)}" y="${num(base)}" fill="${escSvg(color)}" font-family="Inter, -apple-system, BlinkMacSystemFont, 'PingFang SC', sans-serif" font-size="${num(fontSize)}" font-weight="${escSvg(String(fontWeight))}">${escSvg(seg.value)}</text>`,
      };
    });

    const lineW = items.reduce((a, b) => a + b.width, 0);
    const ascent = Math.max(fontSize * 0.78, ...items.map((i) => i.ascent));
    const descent = Math.max(fontSize * 0.24, ...items.map((i) => i.descent));

    return {
      width: lineW,
      ascent,
      descent,
      renderAt: (startX: number, baselineY: number) => {
        let curX = startX;
        const parts: string[] = [];
        for (const item of items) {
          parts.push(item.renderItem(curX, baselineY));
          curX += item.width;
        }
        return parts.join('');
      },
    };
  });

  const lineGap = Math.max(4, fontSize * 0.26);
  const totalHeight =
    laidOutLines.reduce((acc, l) => acc + l.ascent + l.descent, 0) +
    Math.max(0, laidOutLines.length - 1) * lineGap;
  const maxWidth = Math.max(24, ...laidOutLines.map((l) => l.width));

  if (wrapSvg) {
    const pad = 6;
    const svgW = Math.ceil(maxWidth + pad * 2);
    const svgH = Math.ceil(totalHeight + pad * 2);
    let currY = pad;
    const body: string[] = [];
    for (const l of laidOutLines) {
      const startX =
        anchor === 'middle'
          ? (svgW - l.width) / 2
          : anchor === 'end'
            ? svgW - pad - l.width
            : pad;
      body.push(l.renderAt(startX, currY + l.ascent));
      currY += l.ascent + l.descent + lineGap;
    }
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${num(svgW)}" height="${num(svgH)}" viewBox="0 0 ${num(svgW)} ${num(svgH)}"><g class="board-inline-latex-block">${body.join('')}</g></svg>`;
  }

  const refX = options?.x ?? 0;
  const refY = options?.y ?? 0;
  let currTop = refY - totalHeight / 2;
  const body: string[] = [];
  for (const l of laidOutLines) {
    const startX =
      anchor === 'middle' ? refX - l.width / 2 : anchor === 'end' ? refX - l.width : refX;
    body.push(l.renderAt(startX, currTop + l.ascent));
    currTop += l.ascent + l.descent + lineGap;
  }
  return `<g class="board-inline-latex-block">${body.join('')}</g>`;
}
