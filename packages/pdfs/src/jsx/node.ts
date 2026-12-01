import {
  type IPdfJsxNode,
  PDF_JSX_ELEMENT_SYMBOL,
  PDF_JSX_FRAGMENT_SYMBOL,
  type PdfJsxChild,
  type PdfJsxComponent,
  type PdfJsxIntrinsicKind,
  type PdfJsxPaddingSpec,
} from './types';

export function isPdfJsxNode(value: unknown): value is IPdfJsxNode {
  return Boolean(
    value &&
      typeof value === 'object' &&
      (value as IPdfJsxNode).$$typeof === PDF_JSX_ELEMENT_SYMBOL &&
      typeof (value as IPdfJsxNode).kind === 'string'
  );
}

export function createPdfJsxNode<P extends Record<string, any>>(
  kind: PdfJsxIntrinsicKind,
  props?: P | null,
  key?: string | number | null
): IPdfJsxNode<P> {
  return {
    $$typeof: PDF_JSX_ELEMENT_SYMBOL,
    kind,
    props: (props ?? ({} as P)) as P,
    key: key ?? null,
  };
}

/**
 * Zero-React JSX Fragment component (`<>...</>`).
 */
export function Fragment(props: { children?: PdfJsxChild }): IPdfJsxNode<{ children?: PdfJsxChild }> {
  return createPdfJsxNode('Fragment', props);
}
(Fragment as any).$$fragment = PDF_JSX_FRAGMENT_SYMBOL;

/**
 * Evaluates a JSX tag (`string`, `Fragment`, or function component) into a normalized `IPdfJsxNode`.
 */
export function evaluatePdfJsxElement(
  type: PdfJsxIntrinsicKind | typeof PDF_JSX_FRAGMENT_SYMBOL | PdfJsxComponent | string,
  rawProps: Record<string, any> | null | undefined,
  key?: string | number | null
): IPdfJsxNode {
  const props = rawProps ? { ...rawProps } : {};
  if (type === PDF_JSX_FRAGMENT_SYMBOL || type === Fragment || type === 'Fragment') {
    return createPdfJsxNode('Fragment', props, key);
  }
  if (typeof type === 'function') {
    const rendered = type(props);
    if (!rendered) {
      return createPdfJsxNode('Fragment', { children: [] }, key);
    }
    if (key !== undefined && key !== null && rendered.key == null) {
      return { ...rendered, key };
    }
    return rendered;
  }
  return createPdfJsxNode(type as PdfJsxIntrinsicKind, props, key);
}

/**
 * Flattens nested `Fragment`s and arrays of `PdfJsxChild` into concrete `IPdfJsxNode` children
 * (converting stray primitive strings/numbers into `<Text>` nodes when inside layout containers).
 */
export function flattenJsxChildrenToNodes(children: PdfJsxChild): IPdfJsxNode[] {
  const out: IPdfJsxNode[] = [];

  const visit = (item: PdfJsxChild) => {
    if (item === null || item === undefined || typeof item === 'boolean') return;
    if (Array.isArray(item)) {
      for (const sub of item) visit(sub);
      return;
    }
    if (isPdfJsxNode(item)) {
      if (item.kind === 'Fragment') {
        visit(item.props?.children);
      } else {
        out.push(item);
      }
      return;
    }
    if (typeof item === 'string' || typeof item === 'number') {
      const str = String(item);
      if (str.length > 0) {
        out.push(createPdfJsxNode('Text', { content: str }));
      }
    }
  };

  visit(children);
  return out;
}

/**
 * Extracts concatenated plain string text from JSX `children` (for `<Text>{'Invoice #'}{101}</Text>`).
 */
export function extractJsxTextContent(children: PdfJsxChild, fallback = ''): string {
  if (children === null || children === undefined || typeof children === 'boolean') {
    return fallback;
  }
  const parts: string[] = [];
  const visit = (item: PdfJsxChild) => {
    if (item === null || item === undefined || typeof item === 'boolean') return;
    if (Array.isArray(item)) {
      for (const sub of item) visit(sub);
      return;
    }
    if (typeof item === 'string' || typeof item === 'number') {
      parts.push(String(item));
      return;
    }
    if (isPdfJsxNode(item)) {
      if (typeof item.props?.content === 'string') {
        parts.push(item.props.content);
      } else if (item.props?.children !== undefined) {
        visit(item.props.children);
      }
    }
  };
  visit(children);
  return parts.length > 0 ? parts.join('') : fallback;
}

/**
 * Normalizes a `PdfJsxPaddingSpec` into `[topMm, rightMm, bottomMm, leftMm]`.
 */
export function resolvePaddingMm(
  spec: PdfJsxPaddingSpec | undefined,
  defaultAll = 0
): [number, number, number, number] {
  if (spec === undefined || spec === null) {
    return [defaultAll, defaultAll, defaultAll, defaultAll];
  }
  if (typeof spec === 'number') {
    const v = Math.max(0, spec);
    return [v, v, v, v];
  }
  if (Array.isArray(spec)) {
    if (spec.length === 2) {
      const v = Math.max(0, spec[0]);
      const h = Math.max(0, spec[1]);
      return [v, h, v, h];
    }
    return [
      Math.max(0, spec[0] ?? 0),
      Math.max(0, spec[1] ?? 0),
      Math.max(0, spec[2] ?? 0),
      Math.max(0, spec[3] ?? 0),
    ];
  }
  return [
    Math.max(0, spec.top ?? 0),
    Math.max(0, spec.right ?? 0),
    Math.max(0, spec.bottom ?? 0),
    Math.max(0, spec.left ?? 0),
  ];
}
