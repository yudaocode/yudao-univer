import { evaluatePdfJsxElement, Fragment } from './node';
import type {
  IPdfJsxNode,
  PDF_JSX_FRAGMENT_SYMBOL,
  PdfJsxComponent,
  PdfJsxIntrinsicKind,
} from './types';

export { Fragment };

export function jsx(
  type: PdfJsxIntrinsicKind | typeof PDF_JSX_FRAGMENT_SYMBOL | PdfJsxComponent | string,
  props: Record<string, any> | null,
  key?: string | number
): IPdfJsxNode {
  return evaluatePdfJsxElement(type, props, key);
}

export function jsxs(
  type: PdfJsxIntrinsicKind | typeof PDF_JSX_FRAGMENT_SYMBOL | PdfJsxComponent | string,
  props: Record<string, any> | null,
  key?: string | number
): IPdfJsxNode {
  return evaluatePdfJsxElement(type, props, key);
}

export function jsxDEV(
  type: PdfJsxIntrinsicKind | typeof PDF_JSX_FRAGMENT_SYMBOL | PdfJsxComponent | string,
  props: Record<string, any> | null,
  key?: string | number
): IPdfJsxNode {
  return evaluatePdfJsxElement(type, props, key);
}

// eslint-disable-next-line @typescript-eslint/no-namespace
export namespace JSX {
  export type Element = IPdfJsxNode;
  export interface ElementChildrenAttribute {
    children: {};
  }
  export interface IntrinsicAttributes {
    key?: string | number | null;
  }
  export interface IntrinsicElements {
    [elemName: string]: Record<string, any>;
  }
}
