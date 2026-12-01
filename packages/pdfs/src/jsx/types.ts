import type { PdfPaperPresetName } from '../diagnostics/pdf-template-doctor';
import type { IPdfExportOptions } from '../exporter/pdf-exporter';
import type {
  PdfBarcodeFormat,
  PdfColorSpaceType,
  PdfTextFormatMode,
} from '../types/pdf-data';

export const PDF_JSX_ELEMENT_SYMBOL = Symbol.for('univer.pdfs.jsx.element');
export const PDF_JSX_FRAGMENT_SYMBOL = Symbol.for('univer.pdfs.jsx.fragment');

export type PdfJsxIntrinsicKind =
  | 'Fragment'
  | 'Document'
  | 'Page'
  | 'Header'
  | 'Footer'
  | 'Static'
  | 'Absolute'
  | 'Stack'
  | 'Row'
  | 'Box'
  | 'Spacer'
  | 'PageBreak'
  | 'Text'
  | 'MultiVariableText'
  | 'Image'
  | 'Svg'
  | 'Rectangle'
  | 'Ellipse'
  | 'Line'
  | 'List'
  | 'Table'
  | 'Barcode'
  | 'QrCode';

export type PdfJsxPaddingSpec =
  | number
  | [number, number]
  | [number, number, number, number]
  | { top?: number; right?: number; bottom?: number; left?: number };

export type PdfJsxChild =
  | IPdfJsxNode
  | string
  | number
  | boolean
  | null
  | undefined
  | PdfJsxChild[];

export interface IPdfJsxNode<P = Record<string, any>> {
  $$typeof: typeof PDF_JSX_ELEMENT_SYMBOL;
  kind: PdfJsxIntrinsicKind;
  props: P;
  key?: string | number | null;
}

export type PdfJsxComponent<P = any> = (props: P) => IPdfJsxNode | null;

export interface IJsxContainerStyleProps {
  /** Width in millimeters (optional; defaults to available parent width or flex share) */
  width?: number;
  /** Fixed or minimum height in millimeters */
  height?: number;
  minHeight?: number;
  /** Flex grow factor inside `<Row>` */
  flex?: number;
  /** Padding in millimeters */
  padding?: PdfJsxPaddingSpec;
  backgroundColor?: string;
  borderColor?: string;
  /** Border stroke width in points (default `0` unless `borderColor` is set, then `1`) */
  borderWidth?: number;
  borderDashArray?: number[];
  opacity?: number;
  name?: string;
  children?: PdfJsxChild;
}

export interface IJsxDocumentProps {
  name?: string;
  title?: string;
  colorType?: PdfColorSpaceType;
  sampleData?: Record<string, unknown>;
  children?: PdfJsxChild;
}

export interface IJsxPageProps {
  size?: PdfPaperPresetName | string | { width: number; height: number };
  orientation?: 'portrait' | 'landscape';
  /** Page margins in millimeters (default `[15, 15, 15, 15]`) */
  padding?: PdfJsxPaddingSpec;
  margins?: PdfJsxPaddingSpec;
  backgroundColor?: string;
  title?: string;
  children?: PdfJsxChild;
}

export interface IJsxHeaderFooterProps extends IJsxContainerStyleProps {
  /** Vertical offset in millimeters from top (for Header) or bottom (for Footer) */
  offsetMm?: number;
}

export interface IJsxStaticProps {
  x?: number;
  y?: number;
  width?: number;
  height?: number;
  children?: PdfJsxChild;
}

export interface IJsxAbsoluteProps extends IJsxContainerStyleProps {
  /** X position in millimeters from page left */
  x: number;
  /** Y position in millimeters from page top */
  y: number;
  rotate?: number;
  flipX?: boolean;
  flipY?: boolean;
}

export interface IJsxStackProps extends IJsxContainerStyleProps {
  /** Vertical gap between children in millimeters (default `0`) */
  gap?: number;
  alignItems?: 'start' | 'center' | 'end' | 'stretch';
}

export interface IJsxRowProps extends IJsxContainerStyleProps {
  /** Horizontal gap between children in millimeters (default `0`) */
  gap?: number;
  alignItems?: 'start' | 'center' | 'end' | 'stretch';
  justifyContent?: 'start' | 'center' | 'end' | 'space-between';
}

export interface IJsxBoxProps extends IJsxContainerStyleProps {
  gap?: number;
}

export interface IJsxSpacerProps {
  /** Size in millimeters (vertical in `<Stack>`, horizontal in `<Row>`) */
  size?: number;
  width?: number;
  height?: number;
  flex?: number;
}

export interface IJsxPageBreakProps {
  key?: string | number;
}

export interface IJsxTextProps {
  name?: string;
  field?: string;
  content?: string;
  width?: number;
  height?: number;
  flex?: number;
  fontSize?: number;
  fontFamily?: string;
  fontWeight?: 'normal' | 'bold';
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  backgroundColor?: string;
  borderColor?: string;
  borderWidth?: number;
  padding?: number;
  lineHeight?: number;
  align?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  textFormat?: PdfTextFormatMode;
  overflow?: 'clip' | 'shrink' | 'expand';
  rotate?: number;
  flipX?: boolean;
  flipY?: boolean;
  required?: boolean;
  linkUrl?: string;
  children?: PdfJsxChild;
}

export interface IJsxMultiVariableTextProps extends IJsxTextProps {
  variables?: string[];
}

export interface IJsxImageProps {
  name?: string;
  field?: string;
  src?: string;
  width?: number;
  height?: number;
  flex?: number;
  fit?: 'contain' | 'cover' | 'fill';
  objectPosition?: string;
  alt?: string;
  opacity?: number;
  rotate?: number;
  flipX?: boolean;
  flipY?: boolean;
}

export interface IJsxSvgProps {
  name?: string;
  field?: string;
  svg?: string;
  content?: string;
  width?: number;
  height?: number;
  flex?: number;
  opacity?: number;
  rotate?: number;
  flipX?: boolean;
  flipY?: boolean;
  children?: PdfJsxChild;
}

export interface IJsxShapeProps {
  name?: string;
  width?: number;
  height?: number;
  flex?: number;
  fill?: string;
  fillColor?: string;
  stroke?: string;
  strokeColor?: string;
  strokeWidth?: number;
  dashArray?: number[];
  opacity?: number;
  rotate?: number;
  flipX?: boolean;
  flipY?: boolean;
}

export interface IJsxLineProps {
  name?: string;
  width?: number;
  height?: number;
  flex?: number;
  color?: string;
  strokeColor?: string;
  thickness?: number;
  strokeWidth?: number;
  dashArray?: number[];
  startArrow?: boolean;
  endArrow?: boolean;
  opacity?: number;
  rotate?: number;
}

export interface IJsxListProps {
  name?: string;
  items?: string[];
  ordered?: boolean;
  listType?: 'bullet' | 'ordered' | 'check';
  width?: number;
  height?: number;
  flex?: number;
  fontSize?: number;
  lineHeight?: number;
  color?: string;
  overflow?: 'clip' | 'expand';
  children?: PdfJsxChild;
}

export interface IJsxTableColumnSpec {
  header: string;
  field?: string;
  widthRatio?: number;
  align?: 'left' | 'center' | 'right';
  format?: 'text' | 'number' | 'currency' | 'percent';
  currencySymbol?: string;
  decimals?: number;
  summaryType?: 'none' | 'sum' | 'avg' | 'count';
}

export interface IJsxTableProps {
  name?: string;
  field?: string;
  columns?: Array<string | IJsxTableColumnSpec>;
  rows?: unknown[][];
  width?: number;
  height?: number;
  flex?: number;
  headerHeight?: number;
  rowHeight?: number;
  borderColor?: string;
  zebraStripeColor?: string;
  showPageSubtotal?: boolean;
  showGrandTotal?: boolean;
  avoidOrphanHeader?: boolean;
}

export interface IJsxBarcodeProps {
  name?: string;
  field?: string;
  value?: string;
  content?: string;
  format?: PdfBarcodeFormat;
  width?: number;
  height?: number;
  flex?: number;
  displayValue?: boolean;
  foregroundColor?: string;
  backgroundColor?: string;
  rotate?: number;
}

export interface IJsxQrCodeProps {
  name?: string;
  field?: string;
  value?: string;
  content?: string;
  size?: number;
  width?: number;
  height?: number;
  flex?: number;
  foregroundColor?: string;
  backgroundColor?: string;
  rotate?: number;
}

export interface IRenderJsxOptions {
  name?: string;
  defaultPageSize?: PdfPaperPresetName | string | { width: number; height: number };
  defaultPaddingMm?: PdfJsxPaddingSpec;
}

export interface IExportJsxToPdfOptions extends IRenderJsxOptions, IPdfExportOptions {}
