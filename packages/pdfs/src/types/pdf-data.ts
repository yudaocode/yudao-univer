import type { LocaleType } from '@univerjs/core';

export const UNIVER_PDF_SCHEMA = 'univer-pdf-unit' as const;
export const UNIVER_PDF_SCHEMA_VERSION = 1 as const;

/** 1 PostScript point = 1/72 inch; 1 inch = 25.4 mm */
export const PT_PER_MM = 72 / 25.4;

export function mmToPt(mm: number): number {
  return Math.round(mm * PT_PER_MM * 100) / 100;
}

export function ptToMm(pt: number): number {
  return Math.round((pt / PT_PER_MM) * 100) / 100;
}

export type PdfDisplayUnit = 'pt' | 'mm';

export interface IPdfPageSize {
  /** Page width in PostScript points (pt) */
  width: number;
  /** Page height in PostScript points (pt) */
  height: number;
  preset?:
    | 'A4'
    | 'A4_LANDSCAPE'
    | 'A5'
    | 'LETTER'
    | 'RECEIPT_80MM'
    | 'INVOICE_240_140'
    | 'INVOICE_240_93'
    | 'CUSTOM';
}

export const PDF_PAGE_PRESETS: Record<NonNullable<IPdfPageSize['preset']>, IPdfPageSize> = {
  A4: { width: 595.28, height: 841.89, preset: 'A4' },
  A4_LANDSCAPE: { width: 841.89, height: 595.28, preset: 'A4_LANDSCAPE' },
  A5: { width: 419.53, height: 595.28, preset: 'A5' },
  LETTER: { width: 612, height: 792, preset: 'LETTER' },
  RECEIPT_80MM: { width: mmToPt(80), height: mmToPt(200), preset: 'RECEIPT_80MM' },
  INVOICE_240_140: { width: mmToPt(240), height: mmToPt(140), preset: 'INVOICE_240_140' },
  INVOICE_240_93: { width: mmToPt(240), height: mmToPt(93), preset: 'INVOICE_240_93' },
  CUSTOM: { width: 595.28, height: 841.89, preset: 'CUSTOM' },
};

export interface IPdfSourceDocumentRef {
  id: string;
  fileName?: string;
  mimeType: 'application/pdf';
  /** Base64 Data URI or URL of imported source PDF */
  dataUri?: string;
  pageCount?: number;
}

export interface IPdfResourceBinding {
  id: string;
  type: 'image' | 'pdf' | 'font';
  name?: string;
  mimeType: string;
  dataUri: string;
}

export type PdfPageRotation = 0 | 90 | 180 | 270;

export interface IPdfCropBox {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface IPdfPage {
  id: string;
  title?: string;
  /** Optional per-page size override; falls back to document.pageSize */
  pageSize?: IPdfPageSize;
  /** 1-based page index in sourceDocumentRef if backed by an imported PDF */
  sourcePageNumber?: number;
  backgroundColor?: string;
  /** Clockwise page rotation in degrees (`0 | 90 | 180 | 270`) */
  rotation?: PdfPageRotation;
  /** Optional page crop box in top-left PostScript points */
  cropBox?: IPdfCropBox;
}

export interface IPdfDocument {
  pageSize: IPdfPageSize;
  /** Optional printable page margin guides in pt [top, right, bottom, left] */
  margins?: [number, number, number, number];
  pages: Record<string, IPdfPage>;
  pageOrder: string[];
}

export enum PdfElementType {
  TEXT = 'text',
  LIST = 'list',
  IMAGE = 'image',
  SVG = 'svg',
  TABLE = 'table',
  QRCODE = 'qrcode',
  BARCODE = 'barcode',
  SHAPE = 'shape',
  LINE = 'line',
  ELLIPSE = 'ellipse',
  POLYGON = 'polygon',
  STAMP = 'stamp',
  INK = 'ink',
  CHECKBOX = 'checkbox',
  RADIO_GROUP = 'radioGroup',
  SELECT = 'select',
  ANNOTATION = 'annotation',
  REDACTION = 'redaction',
}

export type PdfInteractionMode = 'select' | 'pan' | 'ink' | 'form';

export type PdfBarcodeFormat =
  | 'CODE128'
  | 'EAN13'
  | 'EAN8'
  | 'UPC'
  | 'CODE39'
  | 'ITF14'
  | 'GS1_128'
  | 'DATAMATRIX'
  | 'PDF417';

export interface IPdfElementTransform {
  /** X coordinate in pt from top-left of page */
  left: number;
  /** Y coordinate in pt from top-left of page */
  top: number;
  /** Width in pt */
  width: number;
  /** Height in pt */
  height: number;
  /** Clockwise rotation in degrees */
  angle?: number;
}

export interface IPdfTextStyle {
  fontFamily?: string;
  fontSize?: number;
  fontWeight?: 'normal' | 'bold';
  italic?: boolean;
  underline?: boolean;
  color?: string;
  backgroundColor?: string;
  borderColor?: string;
  borderWidth?: number;
  borderRadius?: number;
  textAlign?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  lineHeight?: number;
  padding?: number;
}

export interface IPdfRichTextSpan {
  text: string;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  fontSize?: number;
  underline?: boolean;
}

export interface IPdfTableColumn {
  id: string;
  header: string;
  /** Dataset property key for dynamic row rendering, e.g. 'itemName' */
  field: string;
  /** Relative column width weight (e.g. 1, 2, 3) */
  widthRatio: number;
  align?: 'left' | 'center' | 'right';
  format?: 'text' | 'number' | 'currency' | 'percent';
  decimals?: number;
  currencySymbol?: string;
  summaryType?: 'none' | 'sum' | 'avg' | 'count';
}

export interface IPdfPageElementBase {
  id: string;
  type: PdfElementType;
  name?: string;
  transform: IPdfElementTransform;
  opacity?: number;
  locked?: boolean;
  hidden?: boolean;
  /** Optional report dataset binding path, e.g. 'order.orderNo' or 'items' */
  bindingField?: string;
  /** Optional interactive form field key (`pdfme` Form parity) */
  fieldKey?: string;
  required?: boolean;
  /** Optional external URI action (`/Annot /Subtype /Link`) */
  linkUrl?: string;
  /** Optional 0-based internal target page destination (`/Annot /Subtype /Link`) */
  linkPageIndex?: number;
  metadata?: Record<string, unknown>;
}

export interface IPdfTextElement extends IPdfPageElementBase {
  type: PdfElementType.TEXT;
  content: string;
  /** Automatically shrink font size when text exceeds box dimensions (`pdfme` `dynamicFontSize` parity) */
  autoFitFontSize?: boolean;
  minFontSize?: number;
  /** Inline mixed-style rich text spans (`@pdfme/schemas` `multiVariableText` parity) */
  richSpans?: IPdfRichTextSpan[];
  /** Multi-column text flow inside the bounding box (`1 | 2 | 3`) */
  columns?: number;
  /** Horizontal gap in points between multi-column text columns (default `12`) */
  columnGapPt?: number;
  /** Required template variable paths validated via `validatePdfTemplateVariables` */
  requiredVariables?: string[];
  style?: IPdfTextStyle;
}

export interface IPdfImageElement extends IPdfPageElementBase {
  type: PdfElementType.IMAGE;
  src?: string;
  resourceId?: string;
  fit?: 'contain' | 'cover' | 'fill';
  borderColor?: string;
  borderWidth?: number;
  borderRadius?: number;
}

export interface IPdfTableElement extends IPdfPageElementBase {
  type: PdfElementType.TABLE;
  columns: IPdfTableColumn[];
  /** Sample/static rows when no dynamic dataset rows are supplied */
  rows?: string[][];
  headerHeight?: number;
  rowHeight?: number;
  borderColor?: string;
  borderWidth?: number;
  stripedColor?: string;
  /** Alternating even/odd body row background fill color */
  zebraStripeColor?: string;
  /** Appends a per-page subtotal row at the bottom of each page aggregating only that page's rows */
  showPageSubtotal?: boolean;
  /** Label for the per-page subtotal row (default `'本页小计'`) */
  pageSubtotalLabel?: string;
  /** Appends a grand-total row at the end of the final page aggregating all rows across all pages */
  showGrandTotal?: boolean;
  /** Label for the grand-total row (default `'总计'`) */
  grandTotalLabel?: string;
  headerStyle?: IPdfTextStyle;
  bodyStyle?: IPdfTextStyle;
}

export interface IPdfQrCodeElement extends IPdfPageElementBase {
  type: PdfElementType.QRCODE;
  content: string;
  foregroundColor?: string;
  backgroundColor?: string;
}

export interface IPdfBarcodeElement extends IPdfPageElementBase {
  type: PdfElementType.BARCODE;
  content: string;
  barcodeFormat?: PdfBarcodeFormat;
  displayValue?: boolean;
  foregroundColor?: string;
  backgroundColor?: string;
}

export interface IPdfSvgElement extends IPdfPageElementBase {
  type: PdfElementType.SVG;
  svgContent: string;
}

export interface IPdfCheckboxElement extends IPdfPageElementBase {
  type: PdfElementType.CHECKBOX;
  label: string;
  checked: boolean;
  style?: IPdfTextStyle;
}

export interface IPdfRadioGroupElement extends IPdfPageElementBase {
  type: PdfElementType.RADIO_GROUP;
  options: string[];
  value: string;
  direction?: 'horizontal' | 'vertical';
  style?: IPdfTextStyle;
}

export interface IPdfSelectElement extends IPdfPageElementBase {
  type: PdfElementType.SELECT;
  options: string[];
  value: string;
  placeholder?: string;
  style?: IPdfTextStyle;
}

export interface IPdfShapeElement extends IPdfPageElementBase {
  type: PdfElementType.SHAPE;
  shapeType: 'rect' | 'line' | 'ellipse' | 'highlight';
  fillColor?: string;
  strokeColor?: string;
  strokeWidth?: number;
  borderRadius?: number;
  startArrow?: boolean;
  endArrow?: boolean;
  dashArray?: number[];
}

export interface IPdfLineElement extends IPdfPageElementBase {
  type: PdfElementType.LINE;
  strokeColor?: string;
  strokeWidth?: number;
  startArrow?: boolean;
  endArrow?: boolean;
  dashArray?: number[];
}

export interface IPdfEllipseElement extends IPdfPageElementBase {
  type: PdfElementType.ELLIPSE;
  strokeColor?: string;
  strokeWidth?: number;
  fillColor?: string;
  dashArray?: number[];
}

export interface IPdfPolygonPoint {
  /** Normalized X coordinate (0..1 relative to bounding box width) */
  x: number;
  /** Normalized Y coordinate (0..1 relative to bounding box height) */
  y: number;
}

export interface IPdfPolygonElement extends IPdfPageElementBase {
  type: PdfElementType.POLYGON;
  /** Explicit normalized vertices (0..1 relative to bounding box) */
  points?: IPdfPolygonPoint[];
  /** Regular polygon vertex count preset (e.g. 3, 5, 6, 8) when `points` is omitted */
  sides?: number;
  /** Optional star inner-radius ratio (0..1) when generating star presets */
  innerRadiusRatio?: number;
  strokeColor?: string;
  strokeWidth?: number;
  fillColor?: string;
  dashArray?: number[];
}

/**
 * Resolves normalized `0..1` vertices for an `IPdfPolygonElement`, supporting explicit `points`
 * or regular polygon / star presets via `sides` and `innerRadiusRatio`.
 */
export function resolvePolygonNormalizedPoints(
  points?: IPdfPolygonPoint[],
  sides?: number,
  innerRadiusRatio?: number
): IPdfPolygonPoint[] {
  if (Array.isArray(points) && points.length >= 3) {
    return points.map((p) => ({
      x: Math.round(Math.max(0, Math.min(1, Number(p.x) || 0)) * 10000) / 10000,
      y: Math.round(Math.max(0, Math.min(1, Number(p.y) || 0)) * 10000) / 10000,
    }));
  }
  const n = Math.max(3, Math.min(24, Math.floor(sides ?? 6)));
  const starRatio =
    innerRadiusRatio !== undefined && innerRadiusRatio > 0 && innerRadiusRatio < 1
      ? innerRadiusRatio
      : null;
  const totalVertices = starRatio ? n * 2 : n;
  const out: IPdfPolygonPoint[] = [];
  for (let i = 0; i < totalVertices; i++) {
    const angle = -Math.PI / 2 + (i * 2 * Math.PI) / totalVertices;
    const radius = starRatio && i % 2 === 1 ? 0.5 * starRatio : 0.5;
    out.push({
      x: Math.round((0.5 + radius * Math.cos(angle)) * 10000) / 10000,
      y: Math.round((0.5 + radius * Math.sin(angle)) * 10000) / 10000,
    });
  }
  return out;
}

export interface IPdfListElement extends IPdfPageElementBase {
  type: PdfElementType.LIST;
  listType: 'bullet' | 'ordered' | 'check';
  items: string[];
  style?: IPdfTextStyle;
}

export interface IPdfStampElement extends IPdfPageElementBase {
  type: PdfElementType.STAMP;
  stampShape?: 'oval' | 'circle' | 'rect';
  primaryText: string;
  secondaryText?: string;
  color?: string;
}

export interface IPdfInkPoint {
  /** Normalized X (0..width in pt relative to element left) */
  x: number;
  /** Normalized Y (0..height in pt relative to element top) */
  y: number;
}

export interface IPdfInkElement extends IPdfPageElementBase {
  type: PdfElementType.INK;
  paths: IPdfInkPoint[][];
  strokeColor: string;
  strokeWidth: number;
}

export type PdfAnnotationType = 'highlight' | 'underline' | 'strikeout' | 'squiggly' | 'stickyNote';

export type PdfAnnotationStatus = 'open' | 'accepted' | 'rejected' | 'resolved';

export interface IPdfAnnotationReply {
  id: string;
  author: string;
  content: string;
  createdAt: string;
}

export interface IPdfAnnotationElement extends IPdfPageElementBase {
  type: PdfElementType.ANNOTATION;
  annotationType: PdfAnnotationType;
  color?: string;
  opacity?: number;
  author?: string;
  comment?: string;
  status?: PdfAnnotationStatus;
  replies?: IPdfAnnotationReply[];
}

export interface IPdfRedactionElement extends IPdfPageElementBase {
  type: PdfElementType.REDACTION;
  fillColor?: string;
  overlayLabel?: string;
}

export type IPdfPageElement =
  | IPdfTextElement
  | IPdfListElement
  | IPdfImageElement
  | IPdfSvgElement
  | IPdfTableElement
  | IPdfQrCodeElement
  | IPdfBarcodeElement
  | IPdfShapeElement
  | IPdfLineElement
  | IPdfEllipseElement
  | IPdfPolygonElement
  | IPdfStampElement
  | IPdfInkElement
  | IPdfCheckboxElement
  | IPdfRadioGroupElement
  | IPdfSelectElement
  | IPdfAnnotationElement
  | IPdfRedactionElement;

export type IPdfElement = IPdfPageElement;

export interface IPdfNativeTextSpan {
  id: string;
  pageId: string;
  pageIndex: number;
  text: string;
  left: number;
  top: number;
  width: number;
  height: number;
  fontSize: number;
  suppressed?: boolean;
}

export interface IPdfBookmarkItem {
  id: string;
  title: string;
  /** 0-based target page index */
  pageIndex: number;
  /** Optional vertical offset in pt from top of target page */
  topOffsetPt?: number;
  children?: IPdfBookmarkItem[];
}

export type PdfBatesPosition = 'topRight' | 'topLeft' | 'bottomRight' | 'bottomLeft';

export interface IPdfBatesConfig {
  enabled?: boolean;
  prefix?: string;
  suffix?: string;
  startNumber?: number;
  digits?: number;
  position?: PdfBatesPosition;
}

export interface IPdfDurableEditState {
  /** Page ID -> Element ID -> Element definition */
  elementsByPage: Record<string, Record<string, IPdfPageElement>>;
  /** Page ID -> z-order Element ID array (bottom to top) */
  elementOrderByPage: Record<string, string[]>;
  /** Optional source object suppression list when editing imported PDFs */
  suppressedSourceIds?: string[];
  /** Extracted native text spans from imported base PDF pages */
  nativeTextSpansByPage?: Record<string, IPdfNativeTextSpan[]>;
}

export interface IPdfDatasetField {
  key: string;
  label: string;
  type: 'text' | 'number' | 'image' | 'qrcode' | 'barcode' | 'table';
  sampleValue?: unknown;
  /** Child columns if type === 'table' */
  columns?: Array<{ field: string; header: string; align?: 'left' | 'center' | 'right'; widthRatio?: number }>;
}

export interface IPdfDatasetSchema {
  code: string;
  name: string;
  fields: IPdfDatasetField[];
}

export interface IPdfUnitMetadata {
  datasets?: IPdfDatasetSchema[];
  sampleData?: Record<string, unknown>;
  /** Semi-transparent diagonal anti-tamper watermark text stamped across exported pages */
  watermarkText?: string;
  /** Strip imported base PDF background on export/print (needle-printer physical pre-printed form mode) */
  excludeBasePdfOnExport?: boolean;
  /** Starting page number offset for `{{page}} / {{totalPages}}` tokens */
  startPageNumber?: number;
  /** Extracted native text spans from imported base PDF pages */
  nativeTextSpansByPage?: Record<string, IPdfNativeTextSpan[]>;
  /** Navigable PDF outline bookmark tree (`/Outlines`) */
  bookmarks?: IPdfBookmarkItem[];
  /** Automatic legal & archive Bates numbering configuration */
  batesConfig?: IPdfBatesConfig;
  [key: string]: unknown;
}

export type IPdfDocumentMetadata = IPdfUnitMetadata;

/**
 * Core Univer PDF Unit Snapshot Contract (`IPdfUnitData`).
 * Decouples immutable `document` & `sourceDocumentRef` baseline from `editState` & `resourceBindings`.
 */
export interface IPdfUnitData {
  schema: typeof UNIVER_PDF_SCHEMA;
  schemaVersion: typeof UNIVER_PDF_SCHEMA_VERSION;
  id: string;
  rev: number;
  name: string;
  locale?: LocaleType;
  sourceDocumentRef?: IPdfSourceDocumentRef;
  document: IPdfDocument;
  editState: IPdfDurableEditState;
  resourceBindings?: Record<string, IPdfResourceBinding>;
  metadata?: IPdfUnitMetadata;
}

export interface IPdfVersionSnapshot {
  id: string;
  unitId: string;
  label: string;
  createdAt: string;
  summary?: string;
  snapshot: IPdfUnitData;
}
