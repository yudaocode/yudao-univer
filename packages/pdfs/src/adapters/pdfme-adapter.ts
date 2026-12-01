import { generateRandomId } from '@univerjs/core';
import { createDefaultPdfUnitData } from '../models/pdf-unit-model';
import {
  type IPdfPage,
  type IPdfPageElement,
  type IPdfPolygonPoint,
  type IPdfRichTextSpan,
  type IPdfTableColumn,
  type IPdfUnitData,
  mmToPt,
  type PdfBarcodeFormat,
  PdfElementType,
  ptToMm,
  resolvePolygonNormalizedPoints,
} from '../types/pdf-data';

function extractVariablesFromTemplateText(text: string): string[] {
  const vars = new Set<string>();
  const dollarOrHashRe = /(?:\$|#)\{\s*([a-zA-Z_][\w.]*)\s*\}/g;
  let m: RegExpExecArray | null;
  while ((m = dollarOrHashRe.exec(text)) !== null) {
    vars.add(m[1]);
  }
  const singleBraceRe = /(?<!\{|\$|#)\{\s*([a-zA-Z_][\w.]*)\s*\}(?!\})/g;
  while ((m = singleBraceRe.exec(text)) !== null) {
    const token = m[1];
    if (token !== 'page' && token !== 'totalPages') {
      vars.add(token);
    }
  }
  return Array.from(vars);
}

function buildPolygonSvg(
  points: IPdfPolygonPoint[],
  fillColor?: string,
  strokeColor?: string,
  strokeWidthPt?: number
): string {
  const ptsAttr = points.map((p) => `${Math.round(p.x * 1000) / 10},${Math.round(p.y * 1000) / 10}`).join(' ');
  const fill = fillColor || 'none';
  const stroke = strokeColor || '#2563eb';
  const sw = Math.max(0.5, strokeWidthPt ?? 1.5);
  return `<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg" data-pdf-shape="polygon"><polygon points="${ptsAttr}" fill="${fill}" stroke="${stroke}" stroke-width="${sw}"/></svg>`;
}

function parsePolygonPointsFromSvg(svg: string): IPdfPolygonPoint[] | undefined {
  const polyMatch = svg.match(/<polygon[^>]*\spoints=["']([^"']+)["']/i);
  if (!polyMatch) return undefined;
  const viewBoxMatch = svg.match(/viewBox=["']\s*([\d.-]+)\s+([\d.-]+)\s+([\d.]+)\s+([\d.]+)\s*["']/i);
  const vbW = viewBoxMatch ? Math.max(1, parseFloat(viewBoxMatch[3])) : 100;
  const vbH = viewBoxMatch ? Math.max(1, parseFloat(viewBoxMatch[4])) : 100;
  const pairs = polyMatch[1]
    .trim()
    .split(/[\s]+/)
    .map((pair) => pair.split(',').map(Number))
    .filter((xy) => xy.length >= 2 && Number.isFinite(xy[0]) && Number.isFinite(xy[1]));
  if (pairs.length < 3) return undefined;
  return pairs.map(([x, y]) => ({
    x: Math.round(Math.max(0, Math.min(1, x / vbW)) * 10000) / 10000,
    y: Math.round(Math.max(0, Math.min(1, y / vbH)) * 10000) / 10000,
  }));
}

export interface IPdfmeSchemaItem {
  name: string;
  type: string;
  position: { x: number; y: number };
  width: number;
  height: number;
  rotate?: number;
  opacity?: number;
  content?: string;
  fontSize?: number;
  fontColor?: string;
  backgroundColor?: string;
  alignment?: 'left' | 'center' | 'right';
  verticalAlignment?: 'top' | 'middle' | 'bottom';
  lineHeight?: number;
  head?: string[];
  headWidthPercentages?: number[];
  [key: string]: unknown;
}

export interface IPdfmeBlankPdf {
  width: number;
  height: number;
  padding: [number, number, number, number];
}

export interface IPdfmeTemplate {
  basePdf: string | IPdfmeBlankPdf;
  schemas: IPdfmeSchemaItem[][];
}

/**
 * Optional adapter: converts Univer `IPdfUnitData` (pt, id-dictionary) -> `pdfme` Template (mm, 2D array).
 */
export function toPdfmeTemplate(unitData: IPdfUnitData): IPdfmeTemplate {
  const basePdf: string | IPdfmeBlankPdf = unitData.sourceDocumentRef?.dataUri
    ? unitData.sourceDocumentRef.dataUri
    : {
        width: ptToMm(unitData.document.pageSize.width),
        height: ptToMm(unitData.document.pageSize.height),
        padding: [0, 0, 0, 0],
      };

  const schemas: IPdfmeSchemaItem[][] = unitData.document.pageOrder.map((pageId) => {
    const map = unitData.editState.elementsByPage[pageId] ?? {};
    const order = unitData.editState.elementOrderByPage[pageId] ?? Object.keys(map);
    const items: IPdfmeSchemaItem[] = [];

    for (const id of order) {
      const el = map[id];
      if (!el || el.hidden) continue;

      const base: IPdfmeSchemaItem = {
        name: el.bindingField || el.name || el.id,
        type: el.type === PdfElementType.BARCODE ? 'code128' : el.type,
        position: {
          x: ptToMm(el.transform.left),
          y: ptToMm(el.transform.top),
        },
        width: ptToMm(el.transform.width),
        height: ptToMm(el.transform.height),
        rotate: el.transform.angle ?? 0,
        opacity: el.opacity ?? 1,
      };

      if (el.type === PdfElementType.TEXT) {
        const srcDateType = el.metadata?.pdfmeSourceType;
        if (srcDateType === 'dateTime' || srcDateType === 'date' || srcDateType === 'time') {
          base.type = srcDateType;
          base.content = el.content;
          base.format =
            typeof el.metadata?.dateFormat === 'string'
              ? el.metadata.dateFormat
              : srcDateType === 'date'
                ? 'yyyy/MM/dd'
                : srcDateType === 'time'
                  ? 'HH:mm'
                  : 'yyyy/MM/dd HH:mm';
        } else if ((el.richSpans && el.richSpans.length > 0) || (el.requiredVariables && el.requiredVariables.length > 0)) {
          base.type = 'multiVariableText';
          const joinedText = el.richSpans?.length ? el.richSpans.map((s) => s.text).join('') : el.content;
          const vars = el.requiredVariables?.length
            ? [...el.requiredVariables]
            : extractVariablesFromTemplateText(joinedText);
          base.text = joinedText;
          base.variables = vars;
          base.content = JSON.stringify(Object.fromEntries(vars.map((v) => [v, ''])));
          if (el.richSpans?.length) {
            base.richSpans = el.richSpans;
          }
        } else {
          base.type = 'text';
          base.content = el.content;
        }
        base.fontSize = el.style?.fontSize ?? 12;
        base.fontColor = el.style?.color ?? '#1f2329';
        base.backgroundColor = el.style?.backgroundColor ?? '';
        base.alignment = el.style?.textAlign ?? 'left';
        base.verticalAlignment = el.style?.verticalAlign ?? 'middle';
        base.lineHeight = el.style?.lineHeight ?? 1.4;
        if (el.columns && el.columns > 1) {
          base.columns = el.columns;
          base.columnGapPt = el.columnGapPt ?? 12;
        }
        if (el.autoFitFontSize) {
          base.dynamicFontSize = {
            min: el.minFontSize ?? 6,
            max: el.style?.fontSize ?? 12,
            fit: 'vertical',
          };
        }
      } else if (el.type === PdfElementType.SVG) {
        base.type = 'svg';
        base.content = el.svgContent;
      } else if (el.type === PdfElementType.CHECKBOX) {
        base.type = 'checkbox';
        base.content = String(Boolean(el.checked));
        base.label = el.label;
      } else if (el.type === PdfElementType.RADIO_GROUP) {
        base.type = 'radioGroup';
        base.content = el.value;
        base.options = el.options;
      } else if (el.type === PdfElementType.SELECT) {
        base.type = 'select';
        base.content = el.value;
        base.options = el.options;
      } else if (el.type === PdfElementType.SIGNATURE) {
        base.type = 'text';
        base.content = el.signerName ? `Signed: ${el.signerName}` : (el.label ?? 'Signature');
        base.fontSize = el.style?.fontSize ?? 10;
      } else if (el.type === PdfElementType.LIST) {
        // Graceful fallback for pdfme (which lacks a native list plugin)
        base.type = 'text';
        base.content = el.items
          .map((it, idx) => `${el.listType === 'ordered' ? `${idx + 1}.` : '•'} ${it}`)
          .join('\n');
        base.fontSize = el.style?.fontSize ?? 10;
        base.fontColor = el.style?.color ?? '#334155';
        base.alignment = 'left';
      } else if (el.type === PdfElementType.STAMP) {
        // Graceful fallback for pdfme (which lacks a native official stamp plugin)
        base.type = 'text';
        base.content = `[${el.primaryText}]`;
        base.fontSize = 10;
        base.fontColor = el.color ?? '#dc2626';
        base.alignment = 'center';
      } else if (el.type === PdfElementType.INK) {
        // Skip vector ink strokes when converting to pdfme (unsupported in pdfme core schemas)
        continue;
      } else if (el.type === PdfElementType.IMAGE) {
        base.content = el.src ?? '';
      } else if (el.type === PdfElementType.QRCODE) {
        base.type = 'qrcode';
        base.content = el.content;
        base.backgroundColor = el.backgroundColor ?? '#ffffff';
        base.fontColor = el.foregroundColor ?? '#111827';
      } else if (el.type === PdfElementType.BARCODE) {
        const fmt = el.barcodeFormat ?? 'CODE128';
        const pdfmeBarcodeTypeMap: Record<PdfBarcodeFormat, string> = {
          CODE128: 'code128',
          CODE39: 'code39',
          EAN13: 'ean13',
          EAN8: 'ean8',
          UPC: 'upca',
          ITF14: 'itf14',
          GS1_128: 'gs1code128',
          DATAMATRIX: 'datamatrix',
          PDF417: 'pdf417',
        };
        base.type = pdfmeBarcodeTypeMap[fmt] ?? fmt.toLowerCase();
        base.content = el.content;
      } else if (el.type === PdfElementType.TABLE) {
        base.type = 'table';
        const totalRatio = el.columns.reduce((sum, c) => sum + (c.widthRatio || 1), 0) || 1;
        base.showHead = true;
        base.head = el.columns.map((c) => c.header);
        base.headWidthPercentages = el.columns.map((c) => Math.round(((c.widthRatio || 1) / totalRatio) * 10000) / 100);
        base.content = JSON.stringify(el.rows ?? []);
        base.tableStyles = {
          borderWidth: 0.3,
          borderColor: el.borderColor ?? '#cbd5e1',
        };
        base.headStyles = {
          fontSize: el.headerStyle?.fontSize ?? 10,
          characterSpacing: 0,
          alignment: 'left',
          verticalAlignment: 'middle',
          lineHeight: 1,
          fontColor: el.headerStyle?.color ?? '#1f2329',
          borderColor: el.borderColor ?? '#cbd5e1',
          backgroundColor: el.headerStyle?.backgroundColor ?? '#f1f5f9',
          borderWidth: { top: 0.3, right: 0.3, bottom: 0.3, left: 0.3 },
          padding: { top: 2, right: 3, bottom: 2, left: 3 },
        };
        base.bodyStyles = {
          fontSize: el.bodyStyle?.fontSize ?? 9.5,
          characterSpacing: 0,
          alignment: 'left',
          verticalAlignment: 'middle',
          lineHeight: 1,
          fontColor: el.bodyStyle?.color ?? '#334155',
          borderColor: el.borderColor ?? '#cbd5e1',
          backgroundColor: '#ffffff',
          alternateBackgroundColor: el.zebraStripeColor ?? el.stripedColor ?? '#f8fafc',
          borderWidth: { top: 0.3, right: 0.3, bottom: 0.3, left: 0.3 },
          padding: { top: 2, right: 3, bottom: 2, left: 3 },
        };
        if (el.showPageSubtotal !== undefined) base.showPageSubtotal = el.showPageSubtotal;
        if (el.pageSubtotalLabel) base.pageSubtotalLabel = el.pageSubtotalLabel;
        if (el.showGrandTotal !== undefined) base.showGrandTotal = el.showGrandTotal;
        if (el.grandTotalLabel) base.grandTotalLabel = el.grandTotalLabel;
        base.columnDefs = el.columns;
      } else if (el.type === PdfElementType.ELLIPSE) {
        base.type = 'ellipse';
        base.color = el.fillColor ?? '#eff6ff';
        base.borderColor = el.strokeColor ?? '#2563eb';
        base.borderWidth = ptToMm(el.strokeWidth ?? 1.5);
        if (el.dashArray?.length) base.dashArray = el.dashArray;
      } else if (el.type === PdfElementType.POLYGON) {
        const pts = resolvePolygonNormalizedPoints(el.points, el.sides, el.innerRadiusRatio);
        base.type = 'polygon';
        base.points = pts;
        if (el.sides !== undefined) base.sides = el.sides;
        if (el.innerRadiusRatio !== undefined) base.innerRadiusRatio = el.innerRadiusRatio;
        base.color = el.fillColor ?? '#eff6ff';
        base.borderColor = el.strokeColor ?? '#2563eb';
        base.borderWidth = ptToMm(el.strokeWidth ?? 1.5);
        if (el.dashArray?.length) base.dashArray = el.dashArray;
        base.content = buildPolygonSvg(pts, el.fillColor, el.strokeColor, el.strokeWidth);
      } else if (el.type === PdfElementType.LINE) {
        base.type = 'line';
        base.color = el.strokeColor ?? '#2563eb';
        base.borderColor = el.strokeColor ?? '#2563eb';
        base.borderWidth = ptToMm(el.strokeWidth ?? 1.5);
        if (el.startArrow) base.startArrow = true;
        if (el.endArrow) base.endArrow = true;
        if (el.dashArray?.length) base.dashArray = el.dashArray;
      } else if (el.type === PdfElementType.SHAPE) {
        base.type =
          el.shapeType === 'line'
            ? 'line'
            : el.shapeType === 'ellipse'
              ? 'ellipse'
              : 'rectangle';
        base.color = el.shapeType === 'highlight' ? (el.fillColor ?? '#fde047') : (el.fillColor ?? '#eff6ff');
        base.borderColor = el.strokeColor ?? '#3b82f6';
        base.borderWidth = el.shapeType === 'highlight' ? 0 : ptToMm(el.strokeWidth ?? 1);
        if (el.startArrow) base.startArrow = true;
        if (el.endArrow) base.endArrow = true;
        if (el.dashArray?.length) base.dashArray = el.dashArray;
      } else if (el.type === PdfElementType.ANNOTATION) {
        base.type = el.annotationType === 'underline' || el.annotationType === 'strikeout' ? 'line' : 'rectangle';
        base.color = el.color ?? '#facc15';
        base.borderColor = el.color ?? '#facc15';
        base.borderWidth = el.annotationType === 'highlight' ? 0 : ptToMm(1.2);
      } else if (el.type === PdfElementType.REDACTION) {
        base.type = 'rectangle';
        base.color = el.fillColor ?? '#000000';
        base.borderColor = el.fillColor ?? '#000000';
        base.borderWidth = 0;
      }

      items.push(base);
    }

    return items;
  });

  return { basePdf, schemas };
}

/**
 * Optional adapter: imports a `pdfme` Template (mm, 2D array) into Univer `IPdfUnitData` (pt, id-dictionary).
 */
export function fromPdfmeTemplate(
  template: IPdfmeTemplate,
  options?: { id?: string; name?: string }
): IPdfUnitData {
  const isStringPdf = typeof template.basePdf === 'string';
  const pageSize =
    typeof template.basePdf === 'string'
      ? { width: 595.28, height: 841.89, preset: 'A4' as const }
      : {
          width: mmToPt(template.basePdf.width),
          height: mmToPt(template.basePdf.height),
          preset: 'CUSTOM' as const,
        };

  const pageCount = Math.max(1, template.schemas?.length || 1);
  const pages: Record<string, IPdfPage> = {};
  const pageOrder: string[] = [];
  const elementsByPage: Record<string, Record<string, IPdfPageElement>> = {};
  const elementOrderByPage: Record<string, string[]> = {};
  const importedSampleData: Record<string, unknown> = {};

  for (let i = 0; i < pageCount; i++) {
    const pageId = `page-${generateRandomId(6)}`;
    pageOrder.push(pageId);
    pages[pageId] = {
      id: pageId,
      title: `Page ${i + 1}`,
      sourcePageNumber: isStringPdf ? i + 1 : undefined,
      backgroundColor: '#ffffff',
    };
    elementsByPage[pageId] = {};
    elementOrderByPage[pageId] = [];

    const rawItems = template.schemas[i] ?? [];
    for (const item of rawItems) {
      const id = `el-${generateRandomId(6)}`;
      const transform = {
        left: mmToPt(item.position?.x ?? 0),
        top: mmToPt(item.position?.y ?? 0),
        width: mmToPt(item.width ?? 40),
        height: mmToPt(item.height ?? 10),
        angle: item.rotate ?? 0,
      };

      let element: IPdfPageElement;
      const t = (item.type || 'text').toLowerCase();

      if (t === 'image') {
        element = {
          id,
          type: PdfElementType.IMAGE,
          name: item.name,
          bindingField: item.name,
          src: item.content ?? '',
          fit: 'contain',
          transform,
        };
      } else if (t === 'qrcode') {
        element = {
          id,
          type: PdfElementType.QRCODE,
          name: item.name,
          bindingField: item.name,
          content: item.content || item.name || 'https://univer.ai',
          foregroundColor: item.fontColor ?? '#111827',
          backgroundColor: item.backgroundColor ?? '#ffffff',
          transform,
        };
      } else if (
        t === 'gs1code128' ||
        t === 'gs1-128' ||
        t === 'gs1_128' ||
        t === 'datamatrix' ||
        t === 'data-matrix' ||
        t === 'data_matrix' ||
        t === 'pdf417' ||
        t === 'pdf-417' ||
        t === 'pdf_417' ||
        t.includes('code') ||
        t.includes('ean') ||
        t.includes('upc') ||
        t.includes('itf') ||
        t === 'barcode'
      ) {
        const fmtMap: Record<string, PdfBarcodeFormat> = {
          ean13: 'EAN13',
          ean8: 'EAN8',
          upca: 'UPC',
          upce: 'UPC',
          upc: 'UPC',
          itf14: 'ITF14',
          code39: 'CODE39',
          code128: 'CODE128',
          gs1code128: 'GS1_128',
          'gs1-128': 'GS1_128',
          gs1_128: 'GS1_128',
          datamatrix: 'DATAMATRIX',
          'data-matrix': 'DATAMATRIX',
          data_matrix: 'DATAMATRIX',
          pdf417: 'PDF417',
          'pdf-417': 'PDF417',
          pdf_417: 'PDF417',
        };
        element = {
          id,
          type: PdfElementType.BARCODE,
          name: item.name,
          bindingField: item.name,
          content: item.content || '1234567890',
          barcodeFormat: fmtMap[t] ?? 'CODE128',
          displayValue: true,
          transform,
        };
      } else if (
        t === 'polygon' ||
        (t === 'svg' &&
          typeof item.content === 'string' &&
          (item.content.includes('data-pdf-shape="polygon"') || Array.isArray(item.points)))
      ) {
        const parsedSvgPts = typeof item.content === 'string' ? parsePolygonPointsFromSvg(item.content) : undefined;
        const rawPts = Array.isArray(item.points) ? (item.points as IPdfPolygonPoint[]) : parsedSvgPts;
        const sides = typeof item.sides === 'number' ? item.sides : undefined;
        const innerRadiusRatio = typeof item.innerRadiusRatio === 'number' ? item.innerRadiusRatio : undefined;
        element = {
          id,
          type: PdfElementType.POLYGON,
          name: item.name,
          points: resolvePolygonNormalizedPoints(rawPts, sides, innerRadiusRatio),
          ...(sides !== undefined ? { sides } : {}),
          ...(innerRadiusRatio !== undefined ? { innerRadiusRatio } : {}),
          fillColor: (item.color as string) ?? '#eff6ff',
          strokeColor: (item.borderColor as string) ?? '#2563eb',
          strokeWidth: item.borderWidth !== undefined ? mmToPt(Number(item.borderWidth)) : 1.5,
          ...(Array.isArray(item.dashArray) ? { dashArray: item.dashArray as number[] } : {}),
          transform,
        };
      } else if (t === 'svg') {
        element = {
          id,
          type: PdfElementType.SVG,
          name: item.name,
          svgContent: item.content || '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/></svg>',
          transform,
        };
      } else if (t === 'checkbox') {
        element = {
          id,
          type: PdfElementType.CHECKBOX,
          name: item.name,
          fieldKey: item.name,
          bindingField: item.name,
          label: String(item.label ?? item.name ?? '勾选项'),
          checked: item.content === 'true' || Boolean(item.checked),
          transform,
        };
      } else if (t === 'radiogroup' || t === 'radio') {
        const opts = Array.isArray(item.options) ? (item.options as string[]) : ['选项 A', '选项 B'];
        element = {
          id,
          type: PdfElementType.RADIO_GROUP,
          name: item.name,
          fieldKey: item.name,
          bindingField: item.name,
          options: opts,
          value: item.content || opts[0] || '',
          transform,
        };
      } else if (t === 'select') {
        const opts = Array.isArray(item.options) ? (item.options as string[]) : ['选项 1', '选项 2'];
        element = {
          id,
          type: PdfElementType.SELECT,
          name: item.name,
          fieldKey: item.name,
          bindingField: item.name,
          options: opts,
          value: item.content || opts[0] || '',
          transform,
        };
      } else if (t === 'table') {
        const heads = item.head ?? ['Column 1', 'Column 2'];
        const widths = item.headWidthPercentages ?? heads.map(() => 100 / heads.length);
        let parsedRows: string[][] = [];
        if (typeof item.content === 'string') {
          try {
            parsedRows = JSON.parse(item.content);
          } catch {
            parsedRows = [];
          }
        }
        const savedColDefs = Array.isArray(item.columnDefs) ? (item.columnDefs as IPdfTableColumn[]) : undefined;
        const bodyStyles = item.bodyStyles as { alternateBackgroundColor?: string } | undefined;
        element = {
          id,
          type: PdfElementType.TABLE,
          name: item.name,
          bindingField: item.name,
          columns:
            savedColDefs && savedColDefs.length === heads.length
              ? savedColDefs
              : heads.map((h, idx) => ({
                  id: `col-${idx + 1}`,
                  header: h,
                  field: `col${idx + 1}`,
                  widthRatio: widths[idx] ?? 1,
                  align: 'left',
                })),
          rows: parsedRows,
          headerHeight: 24,
          rowHeight: 22,
          borderColor: '#cbd5e1',
          borderWidth: 1,
          ...(bodyStyles?.alternateBackgroundColor
            ? {
                stripedColor: bodyStyles.alternateBackgroundColor,
                zebraStripeColor: bodyStyles.alternateBackgroundColor,
              }
            : {}),
          ...(typeof item.showPageSubtotal === 'boolean' ? { showPageSubtotal: item.showPageSubtotal } : {}),
          ...(typeof item.pageSubtotalLabel === 'string' ? { pageSubtotalLabel: item.pageSubtotalLabel } : {}),
          ...(typeof item.showGrandTotal === 'boolean' ? { showGrandTotal: item.showGrandTotal } : {}),
          ...(typeof item.grandTotalLabel === 'string' ? { grandTotalLabel: item.grandTotalLabel } : {}),
          transform,
        };
      } else if (t === 'ellipse') {
        element = {
          id,
          type: PdfElementType.ELLIPSE,
          name: item.name,
          fillColor: (item.color as string) ?? '#eff6ff',
          strokeColor: (item.borderColor as string) ?? '#2563eb',
          strokeWidth: item.borderWidth !== undefined ? mmToPt(Number(item.borderWidth)) : 1.5,
          ...(Array.isArray(item.dashArray) ? { dashArray: item.dashArray as number[] } : {}),
          transform,
        };
      } else if (t === 'line') {
        element = {
          id,
          type: PdfElementType.LINE,
          name: item.name,
          strokeColor: (item.color as string) ?? (item.borderColor as string) ?? '#2563eb',
          strokeWidth: item.borderWidth !== undefined ? mmToPt(Number(item.borderWidth)) : 1.5,
          ...(item.startArrow ? { startArrow: true } : {}),
          ...(item.endArrow ? { endArrow: true } : {}),
          ...(Array.isArray(item.dashArray) ? { dashArray: item.dashArray as number[] } : {}),
          transform,
        };
      } else if (t === 'rectangle') {
        element = {
          id,
          type: PdfElementType.SHAPE,
          name: item.name,
          shapeType: 'rect',
          fillColor: (item.color as string) ?? '#eff6ff',
          strokeColor: (item.borderColor as string) ?? '#3b82f6',
          strokeWidth: item.borderWidth ? mmToPt(Number(item.borderWidth)) : 1,
          transform,
        };
      } else if (t === 'multivariabletext') {
        const dynFs = item.dynamicFontSize as { min?: number; max?: number } | undefined;
        const rawText = typeof item.text === 'string' ? item.text : (item.content ?? item.name ?? '');
        if (typeof item.text === 'string' && typeof item.content === 'string') {
          try {
            const parsedDefaults = JSON.parse(item.content);
            if (parsedDefaults && typeof parsedDefaults === 'object' && !Array.isArray(parsedDefaults)) {
              Object.assign(importedSampleData, parsedDefaults);
            }
          } catch {
            // Non-JSON content string
          }
        }
        const vars = Array.isArray(item.variables)
          ? item.variables.map(String)
          : extractVariablesFromTemplateText(rawText);
        element = {
          id,
          type: PdfElementType.TEXT,
          name: item.name,
          fieldKey: item.name,
          bindingField: item.name,
          content: rawText,
          requiredVariables: vars,
          ...(Array.isArray(item.richSpans) ? { richSpans: item.richSpans as IPdfRichTextSpan[] } : {}),
          ...(typeof item.columns === 'number' ? { columns: item.columns } : {}),
          ...(typeof item.columnGapPt === 'number' ? { columnGapPt: item.columnGapPt } : {}),
          ...(dynFs ? { autoFitFontSize: true, minFontSize: dynFs.min ?? 6 } : {}),
          style: {
            fontSize: dynFs?.max ?? item.fontSize ?? 12,
            color: item.fontColor ?? '#1f2329',
            backgroundColor: item.backgroundColor || undefined,
            textAlign: item.alignment ?? 'left',
            verticalAlign: item.verticalAlignment ?? 'middle',
            lineHeight: item.lineHeight ?? 1.4,
            padding: 4,
          },
          transform,
        };
      } else if (t === 'datetime' || t === 'date' || t === 'time') {
        const canonicalDateType = t === 'datetime' ? 'dateTime' : t;
        const defaultDateFmt =
          t === 'date' ? 'yyyy/MM/dd' : t === 'time' ? 'HH:mm' : 'yyyy/MM/dd HH:mm';
        element = {
          id,
          type: PdfElementType.TEXT,
          name: item.name,
          fieldKey: item.name,
          bindingField: item.name,
          content: item.content ?? '',
          metadata: {
            pdfmeSourceType: canonicalDateType,
            dateFormat: typeof item.format === 'string' ? item.format : defaultDateFmt,
          },
          style: {
            fontSize: item.fontSize ?? 11,
            color: item.fontColor ?? '#1f2329',
            backgroundColor: item.backgroundColor || undefined,
            textAlign: item.alignment ?? 'left',
            verticalAlign: item.verticalAlignment ?? 'middle',
            lineHeight: item.lineHeight ?? 1.4,
            padding: 4,
          },
          transform,
        };
      } else {
        const dynFs = item.dynamicFontSize as { min?: number; max?: number } | undefined;
        element = {
          id,
          type: PdfElementType.TEXT,
          name: item.name,
          fieldKey: item.name,
          bindingField: item.name,
          content: item.content ?? item.name ?? '',
          ...(typeof item.columns === 'number' ? { columns: item.columns } : {}),
          ...(typeof item.columnGapPt === 'number' ? { columnGapPt: item.columnGapPt } : {}),
          ...(dynFs ? { autoFitFontSize: true, minFontSize: dynFs.min ?? 6 } : {}),
          style: {
            fontSize: dynFs?.max ?? item.fontSize ?? 12,
            color: item.fontColor ?? '#1f2329',
            backgroundColor: item.backgroundColor || undefined,
            textAlign: item.alignment ?? 'left',
            verticalAlign: item.verticalAlignment ?? 'middle',
            lineHeight: item.lineHeight ?? 1.4,
            padding: 4,
          },
          transform,
        };
      }

      elementsByPage[pageId][id] = element;
      elementOrderByPage[pageId].push(id);
    }
  }

  return createDefaultPdfUnitData({
    id: options?.id,
    name: options?.name ?? 'Imported Template',
    sourceDocumentRef: isStringPdf
      ? {
          id: `src-${generateRandomId(6)}`,
          mimeType: 'application/pdf',
          dataUri: template.basePdf as string,
          pageCount,
        }
      : undefined,
    document: {
      pageSize,
      pages,
      pageOrder,
    },
    editState: {
      elementsByPage,
      elementOrderByPage,
    },
    ...(Object.keys(importedSampleData).length > 0
      ? { metadata: { sampleData: importedSampleData } }
      : {}),
  });
}
