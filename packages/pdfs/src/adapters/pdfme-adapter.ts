import { generateRandomId } from '@univerjs/core';
import { createDefaultPdfUnitData } from '../models/pdf-unit-model';
import {
  type IPdfPage,
  type IPdfPageElement,
  type IPdfUnitData,
  mmToPt,
  type PdfBarcodeFormat,
  PdfElementType,
  ptToMm,
} from '../types/pdf-data';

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
        base.type = 'text';
        base.content = el.content;
        base.fontSize = el.style?.fontSize ?? 12;
        base.fontColor = el.style?.color ?? '#1f2329';
        base.backgroundColor = el.style?.backgroundColor ?? '';
        base.alignment = el.style?.textAlign ?? 'left';
        base.verticalAlignment = el.style?.verticalAlign ?? 'middle';
        base.lineHeight = el.style?.lineHeight ?? 1.4;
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
          alternateBackgroundColor: el.stripedColor ?? '#f8fafc',
          borderWidth: { top: 0.3, right: 0.3, bottom: 0.3, left: 0.3 },
          padding: { top: 2, right: 3, bottom: 2, left: 3 },
        };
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
        element = {
          id,
          type: PdfElementType.TABLE,
          name: item.name,
          bindingField: item.name,
          columns: heads.map((h, idx) => ({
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
          transform,
        };
      } else if (t === 'rectangle' || t === 'line' || t === 'ellipse') {
        element = {
          id,
          type: PdfElementType.SHAPE,
          name: item.name,
          shapeType: t === 'line' ? 'line' : t === 'ellipse' ? 'ellipse' : 'rect',
          fillColor: (item.color as string) ?? '#eff6ff',
          strokeColor: (item.borderColor as string) ?? '#3b82f6',
          strokeWidth: item.borderWidth ? mmToPt(Number(item.borderWidth)) : 1,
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
  });
}
