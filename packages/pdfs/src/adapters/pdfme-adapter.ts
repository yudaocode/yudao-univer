import { generateRandomId, Tools } from '@univerjs/core';
import { createDefaultPdfUnitData } from '../models/pdf-unit-model';
import {
  extractPdfTableThemeFromElement,
  formatPdfListLines,
  type IPdfDynamicFontSizeConfig,
  type IPdfListElement,
  type IPdfPage,
  type IPdfPageElement,
  type IPdfPolygonPoint,
  type IPdfRichTextSpan,
  type IPdfTableBorderWidths,
  type IPdfTableCellStyle,
  type IPdfTableColumn,
  type IPdfTableMerge,
  type IPdfTableTheme,
  type IPdfTableThemeOptions,
  type IPdfUnitData,
  isPdfListPresetOrdered,
  mmToPt,
  type PdfBarcodeFormat,
  type PdfDateTimeKind,
  PdfElementType,
  type PdfListPresetId,
  type PdfTableBorderStyle,
  type PdfTextOverflowMode,
  ptToMm,
  resolvePdfTableThemePreset,
  resolvePdfTableThemeStyle,
  resolvePolygonNormalizedPoints,
} from '../types/pdf-data';
import {
  getDefaultDateTimeFormat,
  isCircleMarkChecked,
  mayBeJson,
  parseSafeKeyValueRecord,
  visitTemplateVariables,
} from '../utils/pdf-schema-enhancements';

function extractVariablesFromTemplateText(text: string): string[] {
  const vars = new Set<string>();
  for (const match of visitTemplateVariables(text)) {
    vars.add(match.name);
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
  alignment?: 'left' | 'center' | 'right' | 'justify';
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
  staticSchema?: IPdfmeSchemaItem[];
}

export interface IPdfmeTemplate {
  basePdf: string | IPdfmeBlankPdf;
  schemas: IPdfmeSchemaItem[][];
}

function convertElementToPdfmeItem(
  el: IPdfPageElement,
  sampleData: Record<string, unknown>
): IPdfmeSchemaItem | null {
  if (!el || el.hidden) return null;
  if (el.type === PdfElementType.INK) return null;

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
    ...(el.transform.flipX || el.flipX ? { flipX: true } : {}),
    ...(el.transform.flipY || el.flipY ? { flipY: true } : {}),
    ...(el.colorType ? { colorType: el.colorType } : {}),
  };

  if (el.type === PdfElementType.TEXT) {
    const srcType = el.metadata?.pdfmeSourceType;
    if (srcType === 'dateTime' || srcType === 'date' || srcType === 'time') {
      base.type = srcType;
      base.content = el.content;
      base.format =
        typeof el.metadata?.dateFormat === 'string'
          ? el.metadata.dateFormat
          : srcType === 'date'
            ? 'yyyy/MM/dd'
            : srcType === 'time'
              ? 'HH:mm'
              : 'yyyy/MM/dd HH:mm';
      if (typeof el.metadata?.locale === 'string') {
        base.locale = el.metadata.locale;
      }
    } else if (
      srcType === 'multiVariableText' ||
      (el.richSpans && el.richSpans.length > 0) ||
      (el.variables && el.variables.length > 0) ||
      (el.requiredVariables && el.requiredVariables.length > 0)
    ) {
      base.type = 'multiVariableText';
      const joinedText = el.richSpans?.length ? el.richSpans.map((s) => s.text).join('') : el.content;
      const vars = el.variables?.length
        ? [...el.variables]
        : el.requiredVariables?.length
          ? [...el.requiredVariables]
          : extractVariablesFromTemplateText(joinedText);
      base.text = joinedText;
      base.variables = vars;
      base.content =
        typeof el.metadata?.multiVariableContentJson === 'string'
          ? el.metadata.multiVariableContentJson
          : JSON.stringify(
              Object.fromEntries(
                vars.map((v) => [
                  v,
                  sampleData[v] !== undefined && sampleData[v] !== null ? String(sampleData[v]) : '',
                ])
              )
            );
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
    if (el.style?.fontFamily) {
      base.fontName = el.style.fontFamily;
    }
    if (el.style?.fontWeight === 'bold') {
      base.fontWeight = 'bold';
      base.bold = true;
    }
    if (el.style?.italic) {
      base.italic = true;
    }
    if (el.style?.underline) {
      base.underline = true;
    }
    if (el.style?.strikethrough) {
      base.strikethrough = true;
    }
    if (el.style?.characterSpacing !== undefined) {
      base.characterSpacing = el.style.characterSpacing;
    }
    if (el.linkUrl) {
      base.linkUrl = el.linkUrl;
    }
    if (el.linkDest) {
      base.linkDest = el.linkDest;
    }
    if (el.textFormat) {
      base.textFormat = el.textFormat;
    }
    if (el.overflow) {
      base.overflow = el.overflow;
    }
    if (el.columns && el.columns > 1) {
      base.columns = el.columns;
      base.columnGapPt = el.columnGapPt ?? 12;
    }
    if (el.dynamicFontSize) {
      base.dynamicFontSize = {
        min: el.dynamicFontSize.min,
        max: el.dynamicFontSize.max,
        fit: el.dynamicFontSize.fit ?? 'vertical',
      };
    } else if (el.autoFitFontSize || el.overflow === 'shrink') {
      base.dynamicFontSize = {
        min: el.minFontSize ?? 6,
        max: el.style?.fontSize ?? 12,
        fit: 'vertical',
      };
    }
  } else if (el.type === PdfElementType.DATE_TIME) {
    base.type = el.dateKind;
    base.content = el.value ?? '';
    base.format = el.format || getDefaultDateTimeFormat(el.dateKind);
    if (el.locale) {
      base.locale = el.locale;
    }
    if (el.characterSpacing !== undefined) {
      base.characterSpacing = el.characterSpacing;
    }
    base.fontSize = el.fontSize ?? el.style?.fontSize ?? 11;
    base.fontColor = el.color ?? el.style?.color ?? '#1B1C1F';
    base.backgroundColor = el.backgroundColor ?? el.style?.backgroundColor ?? '';
    base.alignment = el.align ?? el.style?.textAlign ?? 'left';
    base.verticalAlignment = el.style?.verticalAlign ?? 'middle';
    base.lineHeight = el.style?.lineHeight ?? 1.4;
  } else if (el.type === PdfElementType.CIRCLE_MARK) {
    const checked = isCircleMarkChecked(el);
    base.type = 'circleMark';
    base.content = checked ? 'true' : 'false';
    base.checked = checked;
    base.strokeColor = el.strokeColor ?? '#1B1C1F';
    base.color = el.strokeColor ?? '#1B1C1F';
    base.strokeWidthMm = el.strokeWidthMm ?? 0.6;
    base.borderWidth = el.strokeWidthMm ?? 0.6;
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
    base.type = 'signature';
    base.content = el.signatureDataUri ?? '';
    if (el.label !== undefined) base.label = el.label;
    if (el.signerName !== undefined) base.signerName = el.signerName;
    if (el.signedAt !== undefined) base.signedAt = el.signedAt;
    if (el.reason !== undefined) base.reason = el.reason;
    base.fontSize = el.style?.fontSize ?? 10;
  } else if (el.type === PdfElementType.LIST) {
    const resolvedPreset = el.listPreset ?? el.presetId;
    base.type = 'text';
    base.univerElementType = PdfElementType.LIST;
    base.listType = el.listType;
    base.listItems = [...el.items];
    if (resolvedPreset) {
      base.listPreset = resolvedPreset;
      base.presetId = resolvedPreset;
    }
    if (el.startNumber !== undefined) {
      base.startNumber = el.startNumber;
    }
    if (el.itemLevels && el.itemLevels.length > 0) {
      base.itemLevels = [...el.itemLevels];
    }
    if (el.itemChecked && el.itemChecked.length > 0) {
      base.itemChecked = [...el.itemChecked];
    }
    if (el.overflow) {
      base.overflow = el.overflow;
    }
    if (el.metadata && Object.keys(el.metadata).length > 0) {
      base.univerMetadata = Tools.deepClone(el.metadata);
    }
    base.content = formatPdfListLines(el).join('\n');
    base.fontSize = el.style?.fontSize ?? 10;
    base.fontColor = el.style?.color ?? '#334155';
    if (el.style?.fontFamily) base.fontName = el.style.fontFamily;
    if (el.style?.backgroundColor) base.backgroundColor = el.style.backgroundColor;
    if (el.style?.lineHeight !== undefined) base.lineHeight = el.style.lineHeight;
    base.alignment = 'left';
  } else if (el.type === PdfElementType.STAMP) {
    base.type = 'text';
    base.content = `[${el.primaryText}]`;
    base.fontSize = 10;
    base.fontColor = el.color ?? '#dc2626';
    base.alignment = 'center';
  } else if (el.type === PdfElementType.IMAGE) {
    base.content = el.src ?? '';
    if (el.fit) base.fit = el.fit;
    if (el.objectPosition) base.objectPosition = el.objectPosition;
  } else if (el.type === PdfElementType.QRCODE) {
    base.type = 'qrcode';
    base.content = el.content;
    base.backgroundColor = el.backgroundColor ?? '#ffffff';
    base.fontColor = el.foregroundColor ?? '#111827';
  } else if (el.type === PdfElementType.BARCODE) {
    const rawFmt = (el.barcodeFormat ?? 'CODE128').toLowerCase().replace(/[\s_-]+/g, '');
    const pdfmeBarcodeTypeMap: Record<string, string> = {
      code128: 'code128',
      code39: 'code39',
      ean13: 'ean13',
      ean8: 'ean8',
      upc: 'upca',
      upca: 'upca',
      upce: 'upce',
      itf14: 'itf14',
      itf: 'itf14',
      nw7: 'nw7',
      codabar: 'nw7',
      japanpost: 'japanpost',
      gs1128: 'gs1code128',
      gs1code128: 'gs1code128',
      datamatrix: 'datamatrix',
      gs1datamatrix: 'gs1datamatrix',
      pdf417: 'pdf417',
      qrcode: 'qrcode',
    };
    base.type = pdfmeBarcodeTypeMap[rawFmt] ?? rawFmt;
    base.content = el.content;
    const barColor = el.barColor ?? el.foregroundColor;
    const textColor = el.textColor ?? el.foregroundColor;
    if (barColor) {
      base.barColor = barColor;
    }
    if (textColor) {
      base.textColor = textColor;
      base.fontColor = textColor;
    }
    if (el.backgroundColor) {
      base.backgroundColor = el.backgroundColor;
    }
    if (el.displayValue !== undefined) {
      base.includetext = el.displayValue;
    }
  } else if (el.type === PdfElementType.TABLE) {
    base.type = 'table';
    const totalRatio = el.columns.reduce((sum, c) => sum + (c.widthRatio || 1), 0) || 1;
    base.showHead = el.showHead !== false;
    base.head = el.columns.map((c) => c.header);
    base.headWidthPercentages = el.columns.map((c) => Math.round(((c.widthRatio || 1) / totalRatio) * 10000) / 100);
    base.content = JSON.stringify(el.rows ?? []);
    const defaultBwPt = el.borderWidth ?? 0.75;
    const bwMm = el.borderWidths
      ? {
          top: ptToMm(el.borderWidths.top),
          right: ptToMm(el.borderWidths.right),
          bottom: ptToMm(el.borderWidths.bottom),
          left: ptToMm(el.borderWidths.left),
        }
      : { top: ptToMm(defaultBwPt), right: ptToMm(defaultBwPt), bottom: ptToMm(defaultBwPt), left: ptToMm(defaultBwPt) };
    base.tableStyles = {
      borderWidth: ptToMm(defaultBwPt),
      borderColor: el.borderColor ?? '#cbd5e1',
      ...(el.borderStyle ? { borderStyle: el.borderStyle } : {}),
    };
    if (el.borderStyle) base.borderStyle = el.borderStyle;
    if (el.borderWidths) base.borderWidths = { ...el.borderWidths };
    if (el.merges?.length) base.merges = el.merges.map((m) => ({ ...m }));
    if (el.cellStyles && Object.keys(el.cellStyles).length > 0) {
      base.cellStyles = { ...el.cellStyles };
    }
    if (el.headerHeight !== undefined) base.headerHeight = el.headerHeight;
    if (el.rowHeight !== undefined) base.rowHeight = el.rowHeight;
    base.headStyles = {
      fontSize: el.headerStyle?.fontSize ?? 10,
      characterSpacing: el.headerStyle?.characterSpacing ?? 0,
      alignment: 'left',
      verticalAlignment: 'middle',
      lineHeight: 1,
      fontColor: el.headerStyle?.color ?? '#1f2329',
      borderColor: el.borderColor ?? '#cbd5e1',
      backgroundColor: el.headerStyle?.backgroundColor ?? '#f1f5f9',
      borderWidth: bwMm,
      padding: { top: 2, right: 3, bottom: 2, left: 3 },
    };
    base.bodyStyles = {
      fontSize: el.bodyStyle?.fontSize ?? 9.5,
      characterSpacing: el.bodyStyle?.characterSpacing ?? 0,
      alignment: 'left',
      verticalAlignment: 'middle',
      lineHeight: 1,
      fontColor: el.bodyStyle?.color ?? '#334155',
      borderColor: el.borderColor ?? '#cbd5e1',
      backgroundColor: el.bodyStyle?.backgroundColor ?? '#ffffff',
      alternateBackgroundColor: el.zebraStripeColor ?? el.stripedColor ?? '#f8fafc',
      borderWidth: bwMm,
      padding: { top: 2, right: 3, bottom: 2, left: 3 },
    };
    const extractedTheme = extractPdfTableThemeFromElement(el);
    if (extractedTheme.themeId !== null) {
      base.themeId = extractedTheme.themeId;
    }
    if (extractedTheme.hasExplicitTheme || el.themeOptions !== undefined) {
      base.themeOptions = { ...extractedTheme.themeOptions };
    }
    if (el.metadata && Object.keys(el.metadata).length > 0) {
      base.univerMetadata = Tools.deepClone(el.metadata);
    }
    if (el.avoidOrphanHeader !== undefined) base.avoidOrphanHeader = el.avoidOrphanHeader;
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

  return base;
}

/**
 * Optional adapter: converts Univer `IPdfUnitData` (pt, id-dictionary) -> `pdfme` Template (mm, 2D array).
 */
export function toPdfmeTemplate(unitData: IPdfUnitData): IPdfmeTemplate {
  const sampleData = unitData.metadata?.sampleData ?? {};
  const margins = unitData.document.margins;
  const paddingMm: [number, number, number, number] = margins
    ? [ptToMm(margins[0] || 0), ptToMm(margins[1] || 0), ptToMm(margins[2] || 0), ptToMm(margins[3] || 0)]
    : [0, 0, 0, 0];

  const staticElements =
    unitData.document.metadata?.staticSchemaElements ?? unitData.metadata?.staticSchemaElements;
  const staticSchema = Array.isArray(staticElements)
    ? staticElements
        .map((el) => convertElementToPdfmeItem(el, sampleData))
        .filter((item): item is IPdfmeSchemaItem => item !== null)
    : undefined;

  const basePdf: string | IPdfmeBlankPdf = unitData.sourceDocumentRef?.dataUri
    ? unitData.sourceDocumentRef.dataUri
    : {
        width: ptToMm(unitData.document.pageSize.width),
        height: ptToMm(unitData.document.pageSize.height),
        padding: paddingMm,
        ...(staticSchema && staticSchema.length > 0 ? { staticSchema } : {}),
      };

  const schemas: IPdfmeSchemaItem[][] = unitData.document.pageOrder.map((pageId) => {
    const map = unitData.editState.elementsByPage[pageId] ?? {};
    const order = unitData.editState.elementOrderByPage[pageId] ?? Object.keys(map);
    const items: IPdfmeSchemaItem[] = [];

    for (const id of order) {
      const converted = convertElementToPdfmeItem(map[id], sampleData);
      if (converted) items.push(converted);
    }

    return items;
  });

  return { basePdf, schemas };
}

function convertPdfmeItemToElement(
  item: IPdfmeSchemaItem,
  importedSampleData: Record<string, unknown>
): IPdfPageElement {
  const id = `el-${generateRandomId(6)}`;
  const transform = {
    left: mmToPt(item.position?.x ?? 0),
    top: mmToPt(item.position?.y ?? 0),
    width: mmToPt(item.width ?? 40),
    height: mmToPt(item.height ?? 10),
    angle: item.rotate ?? 0,
    ...(item.flipX ? { flipX: true } : {}),
    ...(item.flipY ? { flipY: true } : {}),
  };

  let element: IPdfPageElement;
  const t = (item.type || 'text').toLowerCase();

  if (t === 'image') {
    const rawFit = item.fit;
    const fit: 'contain' | 'cover' | 'fill' =
      rawFit === 'cover' || rawFit === 'fill' ? rawFit : 'contain';
    element = {
      id,
      type: PdfElementType.IMAGE,
      name: item.name,
      bindingField: item.name,
      src: item.content ?? '',
      fit,
      ...(typeof item.objectPosition === 'string' ? { objectPosition: item.objectPosition } : {}),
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
        t === 'nw7' ||
        t === 'codabar' ||
        t === 'nw-7' ||
        t === 'japanpost' ||
        t === 'japan-post' ||
        t === 'japan_post' ||
        t === 'gs1datamatrix' ||
        t === 'gs1_datamatrix' ||
        t === 'gs1-datamatrix' ||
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
          upce: 'upce',
          upc: 'UPC',
          itf14: 'ITF14',
          code39: 'CODE39',
          code128: 'CODE128',
          nw7: 'nw7',
          'nw-7': 'nw7',
          codabar: 'nw7',
          japanpost: 'japanpost',
          'japan-post': 'japanpost',
          japan_post: 'japanpost',
          gs1code128: 'GS1_128',
          'gs1-128': 'GS1_128',
          gs1_128: 'GS1_128',
          datamatrix: 'DATAMATRIX',
          'data-matrix': 'DATAMATRIX',
          data_matrix: 'DATAMATRIX',
          gs1datamatrix: 'gs1datamatrix',
          gs1_datamatrix: 'gs1datamatrix',
          'gs1-datamatrix': 'gs1datamatrix',
          pdf417: 'PDF417',
          'pdf-417': 'PDF417',
          pdf_417: 'PDF417',
        };
        const resolvedBarColor =
          typeof item.barColor === 'string'
            ? item.barColor
            : typeof item.foregroundColor === 'string'
              ? item.foregroundColor
              : typeof item.fontColor === 'string'
                ? item.fontColor
                : undefined;
        const resolvedTextColor =
          typeof item.textColor === 'string'
            ? item.textColor
            : typeof item.fontColor === 'string'
              ? item.fontColor
              : undefined;
        element = {
          id,
          type: PdfElementType.BARCODE,
          name: item.name,
          bindingField: item.name,
          content: item.content || '1234567890',
          barcodeFormat: fmtMap[t] ?? 'CODE128',
          displayValue: typeof item.includetext === 'boolean' ? item.includetext : true,
          ...(resolvedBarColor ? { foregroundColor: resolvedBarColor, barColor: resolvedBarColor } : {}),
          ...(resolvedTextColor ? { textColor: resolvedTextColor } : {}),
          ...(typeof item.backgroundColor === 'string' && item.backgroundColor
            ? { backgroundColor: item.backgroundColor }
            : {}),
          opacity: item.opacity ?? 1,
          transform,
        };
      } else if (t === 'circlemark' || t === 'circle_mark' || t === 'circle-mark') {
        const checked =
          typeof item.checked === 'boolean'
            ? item.checked
            : item.content === 'true' || item.content === '1';
        const swMm =
          typeof item.strokeWidthMm === 'number'
            ? item.strokeWidthMm
            : typeof item.borderWidth === 'number'
              ? item.borderWidth
              : 0.6;
        element = {
          id,
          type: PdfElementType.CIRCLE_MARK,
          name: item.name,
          fieldKey: item.name,
          bindingField: item.name,
          checked,
          content: checked ? 'true' : 'false',
          strokeColor: (item.strokeColor as string) ?? (item.color as string) ?? '#1B1C1F',
          strokeWidthMm: swMm,
          opacity: item.opacity ?? 1,
          transform,
        };
      } else if (t === 'signature') {
        const rawSigContent = typeof item.content === 'string' ? item.content : '';
        const isDataUri = rawSigContent.startsWith('data:image/');
        element = {
          id,
          type: PdfElementType.SIGNATURE,
          name: item.name,
          fieldKey: item.name,
          formFieldName: item.name,
          bindingField: item.name,
          label: typeof item.label === 'string' ? item.label : 'Authorized Signature',
          ...(typeof item.signerName === 'string'
            ? { signerName: item.signerName }
            : !isDataUri && rawSigContent
              ? { signerName: rawSigContent }
              : {}),
          ...(typeof item.signedAt === 'string' ? { signedAt: item.signedAt } : {}),
          ...(typeof item.reason === 'string' ? { reason: item.reason } : {}),
          ...(isDataUri
            ? { signatureDataUri: rawSigContent }
            : typeof item.signatureDataUri === 'string'
              ? { signatureDataUri: item.signatureDataUri }
              : {}),
          opacity: item.opacity ?? 1,
          style: {
            fontSize: item.fontSize ?? 10,
          },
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
        const tableStyles = item.tableStyles as
          | { borderWidth?: number; borderColor?: string; borderStyle?: PdfTableBorderStyle }
          | undefined;
        const headStyles = item.headStyles as
          | { fontSize?: number; fontColor?: string; backgroundColor?: string; characterSpacing?: number }
          | undefined;
        const bodyStyles = item.bodyStyles as
          | {
              fontSize?: number;
              fontColor?: string;
              backgroundColor?: string;
              alternateBackgroundColor?: string;
              characterSpacing?: number;
              borderColor?: string;
              borderWidth?: { top?: number; right?: number; bottom?: number; left?: number };
            }
          | undefined;
        const rawBorderStyle = item.borderStyle ?? tableStyles?.borderStyle;
        const borderStyle: PdfTableBorderStyle | undefined =
          rawBorderStyle === 'solid' || rawBorderStyle === 'dashed' || rawBorderStyle === 'dotted'
            ? rawBorderStyle
            : undefined;
        const savedBorderWidths = item.borderWidths as IPdfTableBorderWidths | undefined;
        const resolvedBorderWidths: IPdfTableBorderWidths | undefined =
          savedBorderWidths &&
          typeof savedBorderWidths.top === 'number' &&
          typeof savedBorderWidths.right === 'number' &&
          typeof savedBorderWidths.bottom === 'number' &&
          typeof savedBorderWidths.left === 'number'
            ? { ...savedBorderWidths }
            : bodyStyles?.borderWidth &&
                typeof bodyStyles.borderWidth.top === 'number' &&
                typeof bodyStyles.borderWidth.right === 'number' &&
                typeof bodyStyles.borderWidth.bottom === 'number' &&
                typeof bodyStyles.borderWidth.left === 'number'
              ? {
                  top: mmToPt(bodyStyles.borderWidth.top),
                  right: mmToPt(bodyStyles.borderWidth.right),
                  bottom: mmToPt(bodyStyles.borderWidth.bottom),
                  left: mmToPt(bodyStyles.borderWidth.left),
                }
              : undefined;
        const rawThemeId =
          typeof item.themeId === 'string'
            ? item.themeId
            : item.themeId === null
              ? null
              : undefined;
        const rawThemeOptions =
          item.themeOptions && typeof item.themeOptions === 'object'
            ? ({ ...(item.themeOptions as IPdfTableThemeOptions) } as IPdfTableThemeOptions)
            : undefined;
        const savedMeta =
          item.univerMetadata && typeof item.univerMetadata === 'object'
            ? Tools.deepClone(item.univerMetadata as Record<string, unknown>)
            : undefined;
        const preset = rawThemeId ? resolvePdfTableThemePreset(rawThemeId) : undefined;
        const resolvedStyle =
          rawThemeId !== undefined || rawThemeOptions !== undefined
            ? resolvePdfTableThemeStyle(rawThemeId ?? null, rawThemeOptions)
            : undefined;
        const rebuiltMetadata: Record<string, unknown> | undefined =
          savedMeta || rawThemeId !== undefined || rawThemeOptions !== undefined
            ? {
                ...(savedMeta ?? {}),
                ...(rawThemeId ? { themePresetId: rawThemeId } : {}),
                ...(rawThemeId !== undefined || rawThemeOptions !== undefined
                  ? {
                      themeMode: (savedMeta?.themeMode as string | undefined) ?? 'object',
                      tableTheme: {
                        styleId: rawThemeId ?? null,
                        options: resolvedStyle?.options ?? rawThemeOptions,
                      } satisfies IPdfTableTheme,
                    }
                  : {}),
                ...(preset ? { tableThemePreset: Tools.deepClone(preset) } : {}),
              }
            : undefined;
        element = {
          id,
          type: PdfElementType.TABLE,
          name: item.name,
          bindingField: item.name,
          ...(rawThemeId !== undefined ? { themeId: rawThemeId } : {}),
          ...(rawThemeOptions !== undefined
            ? { themeOptions: resolvedStyle?.options ?? rawThemeOptions }
            : {}),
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
          showHead: typeof item.showHead === 'boolean' ? item.showHead : true,
          headerHeight: typeof item.headerHeight === 'number' ? item.headerHeight : 24,
          rowHeight: typeof item.rowHeight === 'number' ? item.rowHeight : 22,
          borderColor:
            tableStyles?.borderColor ??
            bodyStyles?.borderColor ??
            resolvedStyle?.borderColor ??
            '#cbd5e1',
          borderWidth:
            typeof tableStyles?.borderWidth === 'number'
              ? mmToPt(tableStyles.borderWidth)
              : (resolvedStyle?.borderWidth ?? 1),
          ...(borderStyle ? { borderStyle } : {}),
          ...(resolvedBorderWidths ? { borderWidths: resolvedBorderWidths } : {}),
          ...(Array.isArray(item.merges) ? { merges: (item.merges as IPdfTableMerge[]).map((m) => ({ ...m })) } : {}),
          ...(item.cellStyles && typeof item.cellStyles === 'object'
            ? { cellStyles: { ...(item.cellStyles as Record<string, IPdfTableCellStyle>) } }
            : {}),
          ...(headStyles
            ? {
                headerStyle: {
                  fontSize: headStyles.fontSize ?? 10,
                  fontWeight: 'bold',
                  color: headStyles.fontColor ?? resolvedStyle?.headTextColor ?? '#1f2329',
                  backgroundColor:
                    headStyles.backgroundColor ?? resolvedStyle?.headBgColor ?? '#f1f5f9',
                  ...(typeof headStyles.characterSpacing === 'number'
                    ? { characterSpacing: headStyles.characterSpacing }
                    : {}),
                },
              }
            : {}),
          ...(bodyStyles
            ? {
                bodyStyle: {
                  fontSize: bodyStyles.fontSize ?? 9.5,
                  color: bodyStyles.fontColor ?? resolvedStyle?.bodyTextColor ?? '#334155',
                  ...(bodyStyles.backgroundColor ? { backgroundColor: bodyStyles.backgroundColor } : {}),
                  ...(typeof bodyStyles.characterSpacing === 'number'
                    ? { characterSpacing: bodyStyles.characterSpacing }
                    : {}),
                },
              }
            : {}),
          ...(bodyStyles?.alternateBackgroundColor
            ? {
                stripedColor: bodyStyles.alternateBackgroundColor,
                zebraStripeColor: bodyStyles.alternateBackgroundColor,
              }
            : {}),
          ...(typeof item.avoidOrphanHeader === 'boolean' ? { avoidOrphanHeader: item.avoidOrphanHeader } : {}),
          ...(typeof item.showPageSubtotal === 'boolean' ? { showPageSubtotal: item.showPageSubtotal } : {}),
          ...(typeof item.pageSubtotalLabel === 'string' ? { pageSubtotalLabel: item.pageSubtotalLabel } : {}),
          ...(typeof item.showGrandTotal === 'boolean' ? { showGrandTotal: item.showGrandTotal } : {}),
          ...(typeof item.grandTotalLabel === 'string' ? { grandTotalLabel: item.grandTotalLabel } : {}),
          ...(rebuiltMetadata ? { metadata: rebuiltMetadata } : {}),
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
        const dynFs = item.dynamicFontSize as
          | { min?: number; max?: number; fit?: 'horizontal' | 'vertical' }
          | undefined;
        const normalizedDynFs: IPdfDynamicFontSizeConfig | undefined = dynFs
          ? {
              min: typeof dynFs.min === 'number' ? dynFs.min : 6,
              max: typeof dynFs.max === 'number' ? dynFs.max : (item.fontSize ?? 12),
              fit: dynFs.fit === 'horizontal' ? 'horizontal' : 'vertical',
            }
          : undefined;
        const rawText = typeof item.text === 'string' ? item.text : (item.content ?? item.name ?? '');
        if (typeof item.text === 'string' && mayBeJson(item.content)) {
          const safeDefaults = parseSafeKeyValueRecord(item.content);
          for (const k of Object.keys(safeDefaults)) {
            importedSampleData[k] = safeDefaults[k];
          }
        }
        const vars = Array.isArray(item.variables)
          ? item.variables.map(String)
          : extractVariablesFromTemplateText(rawText);
        const rawOverflow = item.overflow;
        const overflow: PdfTextOverflowMode | undefined =
          rawOverflow === 'expand' || rawOverflow === 'shrink' || rawOverflow === 'clip'
            ? rawOverflow
            : dynFs
              ? 'shrink'
              : undefined;
        element = {
          id,
          type: PdfElementType.TEXT,
          name: item.name,
          fieldKey: item.name,
          bindingField: item.name,
          content: rawText,
          variables: vars,
          requiredVariables: vars,
          ...(overflow ? { overflow } : {}),
          ...(Array.isArray(item.richSpans) ? { richSpans: item.richSpans as IPdfRichTextSpan[] } : {}),
          ...(typeof item.columns === 'number' ? { columns: item.columns } : {}),
          ...(typeof item.columnGapPt === 'number' ? { columnGapPt: item.columnGapPt } : {}),
          ...(normalizedDynFs ? { dynamicFontSize: normalizedDynFs } : {}),
          ...(dynFs || overflow === 'shrink' ? { autoFitFontSize: true, minFontSize: dynFs?.min ?? 6 } : {}),
          ...(typeof item.linkUrl === 'string' ? { linkUrl: item.linkUrl } : {}),
          ...(typeof item.linkDest === 'string' ? { linkDest: item.linkDest } : {}),
          opacity: item.opacity ?? 1,
          metadata: {
            pdfmeSourceType: 'multiVariableText',
            ...(typeof item.text === 'string' && typeof item.content === 'string'
              ? { multiVariableContentJson: item.content }
              : {}),
          },
          style: {
            ...(typeof item.fontName === 'string' ? { fontFamily: item.fontName } : {}),
            fontSize: dynFs?.max ?? item.fontSize ?? 12,
            ...(item.fontWeight === 'bold' || item.bold === true ? { fontWeight: 'bold' as const } : {}),
            ...(item.italic === true ? { italic: true } : {}),
            ...(item.underline === true ? { underline: true } : {}),
            ...(item.strikethrough === true ? { strikethrough: true } : {}),
            ...(typeof item.characterSpacing === 'number' ? { characterSpacing: item.characterSpacing } : {}),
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
        const dateKind: PdfDateTimeKind = t === 'date' ? 'date' : t === 'time' ? 'time' : 'dateTime';
        const defaultDateFmt = getDefaultDateTimeFormat(dateKind);
        const dtAlign: 'left' | 'center' | 'right' =
          item.alignment === 'center' || item.alignment === 'right' ? item.alignment : 'left';
        element = {
          id,
          type: PdfElementType.DATE_TIME,
          name: item.name,
          fieldKey: item.name,
          bindingField: item.name,
          dateKind,
          format: typeof item.format === 'string' ? item.format : defaultDateFmt,
          value: item.content ?? '',
          fontSize: item.fontSize ?? 11,
          color: item.fontColor ?? '#1B1C1F',
          backgroundColor: item.backgroundColor || undefined,
          align: dtAlign,
          ...(typeof item.characterSpacing === 'number' ? { characterSpacing: item.characterSpacing } : {}),
          ...(typeof item.locale === 'string' ? { locale: item.locale } : {}),
          opacity: item.opacity ?? 1,
          style: {
            fontSize: item.fontSize ?? 11,
            color: item.fontColor ?? '#1B1C1F',
            backgroundColor: item.backgroundColor || undefined,
            textAlign: dtAlign,
            verticalAlign: item.verticalAlignment ?? 'middle',
            lineHeight: item.lineHeight ?? 1.4,
            padding: 4,
          },
          transform,
        };
      } else if (
        t === 'list' ||
        item.univerElementType === PdfElementType.LIST ||
        Array.isArray(item.listItems) ||
        typeof item.listPreset === 'string' ||
        typeof item.presetId === 'string'
      ) {
        const rawPreset = (
          typeof item.listPreset === 'string'
            ? item.listPreset
            : typeof item.presetId === 'string'
              ? item.presetId
              : undefined
        ) as PdfListPresetId | undefined;
        const rawListType = item.listType;
        const resolvedListType: IPdfListElement['listType'] =
          rawListType === 'ordered' ||
          rawListType === 'bullet' ||
          rawListType === 'check' ||
          rawListType === 'unordered'
            ? rawListType
            : isPdfListPresetOrdered(rawPreset)
              ? 'ordered'
              : rawPreset === 'checklist'
                ? 'check'
                : 'bullet';
        const items = Array.isArray(item.listItems)
          ? item.listItems.map((x) => String(x ?? ''))
          : typeof item.content === 'string' && item.content.length > 0
            ? item.content.split(/\r?\n/)
            : ['Item 1'];
        const itemLevels = Array.isArray(item.itemLevels)
          ? item.itemLevels.map((lv) => Math.max(0, Math.min(8, Math.floor(Number(lv) || 0))))
          : undefined;
        const itemChecked = Array.isArray(item.itemChecked)
          ? item.itemChecked.map((ck) => Boolean(ck))
          : undefined;
        const startNumber =
          typeof item.startNumber === 'number' && Number.isFinite(item.startNumber)
            ? Math.max(1, Math.floor(item.startNumber))
            : undefined;
        const savedMeta =
          item.univerMetadata && typeof item.univerMetadata === 'object'
            ? Tools.deepClone(item.univerMetadata as Record<string, unknown>)
            : undefined;
        element = {
          id,
          type: PdfElementType.LIST,
          name: item.name,
          bindingField: item.name,
          listType: resolvedListType,
          ...(rawPreset ? { presetId: rawPreset, listPreset: rawPreset } : {}),
          ...(startNumber !== undefined ? { startNumber } : {}),
          ...(itemLevels ? { itemLevels } : {}),
          ...(itemChecked ? { itemChecked } : {}),
          ...(item.overflow === 'clip' || item.overflow === 'expand'
            ? { overflow: item.overflow }
            : {}),
          items,
          opacity: item.opacity ?? 1,
          ...(savedMeta ? { metadata: savedMeta } : {}),
          style: {
            ...(typeof item.fontName === 'string' ? { fontFamily: item.fontName } : {}),
            fontSize: item.fontSize ?? 10,
            color: item.fontColor ?? '#334155',
            ...(item.backgroundColor ? { backgroundColor: item.backgroundColor } : {}),
            ...(typeof item.lineHeight === 'number' ? { lineHeight: item.lineHeight } : {}),
          },
          transform,
        };
      } else {
        const dynFs = item.dynamicFontSize as
          | { min?: number; max?: number; fit?: 'horizontal' | 'vertical' }
          | undefined;
        const normalizedDynFs: IPdfDynamicFontSizeConfig | undefined = dynFs
          ? {
              min: typeof dynFs.min === 'number' ? dynFs.min : 6,
              max: typeof dynFs.max === 'number' ? dynFs.max : (item.fontSize ?? 12),
              fit: dynFs.fit === 'horizontal' ? 'horizontal' : 'vertical',
            }
          : undefined;
        const rawOverflow = item.overflow;
        const overflow: PdfTextOverflowMode | undefined =
          rawOverflow === 'expand' || rawOverflow === 'shrink' || rawOverflow === 'clip'
            ? rawOverflow
            : dynFs
              ? 'shrink'
              : undefined;
        const rawTextFormat = item.textFormat;
        const textFormat: 'plain' | 'inline-markdown' | undefined =
          rawTextFormat === 'inline-markdown' || rawTextFormat === 'plain' ? rawTextFormat : undefined;
        element = {
          id,
          type: PdfElementType.TEXT,
          name: item.name,
          fieldKey: item.name,
          bindingField: item.name,
          content: item.content ?? item.name ?? '',
          ...(textFormat ? { textFormat } : {}),
          ...(overflow ? { overflow } : {}),
          ...(typeof item.columns === 'number' ? { columns: item.columns } : {}),
          ...(typeof item.columnGapPt === 'number' ? { columnGapPt: item.columnGapPt } : {}),
          ...(normalizedDynFs ? { dynamicFontSize: normalizedDynFs } : {}),
          ...(dynFs || overflow === 'shrink' ? { autoFitFontSize: true, minFontSize: dynFs?.min ?? 6 } : {}),
          ...(typeof item.linkUrl === 'string' ? { linkUrl: item.linkUrl } : {}),
          ...(typeof item.linkDest === 'string' ? { linkDest: item.linkDest } : {}),
          opacity: item.opacity ?? 1,
          style: {
            ...(typeof item.fontName === 'string' ? { fontFamily: item.fontName } : {}),
            fontSize: dynFs?.max ?? item.fontSize ?? 12,
            ...(item.fontWeight === 'bold' || item.bold === true ? { fontWeight: 'bold' as const } : {}),
            ...(item.italic === true ? { italic: true } : {}),
            ...(item.underline === true ? { underline: true } : {}),
            ...(item.strikethrough === true ? { strikethrough: true } : {}),
            ...(typeof item.characterSpacing === 'number' ? { characterSpacing: item.characterSpacing } : {}),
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

  if (item.colorType === 'cmyk' || item.colorType === 'rgb') {
    element.colorType = item.colorType;
  }
  if (item.flipX) element.flipX = true;
  if (item.flipY) element.flipY = true;
  return element;
}

/**
 * Optional adapter: imports a `pdfme` Template (mm, 2D array) into Univer `IPdfUnitData` (pt, id-dictionary).
 */
export function fromPdfmeTemplate(
  template: IPdfmeTemplate,
  options?: { id?: string; name?: string }
): IPdfUnitData {
  const isStringPdf = typeof template.basePdf === 'string';
  const blankPdf = !isStringPdf ? (template.basePdf as IPdfmeBlankPdf) : undefined;
  const pageSize =
    typeof template.basePdf === 'string'
      ? { width: 595.28, height: 841.89, preset: 'A4' as const }
      : {
          width: mmToPt(template.basePdf.width),
          height: mmToPt(template.basePdf.height),
          preset: 'CUSTOM' as const,
        };

  const margins: [number, number, number, number] | undefined =
    blankPdf && Array.isArray(blankPdf.padding) && blankPdf.padding.length === 4
      ? [
          mmToPt(Number(blankPdf.padding[0]) || 0),
          mmToPt(Number(blankPdf.padding[1]) || 0),
          mmToPt(Number(blankPdf.padding[2]) || 0),
          mmToPt(Number(blankPdf.padding[3]) || 0),
        ]
      : undefined;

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
      const element = convertPdfmeItemToElement(item, importedSampleData);
      elementsByPage[pageId][element.id] = element;
      elementOrderByPage[pageId].push(element.id);
    }
  }

  const staticSchemaElements =
    blankPdf && Array.isArray(blankPdf.staticSchema) && blankPdf.staticSchema.length > 0
      ? blankPdf.staticSchema.map((item) => convertPdfmeItemToElement(item, importedSampleData))
      : undefined;

  const unitMeta: Record<string, unknown> = {};
  if (Object.keys(importedSampleData).length > 0) {
    unitMeta.sampleData = importedSampleData;
  }
  if (staticSchemaElements && staticSchemaElements.length > 0) {
    unitMeta.staticSchemaElements = staticSchemaElements;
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
      ...(margins ? { margins } : {}),
      ...(staticSchemaElements && staticSchemaElements.length > 0
        ? { metadata: { staticSchemaElements } }
        : {}),
      pages,
      pageOrder,
    },
    editState: {
      elementsByPage,
      elementOrderByPage,
    },
    ...(Object.keys(unitMeta).length > 0 ? { metadata: unitMeta } : {}),
  });
}

export const exportToPdfmeTemplate = toPdfmeTemplate;
export const importFromPdfmeTemplate = fromPdfmeTemplate;
