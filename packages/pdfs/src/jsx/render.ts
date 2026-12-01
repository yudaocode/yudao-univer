import {
  type IPdfmeBlankPdf,
  type IPdfmeSchemaItem,
  type IPdfmeTemplate,
  toPdfmeTemplate,
} from '../adapters/pdfme-adapter';
import { detectCJKInPdfInputs, detectCJKInPdfTemplate, resolvePageSizeMm } from '../diagnostics/pdf-template-doctor';
import { exportPdfBytes } from '../exporter/pdf-exporter';
import { createDefaultPdfUnitData } from '../models/pdf-unit-model';
import {
  type IPdfPageElement,
  type IPdfRichTextSpan,
  type IPdfTableColumn,
  type IPdfUnitData,
  mmToPt,
  PdfElementType,
  ptToMm,
} from '../types/pdf-data';
import { visitTemplateVariables, wrapPdfTextLines } from '../utils/pdf-schema-enhancements';
import {
  extractJsxTextContent,
  flattenJsxChildrenToNodes,
  isPdfJsxNode,
  resolvePaddingMm,
} from './node';
import type {
  IExportJsxToPdfOptions,
  IJsxAbsoluteProps,
  IJsxBarcodeProps,
  IJsxContainerStyleProps,
  IJsxDocumentProps,
  IJsxHeaderFooterProps,
  IJsxImageProps,
  IJsxLineProps,
  IJsxListProps,
  IJsxMultiVariableTextProps,
  IJsxPageProps,
  IJsxQrCodeProps,
  IJsxRowProps,
  IJsxShapeProps,
  IJsxSpacerProps,
  IJsxStackProps,
  IJsxStaticProps,
  IJsxSvgProps,
  IJsxTableProps,
  IJsxTextProps,
  IPdfJsxNode,
  IRenderJsxOptions,
  PdfJsxComponent,
} from './types';

function round2(v: number): number {
  return Math.round(v * 100) / 100;
}

interface IPageBuffer {
  id: string;
  title: string;
  widthPt: number;
  heightPt: number;
  backgroundColor: string;
  elements: IPdfPageElement[];
}

interface IOpenContainerFrame {
  props: IJsxContainerStyleProps;
  boxLeftMm: number;
  boxWidthMm: number;
  contentLeftMm: number;
  contentWidthMm: number;
  padTopMm: number;
  padBottomMm: number;
  sliceStartYMm: number;
  slicePageIndex: number;
  insertIndexOnPage: number;
  hasContentInSlice: boolean;
}

function measureLeafHeightMm(node: IPdfJsxNode, availWidthMm: number): number {
  const kind = node.kind;
  const p = node.props ?? {};

  if (kind === 'PageBreak') return 0;

  if (kind === 'Spacer') {
    const sp = p as IJsxSpacerProps;
    return Math.max(0, sp.height ?? sp.size ?? 4);
  }

  if (kind === 'Line') {
    const lp = p as IJsxLineProps;
    if (typeof lp.height === 'number' && lp.height > 0) return lp.height;
    const swPt = lp.strokeWidth ?? lp.thickness ?? 1;
    return Math.max(1.2, ptToMm(swPt) + 1.5);
  }

  if (kind === 'Rectangle' || kind === 'Ellipse') {
    const sp = p as IJsxShapeProps;
    return Math.max(2, sp.height ?? 16);
  }

  if (kind === 'Image') {
    const ip = p as IJsxImageProps;
    return Math.max(4, ip.height ?? Math.min(availWidthMm * 0.6, 48));
  }

  if (kind === 'Svg') {
    const sp = p as IJsxSvgProps;
    return Math.max(4, sp.height ?? 24);
  }

  if (kind === 'QrCode') {
    const qp = p as IJsxQrCodeProps;
    return Math.max(6, qp.height ?? qp.size ?? qp.width ?? 24);
  }

  if (kind === 'Barcode') {
    const bp = p as IJsxBarcodeProps;
    return Math.max(6, bp.height ?? 16);
  }

  if (kind === 'Text' || kind === 'MultiVariableText') {
    const tp = p as IJsxTextProps;
    if (typeof tp.height === 'number' && tp.height > 0) return tp.height;
    const rawText = tp.content ?? extractJsxTextContent(tp.children, '');
    const fsPt = tp.fontSize ?? 11;
    const lh = tp.lineHeight ?? 1.4;
    const padMm = tp.padding ?? 1;
    const effWidthMm = Math.max(4, (tp.width ?? availWidthMm) - padMm * 2);
    const bold = Boolean(tp.bold || tp.fontWeight === 'bold');
    const lines = wrapPdfTextLines(rawText || ' ', mmToPt(effWidthMm), fsPt, bold);
    return round2(Math.max(ptToMm(fsPt * lh), lines.length * ptToMm(fsPt * lh) + padMm * 2));
  }

  if (kind === 'List') {
    const lp = p as IJsxListProps;
    if (typeof lp.height === 'number' && lp.height > 0) return lp.height;
    const items = extractListStrings(lp);
    const fsPt = lp.fontSize ?? 10.5;
    const lh = lp.lineHeight ?? 1.42;
    const effW = Math.max(8, (lp.width ?? availWidthMm) - 6);
    const lineCount = Math.max(
      1,
      items.reduce((sum, item) => sum + wrapPdfTextLines(item, mmToPt(effW), fsPt, false).length, 0)
    );
    return round2(lineCount * ptToMm(fsPt * lh) + 2);
  }

  if (kind === 'Table') {
    const tp = p as IJsxTableProps;
    if (typeof tp.height === 'number' && tp.height > 0) return tp.height;
    const headerH = tp.headerHeight ?? 26;
    const rowH = tp.rowHeight ?? 22;
    const rowCount = Math.max(1, tp.rows?.length ?? 1);
    return round2(ptToMm(headerH + rowCount * rowH) + 1);
  }

  if (kind === 'Stack' || kind === 'Box' || kind === 'Header' || kind === 'Footer') {
    const cp = p as IJsxStackProps;
    if (typeof cp.height === 'number' && cp.height > 0) return cp.height;
    const [pt, pr, pb, pl] = resolvePaddingMm(cp.padding, 0);
    const innerW = Math.max(4, (cp.width ?? availWidthMm) - pl - pr);
    const gap = Math.max(0, cp.gap ?? 0);
    const kids = flattenJsxChildrenToNodes(cp.children).filter((k) => k.kind !== 'PageBreak');
    const childrenH = kids.reduce(
      (sum, k, idx) => sum + measureLeafHeightMm(k, innerW) + (idx > 0 ? gap : 0),
      0
    );
    return round2(Math.max(cp.minHeight ?? 0, pt + pb + childrenH));
  }

  if (kind === 'Row') {
    const rp = p as IJsxRowProps;
    if (typeof rp.height === 'number' && rp.height > 0) return rp.height;
    const [pt, pr, pb, pl] = resolvePaddingMm(rp.padding, 0);
    const innerW = Math.max(4, (rp.width ?? availWidthMm) - pl - pr);
    const kids = flattenJsxChildrenToNodes(rp.children).filter((k) => k.kind !== 'PageBreak');
    const widths = computeRowChildWidthsMm(kids, innerW, Math.max(0, rp.gap ?? 0));
    let maxChildH = 0;
    kids.forEach((k, idx) => {
      const h = measureLeafHeightMm(k, widths[idx]);
      if (h > maxChildH) maxChildH = h;
    });
    return round2(Math.max(rp.minHeight ?? 0, pt + pb + maxChildH));
  }

  return 8;
}

function computeRowChildWidthsMm(
  children: IPdfJsxNode[],
  innerWidthMm: number,
  gapMm: number
): number[] {
  if (children.length === 0) return [];
  const totalGap = gapMm * Math.max(0, children.length - 1);
  const usable = Math.max(4, innerWidthMm - totalGap);

  let fixedSum = 0;
  let flexSum = 0;
  const specs = children.map((child) => {
    const p = child.props ?? {};
    if (child.kind === 'Spacer') {
      const sp = p as IJsxSpacerProps;
      if (typeof sp.width === 'number') {
        fixedSum += sp.width;
        return { fixed: sp.width, flex: 0 };
      }
      if (typeof sp.size === 'number' && sp.flex === undefined) {
        fixedSum += sp.size;
        return { fixed: sp.size, flex: 0 };
      }
      const fl = sp.flex ?? 1;
      flexSum += fl;
      return { fixed: null, flex: fl };
    }
    if (typeof p.width === 'number' && p.width > 0) {
      fixedSum += p.width;
      return { fixed: p.width, flex: 0 };
    }
    const fl = typeof p.flex === 'number' && p.flex > 0 ? p.flex : 1;
    flexSum += fl;
    return { fixed: null, flex: fl };
  });

  const remaining = Math.max(0, usable - fixedSum);
  return specs.map((s) => {
    if (s.fixed !== null) return round2(s.fixed);
    if (flexSum <= 0) return round2(remaining / Math.max(1, children.length));
    return round2((remaining * s.flex) / flexSum);
  });
}

function extractListStrings(lp: IJsxListProps): string[] {
  if (Array.isArray(lp.items) && lp.items.length > 0) {
    return lp.items.map(String);
  }
  const childNodes = flattenJsxChildrenToNodes(lp.children);
  return childNodes
    .map((n) => extractJsxTextContent(n.props?.children ?? n.props?.content, ''))
    .filter((s) => s.length > 0);
}

function containerNeedsBoxShape(props: IJsxContainerStyleProps): boolean {
  const hasBg = Boolean(props.backgroundColor && props.backgroundColor !== 'transparent');
  const hasBorder = Boolean(
    props.borderColor &&
      props.borderColor !== 'transparent' &&
      (props.borderWidth === undefined || props.borderWidth > 0)
  );
  return hasBg || hasBorder;
}

function buildContainerBoxShape(
  id: string,
  props: IJsxContainerStyleProps,
  xMm: number,
  yMm: number,
  wMm: number,
  hMm: number
): IPdfPageElement {
  const hasBorderColor = Boolean(props.borderColor && props.borderColor !== 'transparent');
  return {
    id,
    type: PdfElementType.SHAPE,
    name: props.name || id,
    shapeType: 'rect',
    fillColor: props.backgroundColor,
    strokeColor: props.borderColor,
    strokeWidth: hasBorderColor ? (props.borderWidth ?? 1) : 0,
    dashArray: props.borderDashArray,
    opacity: props.opacity ?? 1,
    transform: {
      left: mmToPt(xMm),
      top: mmToPt(yMm),
      width: mmToPt(Math.max(0.5, wMm)),
      height: mmToPt(Math.max(0.5, hMm)),
    },
  };
}

function normalizeRootToDocumentAndPages(
  input: IPdfJsxNode | PdfJsxComponent,
  options?: IRenderJsxOptions
): { docProps: IJsxDocumentProps; pageNodes: IPdfJsxNode<IJsxPageProps>[] } {
  const rootNode = typeof input === 'function' ? input({}) : input;
  if (!rootNode || !isPdfJsxNode(rootNode)) {
    throw new Error('[UniverPdfs JSX] Root argument must be a valid JSX element or component.');
  }

  if (rootNode.kind === 'Document') {
    const docProps = (rootNode.props ?? {}) as IJsxDocumentProps;
    const kids = flattenJsxChildrenToNodes(docProps.children);
    const pages: IPdfJsxNode<IJsxPageProps>[] = [];
    const looseKids: IPdfJsxNode[] = [];
    for (const k of kids) {
      if (k.kind === 'Page') {
        pages.push(k as IPdfJsxNode<IJsxPageProps>);
      } else {
        looseKids.push(k);
      }
    }
    if (looseKids.length > 0 || pages.length === 0) {
      pages.push({
        $$typeof: rootNode.$$typeof,
        kind: 'Page',
        props: {
          size: options?.defaultPageSize ?? 'A4',
          padding: options?.defaultPaddingMm,
          children: looseKids,
        },
      });
    }
    return { docProps, pageNodes: pages };
  }

  if (rootNode.kind === 'Page') {
    return {
      docProps: { name: options?.name },
      pageNodes: [rootNode as IPdfJsxNode<IJsxPageProps>],
    };
  }

  return {
    docProps: { name: options?.name },
    pageNodes: [
      {
        $$typeof: rootNode.$$typeof,
        kind: 'Page',
        props: {
          size: options?.defaultPageSize ?? 'A4',
          padding: options?.defaultPaddingMm,
          children: [rootNode],
        },
      },
    ],
  };
}

/**
 * Compiles a zero-React PDF JSX tree (`<Document><Page>...</Page></Document>`) into a Univer `IPdfUnitData` snapshot,
 * computing CJK/Latin wrapped heights, `<Row>` flex widths, `<Box>`/`<Stack>`/`<Row>` background & border `SHAPE`s,
 * `<Header>`/`<Footer>`/`<Static>` repetition across pages, and `<PageBreak />` ancestor container splitting.
 */
export function renderJsxToPdfUnit(
  root: IPdfJsxNode | PdfJsxComponent,
  options?: IRenderJsxOptions
): IPdfUnitData {
  const { docProps, pageNodes } = normalizeRootToDocumentAndPages(root, options);
  const allPhysicalPages: IPageBuffer[] = [];
  let seq = 1;
  const nextId = (prefix: string) => `${prefix}-${seq++}`;

  let primaryMarginsPt: [number, number, number, number] = [
    mmToPt(15),
    mmToPt(15),
    mmToPt(15),
    mmToPt(15),
  ];

  pageNodes.forEach((pageNode, logicalIdx) => {
    const pProps = pageNode.props ?? {};
    const resolvedSize = resolvePageSizeMm(
      pProps.size ?? options?.defaultPageSize ?? 'A4',
      pProps.orientation
    );
    const pageWidthMm = resolvedSize.width;
    const pageHeightMm = resolvedSize.height;
    const [padTopMm, padRightMm, padBottomMm, padLeftMm] = resolvePaddingMm(
      pProps.padding ?? pProps.margins ?? options?.defaultPaddingMm,
      15
    );
    if (logicalIdx === 0) {
      primaryMarginsPt = [
        mmToPt(padTopMm),
        mmToPt(padRightMm),
        mmToPt(padBottomMm),
        mmToPt(padLeftMm),
      ];
    }

    const rawChildren = flattenJsxChildrenToNodes(pProps.children);
    const headerNodes: IPdfJsxNode<IJsxHeaderFooterProps>[] = [];
    const footerNodes: IPdfJsxNode<IJsxHeaderFooterProps>[] = [];
    const staticNodes: IPdfJsxNode<IJsxStaticProps>[] = [];
    const flowNodes: IPdfJsxNode[] = [];

    for (const child of rawChildren) {
      if (child.kind === 'Header') headerNodes.push(child as IPdfJsxNode<IJsxHeaderFooterProps>);
      else if (child.kind === 'Footer') footerNodes.push(child as IPdfJsxNode<IJsxHeaderFooterProps>);
      else if (child.kind === 'Static') staticNodes.push(child as IPdfJsxNode<IJsxStaticProps>);
      else flowNodes.push(child);
    }

    const baseContentWidthMm = Math.max(10, pageWidthMm - padLeftMm - padRightMm);

    // Measure Header & Footer bands so flow content never collides with them
    let headerBandBottomMm = padTopMm;
    const laidOutStaticTemplates: IPdfPageElement[] = [];

    const compileSubtreeDetached = (
      nodes: IPdfJsxNode[],
      startXMm: number,
      startYMm: number,
      availWMm: number,
      markStaticRole: boolean
    ): { elements: IPdfPageElement[]; endYMm: number } => {
      const tempPage: IPageBuffer = {
        id: 'detached',
        title: 'detached',
        widthPt: resolvedSize.widthPt,
        heightPt: resolvedSize.heightPt,
        backgroundColor: '#ffffff',
        elements: [],
      };
      let curY = startYMm;
      for (const n of nodes) {
        curY = layoutNodeIntoSection(n, startXMm, availWMm, curY, [tempPage], 0, true, markStaticRole);
      }
      return { elements: tempPage.elements, endYMm: curY };
    };

    const sectionPages: IPageBuffer[] = [];
    const createBlankSectionPage = (): number => {
      const globalNum = allPhysicalPages.length + sectionPages.length + 1;
      sectionPages.push({
        id: `page-${globalNum}`,
        title: pProps.title ? `${pProps.title} (${sectionPages.length + 1})` : `Page ${globalNum}`,
        widthPt: resolvedSize.widthPt,
        heightPt: resolvedSize.heightPt,
        backgroundColor: pProps.backgroundColor ?? '#ffffff',
        elements: [],
      });
      return sectionPages.length - 1;
    };

    const openContainers: IOpenContainerFrame[] = [];
    let activePageIdx = createBlankSectionPage();

    function createLeafElement(
      node: IPdfJsxNode,
      xMm: number,
      yMm: number,
      wMm: number,
      forcedHeightMm?: number,
      markStatic = false
    ): { el: IPdfPageElement; heightMm: number } | null {
      const kind = node.kind;
      const p = node.props ?? {};
      const hMm = forcedHeightMm ?? measureLeafHeightMm(node, wMm);
      const id = nextId('jsx');
      const baseName = p.name || p.field || `${kind.toLowerCase()}_${seq}`;
      const baseMeta = markStatic ? { fromJsxStatic: true, staticBaseName: baseName } : undefined;

      const makeTransform = (heightOverrideMm = hMm) => ({
        left: mmToPt(xMm),
        top: mmToPt(yMm),
        width: mmToPt(Math.max(0.5, wMm)),
        height: mmToPt(Math.max(0.5, heightOverrideMm)),
        ...(typeof p.rotate === 'number' ? { angle: p.rotate } : {}),
        ...(p.flipX ? { flipX: true } : {}),
        ...(p.flipY ? { flipY: true } : {}),
      });

      if (kind === 'Text' || kind === 'MultiVariableText') {
        const tp = p as IJsxMultiVariableTextProps;
        const rawText = tp.content ?? extractJsxTextContent(tp.children, '');
        const padPt = tp.padding !== undefined ? mmToPt(tp.padding) : 2;
        const vars =
          kind === 'MultiVariableText'
            ? tp.variables ??
              Array.from(new Set(visitTemplateVariables(rawText).map((m) => m.name)))
            : undefined;
        const richSpans: IPdfRichTextSpan[] | undefined =
          kind === 'MultiVariableText' && rawText
            ? [{ text: rawText, bold: Boolean(tp.bold || tp.fontWeight === 'bold'), italic: tp.italic, underline: tp.underline, color: tp.color, fontSize: tp.fontSize }]
            : undefined;

        return {
          heightMm: hMm,
          el: {
            id,
            type: PdfElementType.TEXT,
            name: baseName,
            bindingField: tp.field,
            content: rawText,
            textFormat: tp.textFormat,
            overflow: tp.overflow,
            required: tp.required,
            requiredVariables: vars && vars.length > 0 ? vars : undefined,
            richSpans,
            linkUrl: tp.linkUrl,
            flipX: tp.flipX,
            flipY: tp.flipY,
            metadata: baseMeta,
            style: {
              fontSize: tp.fontSize ?? 11,
              fontFamily: tp.fontFamily,
              fontWeight: tp.bold || tp.fontWeight === 'bold' ? 'bold' : 'normal',
              italic: tp.italic,
              underline: tp.underline,
              color: tp.color ?? '#1B1C1F',
              backgroundColor: tp.backgroundColor,
              borderColor: tp.borderColor,
              borderWidth: tp.borderWidth,
              padding: padPt,
              lineHeight: tp.lineHeight ?? 1.4,
              textAlign: tp.align ?? 'left',
              verticalAlign: tp.verticalAlign ?? 'top',
            },
            transform: makeTransform(),
          },
        };
      }

      if (kind === 'Image') {
        const ip = p as IJsxImageProps;
        return {
          heightMm: hMm,
          el: {
            id,
            type: PdfElementType.IMAGE,
            name: baseName,
            bindingField: ip.field,
            src: ip.src ?? '',
            fit: ip.fit ?? 'contain',
            objectPosition: ip.objectPosition,
            altText: ip.alt,
            opacity: ip.opacity,
            flipX: ip.flipX,
            flipY: ip.flipY,
            metadata: baseMeta,
            transform: makeTransform(),
          },
        };
      }

      if (kind === 'Svg') {
        const sp = p as IJsxSvgProps;
        const svgXml = sp.svg ?? sp.content ?? extractJsxTextContent(sp.children, '');
        return {
          heightMm: hMm,
          el: {
            id,
            type: PdfElementType.SVG,
            name: baseName,
            bindingField: sp.field,
            svgContent: svgXml,
            opacity: sp.opacity,
            flipX: sp.flipX,
            flipY: sp.flipY,
            metadata: baseMeta,
            transform: makeTransform(),
          },
        };
      }

      if (kind === 'Rectangle') {
        const sp = p as IJsxShapeProps;
        const strokeCol = sp.strokeColor ?? sp.stroke;
        return {
          heightMm: hMm,
          el: {
            id,
            type: PdfElementType.SHAPE,
            name: baseName,
            shapeType: 'rect',
            fillColor: sp.fillColor ?? sp.fill,
            strokeColor: strokeCol,
            strokeWidth: strokeCol ? (sp.strokeWidth ?? 1) : 0,
            dashArray: sp.dashArray,
            opacity: sp.opacity,
            flipX: sp.flipX,
            flipY: sp.flipY,
            metadata: baseMeta,
            transform: makeTransform(),
          },
        };
      }

      if (kind === 'Ellipse') {
        const sp = p as IJsxShapeProps;
        const strokeCol = sp.strokeColor ?? sp.stroke;
        return {
          heightMm: hMm,
          el: {
            id,
            type: PdfElementType.ELLIPSE,
            name: baseName,
            fillColor: sp.fillColor ?? sp.fill,
            strokeColor: strokeCol,
            strokeWidth: strokeCol ? (sp.strokeWidth ?? 1) : 0,
            dashArray: sp.dashArray,
            opacity: sp.opacity,
            flipX: sp.flipX,
            flipY: sp.flipY,
            metadata: baseMeta,
            transform: makeTransform(),
          },
        };
      }

      if (kind === 'Line') {
        const lp = p as IJsxLineProps;
        return {
          heightMm: hMm,
          el: {
            id,
            type: PdfElementType.LINE,
            name: baseName,
            strokeColor: lp.strokeColor ?? lp.color ?? '#E3E5EA',
            strokeWidth: lp.strokeWidth ?? lp.thickness ?? 1,
            dashArray: lp.dashArray,
            startArrow: lp.startArrow,
            endArrow: lp.endArrow,
            opacity: lp.opacity,
            metadata: baseMeta,
            transform: makeTransform(),
          },
        };
      }

      if (kind === 'List') {
        const lp = p as IJsxListProps;
        const items = extractListStrings(lp);
        return {
          heightMm: hMm,
          el: {
            id,
            type: PdfElementType.LIST,
            name: baseName,
            listType: lp.listType ?? (lp.ordered ? 'ordered' : 'bullet'),
            items,
            overflow: lp.overflow ?? 'expand',
            metadata: baseMeta,
            style: {
              fontSize: lp.fontSize ?? 10.5,
              lineHeight: lp.lineHeight ?? 1.42,
              color: lp.color ?? '#1B1C1F',
              padding: 2,
            },
            transform: makeTransform(),
          },
        };
      }

      if (kind === 'Table') {
        const tp = p as IJsxTableProps;
        const rawCols = tp.columns ?? ['Column 1'];
        const columns: IPdfTableColumn[] = rawCols.map((c, idx) =>
          typeof c === 'string'
            ? { id: `col-${idx + 1}`, header: c, field: `col_${idx + 1}`, widthRatio: 1 }
            : {
                id: `col-${idx + 1}`,
                header: c.header,
                field: c.field ?? `col_${idx + 1}`,
                widthRatio: c.widthRatio ?? 1,
                align: c.align,
                format: c.format,
                currencySymbol: c.currencySymbol,
                decimals: c.decimals,
                summaryType: c.summaryType,
              }
        );
        return {
          heightMm: hMm,
          el: {
            id,
            type: PdfElementType.TABLE,
            name: baseName,
            bindingField: tp.field,
            columns,
            rows: (tp.rows ?? []).map((r) => r.map((cell) => (cell == null ? '' : String(cell)))),
            headerHeight: tp.headerHeight ?? 26,
            rowHeight: tp.rowHeight ?? 22,
            borderColor: tp.borderColor ?? '#E3E5EA',
            zebraStripeColor: tp.zebraStripeColor ?? '#F9FAFB',
            showPageSubtotal: tp.showPageSubtotal,
            showGrandTotal: tp.showGrandTotal,
            avoidOrphanHeader: tp.avoidOrphanHeader ?? true,
            metadata: baseMeta,
            transform: makeTransform(),
          },
        };
      }

      if (kind === 'Barcode') {
        const bp = p as IJsxBarcodeProps;
        return {
          heightMm: hMm,
          el: {
            id,
            type: PdfElementType.BARCODE,
            name: baseName,
            bindingField: bp.field,
            content: bp.value ?? bp.content ?? '12345678',
            barcodeFormat: bp.format ?? 'code128',
            displayValue: bp.displayValue ?? true,
            foregroundColor: bp.foregroundColor ?? '#1B1C1F',
            backgroundColor: bp.backgroundColor ?? '#FFFFFF',
            metadata: baseMeta,
            transform: makeTransform(),
          },
        };
      }

      if (kind === 'QrCode') {
        const qp = p as IJsxQrCodeProps;
        const qrW = qp.size ?? qp.width ?? Math.min(wMm, hMm);
        return {
          heightMm: hMm,
          el: {
            id,
            type: PdfElementType.QRCODE,
            name: baseName,
            bindingField: qp.field,
            content: qp.value ?? qp.content ?? 'https://univer.ai',
            foregroundColor: qp.foregroundColor ?? '#1B1C1F',
            backgroundColor: qp.backgroundColor ?? '#FFFFFF',
            metadata: baseMeta,
            transform: {
              ...makeTransform(),
              width: mmToPt(Math.max(4, qrW)),
            },
          },
        };
      }

      return null;
    }

    // Pre-layout Header, Footer, and Static blocks into `laidOutStaticTemplates`
    for (const hNode of headerNodes) {
      const hp = hNode.props ?? {};
      const startY = hp.offsetMm ?? Math.max(4, padTopMm * 0.35);
      const res = compileSubtreeDetached([hNode], padLeftMm, startY, baseContentWidthMm, true);
      laidOutStaticTemplates.push(...res.elements);
      headerBandBottomMm = Math.max(headerBandBottomMm, res.endYMm + 2);
    }

    let footerBandTopMm = pageHeightMm - padBottomMm;
    for (const fNode of footerNodes) {
      const fp = fNode.props ?? {};
      const estH = measureLeafHeightMm(fNode, baseContentWidthMm);
      const startY =
        fp.offsetMm !== undefined
          ? pageHeightMm - fp.offsetMm - estH
          : Math.max(headerBandBottomMm + 12, pageHeightMm - Math.max(padBottomMm, estH + 4));
      const res = compileSubtreeDetached([fNode], padLeftMm, startY, baseContentWidthMm, true);
      laidOutStaticTemplates.push(...res.elements);
      footerBandTopMm = Math.min(footerBandTopMm, startY - 2);
    }

    for (const sNode of staticNodes) {
      const sp = sNode.props ?? {};
      const sx = sp.x ?? padLeftMm;
      const sy = sp.y ?? padTopMm;
      const sw = sp.width ?? baseContentWidthMm;
      const kids = flattenJsxChildrenToNodes(sp.children);
      const res = compileSubtreeDetached(kids, sx, sy, sw, true);
      laidOutStaticTemplates.push(...res.elements);
    }

    const flowStartYMm = headerBandBottomMm;
    const flowLimitYMm = Math.max(flowStartYMm + 20, footerBandTopMm);
    let cursorYMm = flowStartYMm;

    const emitContainerSliceIfNeeded = (frame: IOpenContainerFrame, sliceBottomYMm: number, forceEmit: boolean) => {
      if (!containerNeedsBoxShape(frame.props)) return;
      if (!forceEmit && !frame.hasContentInSlice) return;
      const rawH = Math.max(
        forceEmit ? (frame.props.height ?? frame.props.minHeight ?? 0) : 0,
        sliceBottomYMm - frame.sliceStartYMm
      );
      if (rawH <= 0.05) return;
      const shapeEl = buildContainerBoxShape(
        nextId('box-bg'),
        frame.props,
        frame.boxLeftMm,
        frame.sliceStartYMm,
        frame.boxWidthMm,
        rawH
      );
      const targetList = sectionPages[frame.slicePageIndex].elements;
      const idx = Math.min(frame.insertIndexOnPage, targetList.length);
      targetList.splice(idx, 0, shapeEl);
      // Shift subsequent open container insert indices on the same page
      for (const other of openContainers) {
        if (other !== frame && other.slicePageIndex === frame.slicePageIndex && other.insertIndexOnPage >= idx) {
          other.insertIndexOnPage += 1;
        }
      }
    };

    const performPageBreakSplit = () => {
      // Close all open ancestor container slices on the current page from innermost to outermost
      let closingBottomMm = cursorYMm;
      for (let i = openContainers.length - 1; i >= 0; i--) {
        const f = openContainers[i];
        closingBottomMm += f.padBottomMm;
        emitContainerSliceIfNeeded(f, closingBottomMm, false);
      }

      // Advance to a fresh physical page
      activePageIdx = createBlankSectionPage();
      cursorYMm = flowStartYMm;

      // Re-open all ancestor containers on the new page from outermost to innermost
      for (let i = 0; i < openContainers.length; i++) {
        const f = openContainers[i];
        f.slicePageIndex = activePageIdx;
        f.sliceStartYMm = cursorYMm;
        f.insertIndexOnPage = sectionPages[activePageIdx].elements.length;
        f.hasContentInSlice = false;
        cursorYMm += f.padTopMm;
      }
    };

    const markAncestorsHasContent = () => {
      for (const f of openContainers) {
        f.hasContentInSlice = true;
      }
    };

    function layoutNodeIntoSection(
      node: IPdfJsxNode,
      availLeftMm: number,
      availWidthMm: number,
      localYMm: number,
      targetPages: IPageBuffer[],
      pageIdxRef: number,
      detachedMode: boolean,
      markStatic: boolean
    ): number {
      const kind = node.kind;
      const p = node.props ?? {};

      if (kind === 'PageBreak') {
        if (!detachedMode) {
          performPageBreakSplit();
          return cursorYMm;
        }
        return localYMm;
      }

      if (kind === 'Spacer') {
        const sp = p as IJsxSpacerProps;
        const delta = Math.max(0, sp.height ?? sp.size ?? 4);
        if (!detachedMode) {
          cursorYMm += delta;
          return cursorYMm;
        }
        return localYMm + delta;
      }

      if (kind === 'Absolute') {
        const ap = p as IJsxAbsoluteProps;
        const absX = ap.x ?? 0;
        const absY = ap.y ?? 0;
        const absW = ap.width ?? availWidthMm;
        const [pt, pr, pb, pl] = resolvePaddingMm(ap.padding, 0);
        const target = targetPages[detachedMode ? pageIdxRef : activePageIdx];
        const insertAt = target.elements.length;
        const kids = flattenJsxChildrenToNodes(ap.children);
        let subY = absY + pt;
        for (const k of kids) {
          subY = layoutNodeIntoSection(
            k,
            absX + pl,
            Math.max(2, absW - pl - pr),
            subY,
            targetPages,
            detachedMode ? pageIdxRef : activePageIdx,
            true,
            markStatic
          );
        }
        const totalAbsH = Math.max(ap.height ?? 0, ap.minHeight ?? 0, subY - absY + pb);
        if (containerNeedsBoxShape(ap) && totalAbsH > 0) {
          const shape = buildContainerBoxShape(nextId('abs-bg'), ap, absX, absY, absW, totalAbsH);
          if (markStatic) {
            shape.metadata = { fromJsxStatic: true, staticBaseName: shape.name };
          }
          target.elements.splice(insertAt, 0, shape);
        }
        // Absolute nodes are out-of-flow: do not advance vertical flow cursor!
        return detachedMode ? localYMm : cursorYMm;
      }

      if (kind === 'Stack' || kind === 'Box' || kind === 'Header' || kind === 'Footer') {
        const cp = p as IJsxStackProps;
        const boxW = cp.width !== undefined ? Math.min(availWidthMm, cp.width) : availWidthMm;
        const boxLeft = availLeftMm;
        const [pt, pr, pb, pl] = resolvePaddingMm(cp.padding, 0);
        const innerLeft = boxLeft + pl;
        const innerWidth = Math.max(2, boxW - pl - pr);
        const gap = Math.max(0, cp.gap ?? 0);
        const alignItems = cp.alignItems ?? 'stretch';
        const kids = flattenJsxChildrenToNodes(cp.children);

        if (detachedMode) {
          const target = targetPages[pageIdxRef];
          const insertAt = target.elements.length;
          let curY = localYMm + pt;
          kids.forEach((child, idx) => {
            if (idx > 0 && child.kind !== 'PageBreak') curY += gap;
            const childExplicitW = child.props?.width;
            const childW =
              typeof childExplicitW === 'number' && childExplicitW > 0
                ? Math.min(innerWidth, childExplicitW)
                : innerWidth;
            let childX = innerLeft;
            if (alignItems === 'center') childX = innerLeft + (innerWidth - childW) / 2;
            else if (alignItems === 'end') childX = innerLeft + (innerWidth - childW);
            curY = layoutNodeIntoSection(
              child,
              childX,
              childW,
              curY,
              targetPages,
              pageIdxRef,
              true,
              markStatic
            );
          });
          const finalBottom = Math.max(
            localYMm + (cp.height ?? 0),
            localYMm + (cp.minHeight ?? 0),
            curY + pb
          );
          if (containerNeedsBoxShape(cp)) {
            const shape = buildContainerBoxShape(
              nextId('box-bg'),
              cp,
              boxLeft,
              localYMm,
              boxW,
              finalBottom - localYMm
            );
            if (markStatic) {
              shape.metadata = { fromJsxStatic: true, staticBaseName: shape.name };
            }
            target.elements.splice(insertAt, 0, shape);
          }
          return finalBottom;
        }

        // Flow mode with open-container frame tracking for PageBreak & overflow ancestor splitting
        if (cursorYMm > flowStartYMm + 1 && cursorYMm + pt + pb + 4 > flowLimitYMm) {
          performPageBreakSplit();
        }
        const frame: IOpenContainerFrame = {
          props: cp,
          boxLeftMm: boxLeft,
          boxWidthMm: boxW,
          contentLeftMm: innerLeft,
          contentWidthMm: innerWidth,
          padTopMm: pt,
          padBottomMm: pb,
          sliceStartYMm: cursorYMm,
          slicePageIndex: activePageIdx,
          insertIndexOnPage: sectionPages[activePageIdx].elements.length,
          hasContentInSlice: kids.length === 0,
        };
        openContainers.push(frame);
        cursorYMm += pt;

        for (let idx = 0; idx < kids.length; idx++) {
          const child = kids[idx];
          if (child.kind === 'PageBreak') {
            performPageBreakSplit();
            continue;
          }
          if (frame.hasContentInSlice && gap > 0) {
            cursorYMm += gap;
          }
          const childExplicitW = child.props?.width;
          const childW =
            typeof childExplicitW === 'number' && childExplicitW > 0
              ? Math.min(innerWidth, childExplicitW)
              : innerWidth;
          let childX = innerLeft;
          if (alignItems === 'center') childX = innerLeft + (innerWidth - childW) / 2;
          else if (alignItems === 'end') childX = innerLeft + (innerWidth - childW);

          layoutNodeIntoSection(
            child,
            childX,
            childW,
            cursorYMm,
            sectionPages,
            activePageIdx,
            false,
            false
          );
        }

        cursorYMm += pb;
        const minTargetBottom = Math.max(
          frame.sliceStartYMm + (cp.height ?? 0),
          frame.sliceStartYMm + (cp.minHeight ?? 0)
        );
        if (minTargetBottom > cursorYMm) {
          cursorYMm = minTargetBottom;
        }
        openContainers.pop();
        emitContainerSliceIfNeeded(
          frame,
          cursorYMm,
          Boolean(cp.height || cp.minHeight || frame.hasContentInSlice)
        );
        if (frame.hasContentInSlice || cp.height || cp.minHeight) {
          markAncestorsHasContent();
        }
        return cursorYMm;
      }

      if (kind === 'Row') {
        const rp = p as IJsxRowProps;
        const boxW = rp.width !== undefined ? Math.min(availWidthMm, rp.width) : availWidthMm;
        const [pt, pr, pb, pl] = resolvePaddingMm(rp.padding, 0);
        const innerW = Math.max(4, boxW - pl - pr);
        const gap = Math.max(0, rp.gap ?? 0);
        const kids = flattenJsxChildrenToNodes(rp.children).filter((k) => k.kind !== 'PageBreak');
        const colWidths = computeRowChildWidthsMm(kids, innerW, gap);
        const childHeights = kids.map((k, idx) => measureLeafHeightMm(k, colWidths[idx]));
        const maxChildH = childHeights.reduce((m, h) => Math.max(m, h), 0);
        const totalRowH = Math.max(rp.height ?? 0, rp.minHeight ?? 0, pt + pb + maxChildH);

        if (!detachedMode && cursorYMm > flowStartYMm + 1 && cursorYMm + totalRowH > flowLimitYMm) {
          performPageBreakSplit();
        }

        const startY = detachedMode ? localYMm : cursorYMm;
        const hostPageIdx = detachedMode ? pageIdxRef : activePageIdx;
        const hostPage = targetPages[hostPageIdx];
        const rowInsertAt = hostPage.elements.length;

        const usedW = colWidths.reduce((s, w) => s + w, 0) + gap * Math.max(0, kids.length - 1);
        const extraSpace = Math.max(0, innerW - usedW);
        let curX = availLeftMm + pl;
        let betweenExtra = 0;
        if (rp.justifyContent === 'center') {
          curX += extraSpace / 2;
        } else if (rp.justifyContent === 'end') {
          curX += extraSpace;
        } else if (rp.justifyContent === 'space-between' && kids.length > 1) {
          betweenExtra = extraSpace / (kids.length - 1);
        }

        const innerContentH = Math.max(maxChildH, totalRowH - pt - pb);
        kids.forEach((child, idx) => {
          const cw = colWidths[idx];
          const ch = childHeights[idx];
          if (child.kind !== 'Spacer') {
            let childY = startY + pt;
            const stretchChild = (rp.alignItems ?? 'stretch') === 'stretch';
            if (rp.alignItems === 'center') {
              childY += Math.max(0, (innerContentH - ch) / 2);
            } else if (rp.alignItems === 'end') {
              childY += Math.max(0, innerContentH - ch);
            }
            if (
              stretchChild &&
              (child.kind === 'Box' ||
                child.kind === 'Stack' ||
                child.kind === 'Rectangle' ||
                child.kind === 'Text')
            ) {
              const stretchedNode: IPdfJsxNode = {
                ...child,
                props: {
                  ...child.props,
                  width: cw,
                  minHeight: Math.max(child.props?.minHeight ?? 0, innerContentH),
                  ...(child.kind === 'Rectangle' ? { height: innerContentH } : {}),
                },
              };
              layoutNodeIntoSection(
                stretchedNode,
                curX,
                cw,
                childY,
                targetPages,
                hostPageIdx,
                true,
                markStatic
              );
            } else {
              layoutNodeIntoSection(
                child,
                curX,
                cw,
                childY,
                targetPages,
                hostPageIdx,
                true,
                markStatic
              );
            }
          }
          curX += cw + gap + betweenExtra;
        });

        if (containerNeedsBoxShape(rp)) {
          const rowShape = buildContainerBoxShape(
            nextId('row-bg'),
            rp,
            availLeftMm,
            startY,
            boxW,
            totalRowH
          );
          if (markStatic) {
            rowShape.metadata = { fromJsxStatic: true, staticBaseName: rowShape.name };
          }
          hostPage.elements.splice(rowInsertAt, 0, rowShape);
        }

        if (!detachedMode) {
          cursorYMm = startY + totalRowH;
          markAncestorsHasContent();
          return cursorYMm;
        }
        return startY + totalRowH;
      }

      // Leaf primitive (`Text`, `MultiVariableText`, `Image`, `Svg`, `Rectangle`, `Ellipse`, `Line`, `List`, `Table`, `Barcode`, `QrCode`)
      const leafW =
        typeof p.width === 'number' && p.width > 0 ? Math.min(availWidthMm, p.width) : availWidthMm;
      const leafH = measureLeafHeightMm(node, leafW);

      if (
        !detachedMode &&
        cursorYMm > flowStartYMm + 1 &&
        cursorYMm + leafH > flowLimitYMm &&
        kind !== 'Table' &&
        kind !== 'List'
      ) {
        performPageBreakSplit();
      }

      const drawY = detachedMode ? localYMm : cursorYMm;
      const created = createLeafElement(node, availLeftMm, drawY, leafW, leafH, markStatic);
      if (created) {
        const host = targetPages[detachedMode ? pageIdxRef : activePageIdx];
        host.elements.push(created.el);
      }

      if (!detachedMode) {
        cursorYMm = drawY + leafH;
        markAncestorsHasContent();
        return cursorYMm;
      }
      return drawY + leafH;
    }

    for (const flowNode of flowNodes) {
      layoutNodeIntoSection(
        flowNode,
        padLeftMm,
        baseContentWidthMm,
        cursorYMm,
        sectionPages,
        activePageIdx,
        false,
        false
      );
    }

    // Stamp Header / Footer / Static elements at the front of every physical page in this `<Page>` section
    if (laidOutStaticTemplates.length > 0) {
      sectionPages.forEach((secPage, sIdx) => {
        const stampedClones = laidOutStaticTemplates.map((tplEl) => {
          const cloneId = `${tplEl.id}-p${sIdx + 1}`;
          const baseName = String(tplEl.metadata?.staticBaseName ?? tplEl.name ?? tplEl.id);
          return {
            ...tplEl,
            id: cloneId,
            name: sectionPages.length > 1 ? `${baseName}_p${sIdx + 1}` : baseName,
            metadata: {
              ...(tplEl.metadata ?? {}),
              fromJsxStatic: true,
              staticBaseName: baseName,
              staticSourcePageOffset: sIdx,
            },
          } as IPdfPageElement;
        });
        secPage.elements.unshift(...stampedClones);
      });
    }

    allPhysicalPages.push(...sectionPages);
  });

  const pagesMap: IPdfUnitData['document']['pages'] = {};
  const pageOrder: string[] = [];
  const elementsByPage: IPdfUnitData['editState']['elementsByPage'] = {};
  const elementOrderByPage: IPdfUnitData['editState']['elementOrderByPage'] = {};

  for (const pb of allPhysicalPages) {
    pagesMap[pb.id] = {
      id: pb.id,
      title: pb.title,
      backgroundColor: pb.backgroundColor,
      pageSize: { width: pb.widthPt, height: pb.heightPt },
    };
    pageOrder.push(pb.id);
    const map: Record<string, IPdfPageElement> = {};
    const order: string[] = [];
    for (const el of pb.elements) {
      map[el.id] = el;
      order.push(el.id);
    }
    elementsByPage[pb.id] = map;
    elementOrderByPage[pb.id] = order;
  }

  const firstPage = allPhysicalPages[0] ?? {
    widthPt: mmToPt(210),
    heightPt: mmToPt(297),
  };

  return createDefaultPdfUnitData({
    name: docProps.name ?? docProps.title ?? options?.name ?? 'JSX PDF Document',
    document: {
      pageSize: { width: firstPage.widthPt, height: firstPage.heightPt },
      margins: primaryMarginsPt,
      pages: pagesMap,
      pageOrder,
    },
    editState: {
      elementsByPage,
      elementOrderByPage,
    },
    metadata: {
      ...(docProps.colorType ? { colorType: docProps.colorType } : {}),
      ...(docProps.sampleData ? { sampleData: docProps.sampleData } : {}),
    },
  });
}

/**
 * Compiles a PDF JSX tree into a `pdfme` v5 `IPdfmeTemplate` (lifting `<Header>` / `<Footer>` / `<Static>`
 * elements into `BlankPdf.staticSchema` and preserving `BlankPdf.padding` in millimeters).
 */
export function renderJsxToPdfmeTemplate(
  root: IPdfJsxNode | PdfJsxComponent,
  options?: IRenderJsxOptions
): IPdfmeTemplate {
  const unit = renderJsxToPdfUnit(root, options);

  // Extract canonical static elements from page 0 and strip per-page static clones before `toPdfmeTemplate`
  const firstPageId = unit.document.pageOrder[0];
  const canonicalStaticEls: IPdfPageElement[] = [];
  if (firstPageId) {
    const firstOrder = unit.editState.elementOrderByPage[firstPageId] ?? [];
    const firstMap = unit.editState.elementsByPage[firstPageId] ?? {};
    for (const eid of firstOrder) {
      const el = firstMap[eid];
      if (el?.metadata?.fromJsxStatic) {
        canonicalStaticEls.push({
          ...el,
          name: String(el.metadata.staticBaseName ?? el.name ?? el.id),
        });
      }
    }
  }

  if (canonicalStaticEls.length > 0) {
    for (const pid of unit.document.pageOrder) {
      const map = unit.editState.elementsByPage[pid] ?? {};
      const order = unit.editState.elementOrderByPage[pid] ?? [];
      unit.editState.elementOrderByPage[pid] = order.filter((eid) => {
        if (map[eid]?.metadata?.fromJsxStatic) {
          delete map[eid];
          return false;
        }
        return true;
      });
    }
    unit.document.metadata = {
      ...(unit.document.metadata ?? {}),
      staticSchemaElements: canonicalStaticEls,
    };
  }

  const tpl = toPdfmeTemplate(unit);
  // Ensure `staticSchema` is explicitly an array on `BlankPdf` when static elements exist
  if (
    canonicalStaticEls.length > 0 &&
    typeof tpl.basePdf === 'object' &&
    !(tpl.basePdf instanceof Uint8Array) &&
    !(tpl.basePdf instanceof ArrayBuffer)
  ) {
    const bp = tpl.basePdf as IPdfmeBlankPdf;
    if (!Array.isArray(bp.staticSchema)) {
      bp.staticSchema = [] as IPdfmeSchemaItem[];
    }
  }
  return tpl;
}

/**
 * Compiles a PDF JSX tree and renders it directly into PDF bytes (`Uint8Array`),
 * automatically enabling `'cid-vector'` CJK rendering when CJK text is detected and no custom `cjkTextMode` was specified.
 */
export async function exportJsxToPdfBytes(
  root: IPdfJsxNode | PdfJsxComponent,
  runtimeData?: Record<string, unknown>,
  options?: IExportJsxToPdfOptions
): Promise<Uint8Array> {
  const unit = renderJsxToPdfUnit(root, options);
  const effectiveInputs = runtimeData ?? unit.metadata?.sampleData;
  const hasCjk =
    detectCJKInPdfTemplate(unit).hasCJK ||
    (effectiveInputs ? detectCJKInPdfInputs(effectiveInputs).hasCJK : false);

  return await exportPdfBytes(unit, runtimeData, {
    ...(hasCjk && !options?.cjkTextMode ? { cjkTextMode: 'cid-vector' } : {}),
    ...options,
  });
}
