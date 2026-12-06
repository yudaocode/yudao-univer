import {
  CommandType,
  generateRandomId,
  type IAccessor,
  type ICommand,
  ICommandService,
  IUndoRedoService,
  IUniverInstanceService,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import type { IPdfUnitPropsPatch, PdfUnitModel } from '../../models/pdf-unit-model';
import { IPdfSelectionService } from '../../services/pdf-selection.service';
import {
  type IPdfAnnotationElement,
  type IPdfAnnotationReply,
  type IPdfAttachment,
  type IPdfBatesConfig,
  type IPdfBookmarkItem,
  type IPdfCropBox,
  type IPdfCropBoxInput,
  type IPdfHeaderFooterConfig,
  type IPdfLayer,
  type IPdfNativeTextSpan,
  type IPdfPage,
  type IPdfPageElement,
  type IPdfPageSize,
  type IPdfRichTextSpan,
  type IPdfSecurityConfig,
  type IPdfSourceDocumentRef,
  type IPdfTextElement,
  type IPdfTextStyle,
  type IPdfUnitData,
  type IPdfWatermarkConfig,
  normalizeImageCrop,
  type PdfAnnotationReviewStatus,
  type PdfAnnotationType,
  PdfElementType,
  type PdfPageRotation,
  resolvePdfCropBoxPt,
  resolvePolygonNormalizedPoints,
} from '../../types/pdf-data';
import {
  AddPdfElementMutation,
  AddPdfPageMutation,
  RemovePdfElementsMutation,
  RemovePdfPageMutation,
  ReorderPdfElementOrderMutation,
  ReorderPdfPagesMutation,
  UpdatePdfElementsMutation,
  UpdatePdfPageMutation,
  UpdatePdfUnitPropsMutation,
} from '../mutations/pdf.mutation';
import { detectFormFieldsFromPageSpans } from '../../exporter/pdf-advanced-tools';

function resolveContext(accessor: IAccessor, explicitUnitId?: string, explicitPageId?: string) {
  const instanceService = accessor.get(IUniverInstanceService);
  const selectionService = accessor.get(IPdfSelectionService);
  const unit = explicitUnitId
    ? instanceService.getUnit<PdfUnitModel>(explicitUnitId, UniverInstanceType.UNIVER_PDF)
    : instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF);
  if (!unit) return null;
  const pageId = explicitPageId || selectionService.getActivePageId() || unit.getPageOrder()[0];
  if (!pageId) return null;
  return { unit, unitId: unit.getUnitId(), pageId, selectionService };
}

export function createDefaultElement(type: PdfElementType, partial?: Partial<IPdfPageElement>): IPdfPageElement {
  const baseCommon: Partial<IPdfPageElement> = {
    ...(partial?.locked !== undefined ? { locked: partial.locked } : {}),
    ...(partial?.hidden !== undefined ? { hidden: partial.hidden } : {}),
    ...(partial?.opacity !== undefined ? { opacity: partial.opacity } : {}),
    ...(partial?.layerId !== undefined ? { layerId: partial.layerId } : {}),
    ...(partial?.altText !== undefined ? { altText: partial.altText } : {}),
    ...(partial?.formFieldName !== undefined ? { formFieldName: partial.formFieldName } : {}),
    ...(partial?.required !== undefined ? { required: partial.required } : {}),
    ...(partial?.validationPattern !== undefined ? { validationPattern: partial.validationPattern } : {}),
    ...(partial?.calcExpression !== undefined ? { calcExpression: partial.calcExpression } : {}),
    ...(partial?.valueFormat !== undefined ? { valueFormat: partial.valueFormat } : {}),
    ...(partial?.decimals !== undefined ? { decimals: partial.decimals } : {}),
    ...(partial?.linkUrl !== undefined ? { linkUrl: partial.linkUrl } : {}),
    ...(partial?.linkDest !== undefined ? { linkDest: partial.linkDest } : {}),
    ...(partial?.linkPageIndex !== undefined ? { linkPageIndex: partial.linkPageIndex } : {}),
    ...(partial?.flipX !== undefined ? { flipX: partial.flipX } : {}),
    ...(partial?.flipY !== undefined ? { flipY: partial.flipY } : {}),
    ...(partial?.colorType !== undefined ? { colorType: partial.colorType } : {}),
    ...(partial?.metadata !== undefined ? { metadata: partial.metadata } : {}),
  };
  const built = createDefaultElementByType(type, partial);
  return { ...built, ...baseCommon } as IPdfPageElement;
}

function createDefaultElementByType(type: PdfElementType, partial?: Partial<IPdfPageElement>): IPdfPageElement {
  const id = partial?.id || `el-${generateRandomId(6)}`;
  const baseTransform = {
    left: partial?.transform?.left ?? 72,
    top: partial?.transform?.top ?? 72,
    width: partial?.transform?.width ?? 180,
    height: partial?.transform?.height ?? 32,
    angle: partial?.transform?.angle ?? 0,
    ...(partial?.transform?.flipX !== undefined ? { flipX: partial.transform.flipX } : {}),
    ...(partial?.transform?.flipY !== undefined ? { flipY: partial.transform.flipY } : {}),
  };

  switch (type) {
    case PdfElementType.TEXT:
      return {
        id,
        type: PdfElementType.TEXT,
        name: partial?.name ?? 'Text',
        content: (partial as any)?.content ?? '双击编辑文本',
        bindingField: partial?.bindingField,
        fieldKey: partial?.fieldKey,
        required: partial?.required,
        ...((partial as any)?.textFormat ? { textFormat: (partial as any).textFormat } : {}),
        ...((partial as any)?.anchor ? { anchor: (partial as any).anchor } : {}),
        ...((partial as any)?.overflow ? { overflow: (partial as any).overflow } : {}),
        autoFitFontSize: (partial as any)?.autoFitFontSize,
        minFontSize: (partial as any)?.minFontSize,
        ...((partial as any)?.dynamicFontSize ? { dynamicFontSize: Tools.deepClone((partial as any).dynamicFontSize) } : {}),
        ...((partial as any)?.richSpans ? { richSpans: (partial as any).richSpans } : {}),
        ...((partial as any)?.columns ? { columns: (partial as any).columns } : {}),
        ...((partial as any)?.columnGapPt !== undefined ? { columnGapPt: (partial as any).columnGapPt } : {}),
        ...((partial as any)?.variables ? { variables: (partial as any).variables } : {}),
        ...((partial as any)?.requiredVariables ? { requiredVariables: (partial as any).requiredVariables } : {}),
        transform: baseTransform,
        style: {
          fontFamily: 'Inter, PingFang SC, Microsoft YaHei, sans-serif',
          fontSize: 12,
          fontWeight: 'normal',
          color: '#1f2329',
          textAlign: 'left',
          verticalAlign: 'middle',
          lineHeight: 1.4,
          padding: 4,
          ...((partial as any)?.style ?? {}),
        },
      };
    case PdfElementType.IMAGE:
      return {
        id,
        type: PdfElementType.IMAGE,
        name: partial?.name ?? 'Image',
        src: (partial as any)?.src ?? '',
        fit: (partial as any)?.fit ?? 'contain',
        ...((partial as any)?.objectPosition ? { objectPosition: (partial as any).objectPosition } : {}),
        ...((partial as any)?.crop ? { crop: normalizeImageCrop((partial as any).crop) } : {}),
        bindingField: partial?.bindingField,
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 120,
          height: partial?.transform?.height ?? 90,
        },
      };
    case PdfElementType.TABLE:
      return {
        id,
        type: PdfElementType.TABLE,
        name: partial?.name ?? 'Table',
        bindingField: partial?.bindingField !== undefined ? partial.bindingField : 'items',
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 450,
          height: partial?.transform?.height ?? 140,
        },
        ...((partial as any)?.showHead !== undefined ? { showHead: (partial as any).showHead } : {}),
        headerHeight: (partial as any)?.headerHeight ?? 26,
        rowHeight: (partial as any)?.rowHeight ?? 24,
        borderColor: (partial as any)?.borderColor ?? '#d0d7de',
        borderWidth: (partial as any)?.borderWidth ?? 1,
        ...((partial as any)?.borderStyle ? { borderStyle: (partial as any).borderStyle } : {}),
        ...((partial as any)?.borderWidths ? { borderWidths: Tools.deepClone((partial as any).borderWidths) } : {}),
        ...((partial as any)?.merges ? { merges: Tools.deepClone((partial as any).merges) } : {}),
        ...((partial as any)?.cellStyles ? { cellStyles: Tools.deepClone((partial as any).cellStyles) } : {}),
        stripedColor: (partial as any)?.stripedColor ?? '#f8fafc',
        ...((partial as any)?.zebraStripeColor !== undefined
          ? { zebraStripeColor: (partial as any).zebraStripeColor }
          : {}),
        ...((partial as any)?.avoidOrphanHeader !== undefined
          ? { avoidOrphanHeader: (partial as any).avoidOrphanHeader }
          : {}),
        ...((partial as any)?.showPageSubtotal !== undefined
          ? { showPageSubtotal: (partial as any).showPageSubtotal }
          : {}),
        ...((partial as any)?.pageSubtotalLabel !== undefined
          ? { pageSubtotalLabel: (partial as any).pageSubtotalLabel }
          : {}),
        ...((partial as any)?.showGrandTotal !== undefined
          ? { showGrandTotal: (partial as any).showGrandTotal }
          : {}),
        ...((partial as any)?.grandTotalLabel !== undefined
          ? { grandTotalLabel: (partial as any).grandTotalLabel }
          : {}),
        columns: (partial as any)?.columns ?? [
          { id: 'col-1', header: '商品名称', field: 'name', widthRatio: 3, align: 'left' },
          { id: 'col-2', header: '规格', field: 'spec', widthRatio: 2, align: 'center' },
          { id: 'col-3', header: '数量', field: 'qty', widthRatio: 1, align: 'right', summaryType: 'sum' },
          { id: 'col-4', header: '金额', field: 'amount', widthRatio: 2, align: 'right', format: 'currency', summaryType: 'sum' },
        ],
        rows: (partial as any)?.rows ?? [
          ['企业级云主机 Pro', '8C16G', '2', '¥3,600.00'],
          ['对象存储流量包', '1TB/年', '1', '¥680.00'],
        ],
        headerStyle: {
          fontSize: 10,
          fontWeight: 'bold',
          color: '#1f2329',
          backgroundColor: '#f1f5f9',
          ...((partial as any)?.headerStyle ?? {}),
        },
        bodyStyle: {
          fontSize: 10,
          color: '#334155',
          ...((partial as any)?.bodyStyle ?? {}),
        },
      };
    case PdfElementType.QRCODE:
      return {
        id,
        type: PdfElementType.QRCODE,
        name: partial?.name ?? 'QR Code',
        content: (partial as any)?.content ?? 'https://univer.ai',
        bindingField: partial?.bindingField,
        foregroundColor: (partial as any)?.foregroundColor ?? '#111827',
        backgroundColor: (partial as any)?.backgroundColor ?? '#ffffff',
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 84,
          height: partial?.transform?.height ?? 84,
        },
      };
    case PdfElementType.BARCODE:
      return {
        id,
        type: PdfElementType.BARCODE,
        name: partial?.name ?? 'Barcode',
        content: (partial as any)?.content ?? 'SN2026113088',
        barcodeFormat: (partial as any)?.barcodeFormat ?? 'CODE128',
        displayValue: (partial as any)?.displayValue ?? true,
        foregroundColor: (partial as any)?.foregroundColor ?? '#111827',
        ...((partial as any)?.barColor !== undefined ? { barColor: (partial as any).barColor } : {}),
        ...((partial as any)?.textColor !== undefined ? { textColor: (partial as any).textColor } : {}),
        backgroundColor: (partial as any)?.backgroundColor ?? '#ffffff',
        bindingField: partial?.bindingField,
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 160,
          height: partial?.transform?.height ?? 56,
        },
      };
    case PdfElementType.LIST:
      return {
        id,
        type: PdfElementType.LIST,
        name: partial?.name ?? 'List',
        listType: (partial as any)?.listType ?? 'bullet',
        ...((partial as any)?.presetId ? { presetId: (partial as any).presetId } : {}),
        ...((partial as any)?.overflow ? { overflow: (partial as any).overflow } : {}),
        ...((partial as any)?.startNumber !== undefined ? { startNumber: (partial as any).startNumber } : {}),
        ...((partial as any)?.itemLevels ? { itemLevels: [...(partial as any).itemLevels] } : {}),
        items: (partial as any)?.items ?? [
          '请在收货后 3 个工作日内完成清点核验',
          '如有破损请保留原包装并联系专属客服',
          '本出库单一式三联，签字盖章后生效',
        ],
        style: {
          fontSize: 10.5,
          color: '#334155',
          lineHeight: 1.55,
          padding: 6,
          ...((partial as any)?.style ?? {}),
        },
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 280,
          height: partial?.transform?.height ?? 68,
        },
      };
    case PdfElementType.STAMP:
      return {
        id,
        type: PdfElementType.STAMP,
        name: partial?.name ?? '电子签章',
        stampShape: (partial as any)?.stampShape ?? 'oval',
        ...((partial as any)?.preset ? { preset: (partial as any).preset } : {}),
        primaryText: (partial as any)?.primaryText ?? '芋道科技合同专用章',
        secondaryText: (partial as any)?.secondaryText ?? '已审核 · APPROVED',
        ...((partial as any)?.signer ? { signer: (partial as any).signer } : {}),
        ...((partial as any)?.dateText ? { dateText: (partial as any).dateText } : {}),
        ...((partial as any)?.svgContent ? { svgContent: (partial as any).svgContent } : {}),
        color: (partial as any)?.color ?? '#dc2626',
        opacity: partial?.opacity ?? 0.88,
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 116,
          height: partial?.transform?.height ?? 78,
          angle: partial?.transform?.angle ?? -12,
        },
      };
    case PdfElementType.INK:
      return {
        id,
        type: PdfElementType.INK,
        name: partial?.name ?? '手写签批',
        paths: (partial as any)?.paths ?? [
          [
            { x: 6, y: 28 },
            { x: 24, y: 8 },
            { x: 42, y: 30 },
            { x: 68, y: 12 },
            { x: 96, y: 24 },
          ],
        ],
        strokeColor: (partial as any)?.strokeColor ?? '#ef4444',
        strokeWidth: (partial as any)?.strokeWidth ?? 2.2,
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 110,
          height: partial?.transform?.height ?? 42,
        },
      };
    case PdfElementType.SVG:
      return {
        id,
        type: PdfElementType.SVG,
        name: partial?.name ?? 'SVG 矢量图标',
        svgContent:
          (partial as any)?.svgContent ??
          '<svg viewBox="0 0 48 48" xmlns="http://www.w3.org/2000/svg"><circle cx="24" cy="24" r="20" fill="#eff6ff" stroke="#2563eb" stroke-width="3"/><path d="M15 24l6 6 12-12" fill="none" stroke="#2563eb" stroke-width="3.5" stroke-linecap="round"/></svg>',
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 52,
          height: partial?.transform?.height ?? 52,
        },
      };
    case PdfElementType.CHECKBOX:
      return {
        id,
        type: PdfElementType.CHECKBOX,
        name: partial?.name ?? '复选框',
        fieldKey: partial?.fieldKey ?? `check_${generateRandomId(3)}`,
        bindingField: partial?.bindingField,
        label: (partial as any)?.label ?? '已核验无误',
        checked: Boolean((partial as any)?.checked ?? true),
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 130,
          height: partial?.transform?.height ?? 24,
        },
      };
    case PdfElementType.CIRCLE_MARK: {
      const checkedVal =
        typeof (partial as any)?.checked === 'boolean'
          ? (partial as any).checked
          : (partial as any)?.content !== undefined
            ? (partial as any).content === 'true'
            : true;
      return {
        id,
        type: PdfElementType.CIRCLE_MARK,
        name: partial?.name ?? '圈选标记',
        fieldKey: partial?.fieldKey ?? `circle_${generateRandomId(3)}`,
        bindingField: partial?.bindingField,
        checked: checkedVal,
        content: checkedVal ? 'true' : 'false',
        strokeColor: (partial as any)?.strokeColor ?? '#1B1C1F',
        strokeWidthMm: (partial as any)?.strokeWidthMm ?? 0.6,
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 36,
          height: partial?.transform?.height ?? 22,
        },
      };
    }
    case PdfElementType.DATE_TIME: {
      const dateKind = (partial as any)?.dateKind ?? 'date';
      const defaultFmt =
        dateKind === 'date' ? 'YYYY/MM/DD' : dateKind === 'time' ? 'HH:mm' : 'YYYY/MM/DD HH:mm';
      const defaultVal =
        dateKind === 'date' ? '2026-12-01' : dateKind === 'time' ? '14:30' : '2026-12-01T14:30';
      return {
        id,
        type: PdfElementType.DATE_TIME,
        name: partial?.name ?? '日期时间',
        fieldKey: partial?.fieldKey ?? `date_${generateRandomId(3)}`,
        bindingField: partial?.bindingField,
        dateKind,
        format: (partial as any)?.format ?? defaultFmt,
        value: (partial as any)?.value ?? defaultVal,
        fontSize: (partial as any)?.fontSize ?? 11,
        color: (partial as any)?.color ?? '#1B1C1F',
        ...((partial as any)?.backgroundColor ? { backgroundColor: (partial as any).backgroundColor } : {}),
        align: (partial as any)?.align ?? 'left',
        ...((partial as any)?.characterSpacing !== undefined
          ? { characterSpacing: (partial as any).characterSpacing }
          : {}),
        ...((partial as any)?.locale ? { locale: (partial as any).locale } : {}),
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 120,
          height: partial?.transform?.height ?? 24,
        },
      };
    }
    case PdfElementType.RADIO_GROUP:
      return {
        id,
        type: PdfElementType.RADIO_GROUP,
        name: partial?.name ?? '单选组',
        fieldKey: partial?.fieldKey ?? `radio_${generateRandomId(3)}`,
        bindingField: partial?.bindingField,
        options: (partial as any)?.options ?? ['快递直发', '仓库自提', '冷链专配'],
        value: (partial as any)?.value ?? '快递直发',
        direction: (partial as any)?.direction ?? 'horizontal',
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 230,
          height: partial?.transform?.height ?? 26,
        },
      };
    case PdfElementType.SELECT:
      return {
        id,
        type: PdfElementType.SELECT,
        name: partial?.name ?? '下拉选择框',
        fieldKey: partial?.fieldKey ?? `select_${generateRandomId(3)}`,
        bindingField: partial?.bindingField,
        options: (partial as any)?.options ?? ['增值税专用发票 (13%)', '增值税普通发票 (6%)', '电子普票'],
        value: (partial as any)?.value ?? '增值税专用发票 (13%)',
        placeholder: (partial as any)?.placeholder ?? '请选择发票类型',
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 176,
          height: partial?.transform?.height ?? 26,
        },
      };
    case PdfElementType.SIGNATURE:
      return {
        id,
        type: PdfElementType.SIGNATURE,
        name: partial?.name ?? '签名域',
        fieldKey: partial?.fieldKey ?? partial?.formFieldName ?? `sig_${generateRandomId(3)}`,
        formFieldName: partial?.formFieldName ?? partial?.fieldKey ?? `sig_${generateRandomId(3)}`,
        label: (partial as any)?.label ?? 'Authorized Signature',
        ...((partial as any)?.signerName !== undefined ? { signerName: (partial as any).signerName } : {}),
        ...((partial as any)?.signedAt !== undefined ? { signedAt: (partial as any).signedAt } : {}),
        ...((partial as any)?.reason !== undefined ? { reason: (partial as any).reason } : {}),
        ...((partial as any)?.signatureDataUri !== undefined
          ? { signatureDataUri: (partial as any).signatureDataUri }
          : {}),
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 160,
          height: partial?.transform?.height ?? 44,
        },
      };
    case PdfElementType.LINE:
      return {
        id,
        type: PdfElementType.LINE,
        name: partial?.name ?? '箭头/矢量线',
        strokeColor: (partial as any)?.strokeColor ?? '#2563eb',
        strokeWidth: (partial as any)?.strokeWidth ?? 1.5,
        startArrow: Boolean((partial as any)?.startArrow ?? false),
        endArrow: Boolean((partial as any)?.endArrow ?? true),
        ...((partial as any)?.dashArray ? { dashArray: (partial as any).dashArray } : {}),
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 160,
          height: partial?.transform?.height ?? 14,
        },
      };
    case PdfElementType.ELLIPSE:
      return {
        id,
        type: PdfElementType.ELLIPSE,
        name: partial?.name ?? '椭圆',
        fillColor: (partial as any)?.fillColor ?? '#eff6ff',
        strokeColor: (partial as any)?.strokeColor ?? '#2563eb',
        strokeWidth: (partial as any)?.strokeWidth ?? 1.5,
        ...((partial as any)?.dashArray ? { dashArray: (partial as any).dashArray } : {}),
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 116,
          height: partial?.transform?.height ?? 72,
        },
      };
    case PdfElementType.POLYGON:
      return {
        id,
        type: PdfElementType.POLYGON,
        name: partial?.name ?? '多边形',
        sides: (partial as any)?.sides ?? 6,
        points: resolvePolygonNormalizedPoints(
          (partial as any)?.points,
          (partial as any)?.sides ?? 6,
          (partial as any)?.innerRadiusRatio
        ),
        ...((partial as any)?.innerRadiusRatio !== undefined
          ? { innerRadiusRatio: (partial as any).innerRadiusRatio }
          : {}),
        fillColor: (partial as any)?.fillColor ?? '#eff6ff',
        strokeColor: (partial as any)?.strokeColor ?? '#2563eb',
        strokeWidth: (partial as any)?.strokeWidth ?? 1.5,
        ...((partial as any)?.dashArray ? { dashArray: (partial as any).dashArray } : {}),
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 96,
          height: partial?.transform?.height ?? 96,
        },
      };
    case PdfElementType.ANNOTATION: {
      const annotationType: PdfAnnotationType = (partial as any)?.annotationType ?? 'highlight';
      const defaultColor =
        annotationType === 'highlight'
          ? '#facc15'
          : annotationType === 'stickyNote'
            ? '#f59e0b'
            : annotationType === 'squiggly'
              ? '#f97316'
              : '#ef4444';
      const isSticky = annotationType === 'stickyNote';
      const resolvedReviewStatus: PdfAnnotationReviewStatus =
        (partial as any)?.reviewStatus ??
        ((partial as any)?.status === 'accepted' ||
        (partial as any)?.status === 'rejected' ||
        (partial as any)?.status === 'completed' ||
        (partial as any)?.status === 'cancelled'
          ? (partial as any).status
          : 'open');
      return {
        id,
        type: PdfElementType.ANNOTATION,
        name: partial?.name ?? (isSticky ? '审阅便签' : '审阅批注'),
        annotationType,
        color: (partial as any)?.color ?? defaultColor,
        opacity: partial?.opacity ?? (annotationType === 'highlight' ? 0.38 : 0.95),
        author: (partial as any)?.author ?? 'Reviewer',
        comment: (partial as any)?.comment ?? '',
        status: (partial as any)?.status ?? resolvedReviewStatus,
        reviewStatus: resolvedReviewStatus,
        replies: Array.isArray((partial as any)?.replies) ? Tools.deepClone((partial as any).replies) : [],
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? (isSticky ? 28 : 160),
          height: partial?.transform?.height ?? (isSticky ? 28 : 22),
        },
      };
    }
    case PdfElementType.REDACTION:
      return {
        id,
        type: PdfElementType.REDACTION,
        name: partial?.name ?? '脱敏涂黑',
        fillColor: (partial as any)?.fillColor ?? '#000000',
        overlayLabel: (partial as any)?.overlayLabel ?? '[CONFIDENTIAL]',
        opacity: 1,
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 150,
          height: partial?.transform?.height ?? 22,
        },
      };
    case PdfElementType.SHAPE:
    default:
      return {
        id,
        type: PdfElementType.SHAPE,
        name: partial?.name ?? 'Shape',
        shapeType: (partial as any)?.shapeType ?? 'rect',
        fillColor: (partial as any)?.fillColor ?? '#eff6ff',
        strokeColor: (partial as any)?.strokeColor ?? '#3b82f6',
        strokeWidth: (partial as any)?.strokeWidth ?? 1,
        borderRadius: (partial as any)?.borderRadius ?? 4,
        ...((partial as any)?.startArrow !== undefined ? { startArrow: (partial as any).startArrow } : {}),
        ...((partial as any)?.endArrow !== undefined ? { endArrow: (partial as any).endArrow } : {}),
        ...((partial as any)?.dashArray ? { dashArray: (partial as any).dashArray } : {}),
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 140,
          height: partial?.transform?.height ?? 60,
        },
      };
  }
}

export interface IAddPdfElementCommandParams {
  unitId?: string;
  pageId?: string;
  elementType?: PdfElementType;
  element?: Partial<IPdfPageElement>;
  index?: number;
}

export const AddPdfElementCommand: ICommand<IAddPdfElementCommandParams> = {
  id: 'pdfs.command.add-element',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId, params?.pageId);
    if (!ctx) return false;
    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);

    const type = params?.elementType ?? (params?.element?.type as PdfElementType) ?? PdfElementType.TEXT;
    const element = createDefaultElement(type, params?.element);

    const redoParams = {
      unitId: ctx.unitId,
      pageId: ctx.pageId,
      element,
      ...(typeof params?.index === 'number' ? { index: params.index } : {}),
    };
    const undoParams = { unitId: ctx.unitId, pageId: ctx.pageId, elementIds: [element.id] };

    const result = commandService.syncExecuteCommand(AddPdfElementMutation.id, redoParams);
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: RemovePdfElementsMutation.id, params: undoParams }],
        redoMutations: [{ id: AddPdfElementMutation.id, params: redoParams }],
      });
      ctx.selectionService.selectElements([element.id]);
    }
    return Boolean(result);
  },
};

export interface IUpdatePdfElementsCommandParams {
  unitId?: string;
  pageId?: string;
  updates: Array<{ id: string; patch?: Partial<IPdfPageElement>; element?: IPdfPageElement }>;
}

export const UpdatePdfElementsCommand: ICommand<IUpdatePdfElementsCommandParams> = {
  id: 'pdfs.command.update-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.updates?.length) return false;
    const ctx = resolveContext(accessor, params.unitId, params.pageId);
    if (!ctx) return false;
    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);

    const beforeUpdates: Array<{ id: string; element: IPdfPageElement }> = [];
    const afterUpdates: Array<{ id: string; element: IPdfPageElement }> = [];

    for (const item of params.updates) {
      const existing = ctx.unit.getElement(ctx.pageId, item.id);
      if (!existing) continue;
      beforeUpdates.push({ id: item.id, element: Tools.deepClone(existing) });
      if (item.element) {
        afterUpdates.push({ id: item.id, element: Tools.deepClone(item.element) });
      } else if (item.patch) {
        const merged = {
          ...Tools.deepClone(existing),
          ...Tools.deepClone(item.patch),
          transform: {
            ...existing.transform,
            ...(item.patch.transform ?? {}),
          },
        } as IPdfPageElement;
        if ('style' in existing || (item.patch as any).style) {
          (merged as any).style = {
            ...((existing as any).style ?? {}),
            ...((item.patch as any).style ?? {}),
          };
        }
        if (merged.type === PdfElementType.ANNOTATION) {
          const patchAny = item.patch as Partial<IPdfAnnotationElement>;
          if (patchAny.status !== undefined && patchAny.reviewStatus === undefined) {
            merged.reviewStatus =
              patchAny.status === 'resolved' ? 'completed' : patchAny.status;
          } else if (patchAny.reviewStatus !== undefined && patchAny.status === undefined) {
            merged.status = patchAny.reviewStatus;
          }
        }
        afterUpdates.push({ id: item.id, element: merged });
      }
    }

    if (afterUpdates.length === 0) return false;

    const redoParams = { unitId: ctx.unitId, pageId: ctx.pageId, updates: afterUpdates };
    const undoParams = { unitId: ctx.unitId, pageId: ctx.pageId, updates: beforeUpdates };

    const result = commandService.syncExecuteCommand(UpdatePdfElementsMutation.id, redoParams);
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfElementsMutation.id, params: undoParams }],
        redoMutations: [{ id: UpdatePdfElementsMutation.id, params: redoParams }],
      });
    }
    return Boolean(result);
  },
};

export interface IDeleteSelectedPdfElementsCommandParams {
  unitId?: string;
  pageId?: string;
  elementIds?: string[];
}

export const DeleteSelectedPdfElementsCommand: ICommand<IDeleteSelectedPdfElementsCommandParams> = {
  id: 'pdfs.command.delete-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId, params?.pageId);
    if (!ctx) return false;
    const targetIds = params?.elementIds ?? ctx.selectionService.getSelectedElementIds();
    if (targetIds.length === 0) return false;

    const ordered = ctx.unit.getPageElementsOrdered(ctx.pageId);
    const idSet = new Set(targetIds);
    const removedEntries: Array<{ element: IPdfPageElement; index: number }> = [];
    ordered.forEach((el, idx) => {
      if (idSet.has(el.id) && !ctx.unit.isElementLocked(el)) {
        removedEntries.push({ element: Tools.deepClone(el), index: idx });
      }
    });
    if (removedEntries.length === 0) return false;

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const removeIds = removedEntries.map((r) => r.element.id);

    const redoParams = { unitId: ctx.unitId, pageId: ctx.pageId, elementIds: removeIds };
    const result = commandService.syncExecuteCommand(RemovePdfElementsMutation.id, redoParams);
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: removedEntries.map((entry) => ({
          id: AddPdfElementMutation.id,
          params: {
            unitId: ctx.unitId,
            pageId: ctx.pageId,
            element: entry.element,
            index: entry.index,
          },
        })),
        redoMutations: [{ id: RemovePdfElementsMutation.id, params: redoParams }],
      });
      ctx.selectionService.clearSelection();
    }
    return Boolean(result);
  },
};

export const DuplicateSelectedPdfElementsCommand: ICommand<{ unitId?: string; pageId?: string }> = {
  id: 'pdfs.command.duplicate-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId, params?.pageId);
    if (!ctx) return false;
    const selected = ctx.selectionService.getSelectedElements();
    if (selected.length === 0) return false;

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const clones: IPdfPageElement[] = selected.map((el) => {
      const cloned = Tools.deepClone(el);
      cloned.id = `el-${generateRandomId(6)}`;
      cloned.locked = false;
      cloned.transform = {
        ...cloned.transform,
        left: Math.round((cloned.transform.left + 14) * 100) / 100,
        top: Math.round((cloned.transform.top + 14) * 100) / 100,
      };
      return cloned;
    });

    for (const clone of clones) {
      commandService.syncExecuteCommand(AddPdfElementMutation.id, {
        unitId: ctx.unitId,
        pageId: ctx.pageId,
        element: clone,
      });
    }

    undoRedoService.pushUndoRedo({
      unitID: ctx.unitId,
      undoMutations: [
        {
          id: RemovePdfElementsMutation.id,
          params: { unitId: ctx.unitId, pageId: ctx.pageId, elementIds: clones.map((c) => c.id) },
        },
      ],
      redoMutations: clones.map((clone) => ({
        id: AddPdfElementMutation.id,
        params: { unitId: ctx.unitId, pageId: ctx.pageId, element: clone },
      })),
    });

    ctx.selectionService.selectElements(clones.map((c) => c.id));
    return true;
  },
};

export type PdfAlignMode =
  | 'left'
  | 'center'
  | 'right'
  | 'top'
  | 'middle'
  | 'bottom'
  | 'distribute-h'
  | 'distribute-v';

export const AlignSelectedPdfElementsCommand: ICommand<{ mode: PdfAlignMode }> = {
  id: 'pdfs.command.align-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor);
    if (!ctx || !params?.mode) return false;
    const selected = ctx.selectionService
      .getSelectedElements()
      .filter((el) => !ctx.unit.isElementLocked(el));
    if (selected.length === 0) return false;

    const pageSize = ctx.unit.getEffectivePageSize(ctx.pageId);
    const isSingle = selected.length === 1;

    const minLeft = isSingle ? 0 : Math.min(...selected.map((e) => e.transform.left));
    const maxRight = isSingle
      ? pageSize.width
      : Math.max(...selected.map((e) => e.transform.left + e.transform.width));
    const minTop = isSingle ? 0 : Math.min(...selected.map((e) => e.transform.top));
    const maxBottom = isSingle
      ? pageSize.height
      : Math.max(...selected.map((e) => e.transform.top + e.transform.height));

    const updates: Array<{ id: string; patch: Partial<IPdfPageElement> }> = [];

    if (params.mode === 'distribute-h' && selected.length >= 3) {
      const sorted = [...selected].sort((a, b) => a.transform.left - b.transform.left);
      const totalWidth = sorted.reduce((acc, el) => acc + el.transform.width, 0);
      const span = maxRight - minLeft;
      const gap = (span - totalWidth) / (sorted.length - 1);
      let cursor = minLeft;
      for (const el of sorted) {
        updates.push({ id: el.id, patch: { transform: { ...el.transform, left: Math.round(cursor * 100) / 100 } } });
        cursor += el.transform.width + gap;
      }
    } else if (params.mode === 'distribute-v' && selected.length >= 3) {
      const sorted = [...selected].sort((a, b) => a.transform.top - b.transform.top);
      const totalHeight = sorted.reduce((acc, el) => acc + el.transform.height, 0);
      const span = maxBottom - minTop;
      const gap = (span - totalHeight) / (sorted.length - 1);
      let cursor = minTop;
      for (const el of sorted) {
        updates.push({ id: el.id, patch: { transform: { ...el.transform, top: Math.round(cursor * 100) / 100 } } });
        cursor += el.transform.height + gap;
      }
    } else {
      for (const el of selected) {
        const nextTransform = { ...el.transform };
        if (params.mode === 'left') nextTransform.left = minLeft;
        else if (params.mode === 'center') nextTransform.left = (minLeft + maxRight - el.transform.width) / 2;
        else if (params.mode === 'right') nextTransform.left = maxRight - el.transform.width;
        else if (params.mode === 'top') nextTransform.top = minTop;
        else if (params.mode === 'middle') nextTransform.top = (minTop + maxBottom - el.transform.height) / 2;
        else if (params.mode === 'bottom') nextTransform.top = maxBottom - el.transform.height;

        nextTransform.left = Math.round(nextTransform.left * 100) / 100;
        nextTransform.top = Math.round(nextTransform.top * 100) / 100;
        updates.push({ id: el.id, patch: { transform: nextTransform } });
      }
    }

    if (updates.length === 0) return false;
    return accessor.get(ICommandService).syncExecuteCommand(UpdatePdfElementsCommand.id, {
      unitId: ctx.unitId,
      pageId: ctx.pageId,
      updates,
    });
  },
};

export type PdfDistributeDirection = 'horizontal' | 'vertical';

export interface IDistributeSelectedPdfElementsCommandParams {
  unitId?: string;
  pageId?: string;
  direction: PdfDistributeDirection;
  elementIds?: string[];
}

export const DistributeSelectedPdfElementsCommand: ICommand<IDistributeSelectedPdfElementsCommandParams> = {
  id: 'pdfs.command.distribute-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId, params?.pageId);
    if (!ctx || !params?.direction) return false;

    const rawElements = params.elementIds?.length
      ? params.elementIds
          .map((id) => ctx.unit.getElement(ctx.pageId, id))
          .filter((el): el is IPdfPageElement => Boolean(el))
      : ctx.selectionService.getSelectedElements();

    const targetElements = rawElements.filter((el) => !ctx.unit.isElementLocked(el));
    if (targetElements.length < 3) return false;

    const updates: Array<{ id: string; patch: Partial<IPdfPageElement> }> = [];

    if (params.direction === 'horizontal') {
      const sorted = [...targetElements].sort(
        (a, b) => a.transform.left - b.transform.left || a.id.localeCompare(b.id)
      );
      const minLeft = Math.min(...sorted.map((e) => e.transform.left));
      const maxRight = Math.max(...sorted.map((e) => e.transform.left + e.transform.width));
      const totalWidth = sorted.reduce((acc, el) => acc + el.transform.width, 0);
      const gap = (maxRight - minLeft - totalWidth) / (sorted.length - 1);
      let cursor = minLeft;
      for (const el of sorted) {
        updates.push({
          id: el.id,
          patch: { transform: { ...el.transform, left: Math.round(cursor * 100) / 100 } },
        });
        cursor += el.transform.width + gap;
      }
    } else if (params.direction === 'vertical') {
      const sorted = [...targetElements].sort(
        (a, b) => a.transform.top - b.transform.top || a.id.localeCompare(b.id)
      );
      const minTop = Math.min(...sorted.map((e) => e.transform.top));
      const maxBottom = Math.max(...sorted.map((e) => e.transform.top + e.transform.height));
      const totalHeight = sorted.reduce((acc, el) => acc + el.transform.height, 0);
      const gap = (maxBottom - minTop - totalHeight) / (sorted.length - 1);
      let cursor = minTop;
      for (const el of sorted) {
        updates.push({
          id: el.id,
          patch: { transform: { ...el.transform, top: Math.round(cursor * 100) / 100 } },
        });
        cursor += el.transform.height + gap;
      }
    }

    if (updates.length === 0) return false;
    return accessor.get(ICommandService).syncExecuteCommand(UpdatePdfElementsCommand.id, {
      unitId: ctx.unitId,
      pageId: ctx.pageId,
      updates,
    });
  },
};

export type PdfLayerOrderMode = 'front' | 'back' | 'forward' | 'backward';

export const ReorderPdfLayerCommand: ICommand<{
  mode: PdfLayerOrderMode;
  elementId?: string;
  unitId?: string;
  pageId?: string;
}> = {
  id: 'pdfs.command.reorder-layer',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId, params?.pageId);
    if (!ctx || !params?.mode) return false;
    const targetId = params.elementId ?? ctx.selectionService.getSelectedElementIds()[0];
    if (!targetId) return false;

    const currentOrder = ctx.unit.getPageElementsOrdered(ctx.pageId).map((e) => e.id);
    const idx = currentOrder.indexOf(targetId);
    if (idx === -1) return false;

    const nextOrder = [...currentOrder];
    nextOrder.splice(idx, 1);
    if (params.mode === 'front') nextOrder.push(targetId);
    else if (params.mode === 'back') nextOrder.unshift(targetId);
    else if (params.mode === 'forward') nextOrder.splice(Math.min(currentOrder.length - 1, idx + 1), 0, targetId);
    else if (params.mode === 'backward') nextOrder.splice(Math.max(0, idx - 1), 0, targetId);

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);

    const result = commandService.syncExecuteCommand(ReorderPdfElementOrderMutation.id, {
      unitId: ctx.unitId,
      pageId: ctx.pageId,
      order: nextOrder,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [
          {
            id: ReorderPdfElementOrderMutation.id,
            params: { unitId: ctx.unitId, pageId: ctx.pageId, order: currentOrder },
          },
        ],
        redoMutations: [
          {
            id: ReorderPdfElementOrderMutation.id,
            params: { unitId: ctx.unitId, pageId: ctx.pageId, order: nextOrder },
          },
        ],
      });
    }
    return Boolean(result);
  },
};

export const AddPdfPageCommand: ICommand<{
  unitId?: string;
  afterPageId?: string;
  index?: number;
  page?: Partial<IPdfPage>;
  onCreated?: (created: IPdfPage) => void;
}> = {
  id: 'pdfs.command.add-page',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId, params?.afterPageId);
    if (!ctx) return false;
    const order = ctx.unit.getPageOrder();
    const afterIdx = order.indexOf(ctx.pageId);
    const insertIndex =
      typeof params?.index === 'number'
        ? Math.max(0, Math.min(order.length, Math.floor(params.index)))
        : afterIdx >= 0
          ? afterIdx + 1
          : order.length;

    const newPage: IPdfPage = {
      id: params?.page?.id || `page-${generateRandomId(6)}`,
      title: params?.page?.title || `Page ${order.length + 1}`,
      backgroundColor: params?.page?.backgroundColor || '#ffffff',
      pageSize: params?.page?.pageSize,
      sourcePageNumber: params?.page?.sourcePageNumber,
      ...(params?.page?.rotation !== undefined ? { rotation: params.page.rotation } : {}),
      ...(params?.page?.cropBox ? { cropBox: Tools.deepClone(params.page.cropBox) } : {}),
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoParams = { unitId: ctx.unitId, page: newPage, index: insertIndex };
    const undoParams = { unitId: ctx.unitId, pageId: newPage.id };

    const result = commandService.syncExecuteCommand(AddPdfPageMutation.id, redoParams);
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: RemovePdfPageMutation.id, params: undoParams }],
        redoMutations: [{ id: AddPdfPageMutation.id, params: redoParams }],
      });
      ctx.selectionService.setActivePage(newPage.id);
      params?.onCreated?.(Tools.deepClone(newPage));
    }
    return Boolean(result);
  },
};

export const RemovePdfPageCommand: ICommand<{ unitId?: string; pageId?: string }> = {
  id: 'pdfs.command.remove-page',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId, params?.pageId);
    if (!ctx) return false;
    const order = ctx.unit.getPageOrder();
    if (order.length <= 1) return false;
    const targetPageId = params?.pageId ?? ctx.pageId;
    const pageIndex = order.indexOf(targetPageId);
    const page = ctx.unit.getPage(targetPageId);
    if (!page || pageIndex === -1) return false;

    const snapshot = ctx.unit.getSnapshot();
    const savedElements = Tools.deepClone(snapshot.editState.elementsByPage[targetPageId] ?? {});
    const savedOrder = [...(snapshot.editState.elementOrderByPage[targetPageId] ?? [])];

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoParams = { unitId: ctx.unitId, pageId: targetPageId };

    const result = commandService.syncExecuteCommand(RemovePdfPageMutation.id, redoParams);
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [
          {
            id: AddPdfPageMutation.id,
            params: {
              unitId: ctx.unitId,
              page: Tools.deepClone(page),
              index: pageIndex,
              elements: savedElements,
              elementOrder: savedOrder,
            },
          },
        ],
        redoMutations: [{ id: RemovePdfPageMutation.id, params: redoParams }],
      });
      const remaining = ctx.unit.getPageOrder();
      const nextPageId = remaining[Math.min(pageIndex, remaining.length - 1)];
      if (nextPageId) ctx.selectionService.setActivePage(nextPageId);
    }
    return Boolean(result);
  },
};

export const ReorderPdfPagesCommand: ICommand<{ unitId?: string; pageOrder: string[] }> = {
  id: 'pdfs.command.reorder-pages',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx || !params?.pageOrder?.length) return false;
    const previousOrder = [...ctx.unit.getPageOrder()];
    if (
      params.pageOrder.length !== previousOrder.length ||
      new Set(params.pageOrder).size !== previousOrder.length ||
      !params.pageOrder.every((id) => Boolean(ctx.unit.getPage(id)))
    ) {
      return false;
    }

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);

    const result = commandService.syncExecuteCommand(ReorderPdfPagesMutation.id, {
      unitId: ctx.unitId,
      pageOrder: params.pageOrder,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [
          { id: ReorderPdfPagesMutation.id, params: { unitId: ctx.unitId, pageOrder: previousOrder } },
        ],
        redoMutations: [
          { id: ReorderPdfPagesMutation.id, params: { unitId: ctx.unitId, pageOrder: params.pageOrder } },
        ],
      });
    }
    return Boolean(result);
  },
};

export interface IRotatePdfPageCommandParams {
  unitId?: string;
  pageId?: string;
  rotation: PdfPageRotation;
}

export const RotatePdfPageCommand: ICommand<IRotatePdfPageCommandParams> = {
  id: 'pdfs.command.rotate-page',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (params?.rotation === undefined) return false;
    const ctx = resolveContext(accessor, params.unitId, params.pageId);
    if (!ctx) return false;
    const targetPageId = params.pageId ?? ctx.pageId;
    const prevPage = ctx.unit.getPage(targetPageId);
    if (!prevPage) return false;

    const normalized = ((((params.rotation % 360) + 360) % 360) as PdfPageRotation);
    if (normalized !== 0 && normalized !== 90 && normalized !== 180 && normalized !== 270) {
      return false;
    }

    const beforePage = Tools.deepClone(prevPage);
    const afterPage: IPdfPage = {
      ...Tools.deepClone(prevPage),
      rotation: normalized,
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoParams = { unitId: ctx.unitId, pageId: targetPageId, page: afterPage };
    const undoParams = { unitId: ctx.unitId, pageId: targetPageId, page: beforePage };

    const result = commandService.syncExecuteCommand(UpdatePdfPageMutation.id, redoParams);
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfPageMutation.id, params: undoParams }],
        redoMutations: [{ id: UpdatePdfPageMutation.id, params: redoParams }],
      });
    }
    return Boolean(result);
  },
};

export interface ISetPdfPageCropBoxCommandParams {
  unitId?: string;
  pageId?: string;
  cropBox?: IPdfCropBox | IPdfCropBoxInput | null;
}

export const SetPdfPageCropBoxCommand: ICommand<ISetPdfPageCropBoxCommandParams> = {
  id: 'pdfs.command.set-page-crop-box',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId, params?.pageId);
    if (!ctx) return false;
    const targetPageId = params?.pageId ?? ctx.pageId;
    const prevPage = ctx.unit.getPage(targetPageId);
    if (!prevPage) return false;

    const beforePage = Tools.deepClone(prevPage);
    const afterPage: IPdfPage = Tools.deepClone(prevPage);
    const resolvedCrop = resolvePdfCropBoxPt(params?.cropBox ?? null);
    if (resolvedCrop && params?.cropBox) {
      const hasPtAliases =
        'leftPt' in params.cropBox ||
        'topPt' in params.cropBox ||
        'widthPt' in params.cropBox ||
        'heightPt' in params.cropBox;
      afterPage.cropBox = hasPtAliases
        ? {
            ...resolvedCrop,
            leftPt: resolvedCrop.left,
            topPt: resolvedCrop.top,
            widthPt: resolvedCrop.width,
            heightPt: resolvedCrop.height,
          }
        : resolvedCrop;
    } else {
      delete afterPage.cropBox;
    }

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoParams = { unitId: ctx.unitId, pageId: targetPageId, page: afterPage };
    const undoParams = { unitId: ctx.unitId, pageId: targetPageId, page: beforePage };

    const result = commandService.syncExecuteCommand(UpdatePdfPageMutation.id, redoParams);
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfPageMutation.id, params: undoParams }],
        redoMutations: [{ id: UpdatePdfPageMutation.id, params: redoParams }],
      });
    }
    return Boolean(result);
  },
};

export const SetPdfPageSizeCommand: ICommand<{ unitId?: string; pageSize: IPdfPageSize }> = {
  id: 'pdfs.command.set-page-size',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx || !params?.pageSize) return false;
    const prevSize = Tools.deepClone(ctx.unit.getSnapshot().document.pageSize);
    const nextSize = Tools.deepClone(params.pageSize);

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: { pageSize: nextSize },
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [
          { id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: { pageSize: prevSize } } },
        ],
        redoMutations: [
          { id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: { pageSize: nextSize } } },
        ],
      });
    }
    return Boolean(result);
  },
};

export interface IImportPdfSourceCommandParams {
  unitId?: string;
  sourceDocumentRef: IPdfSourceDocumentRef;
  pageSizes: IPdfPageSize[];
}

export const ImportPdfSourceCommand: ICommand<IImportPdfSourceCommandParams> = {
  id: 'pdfs.command.import-pdf-source',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx || !params?.sourceDocumentRef) return false;

    const prevSnapshot = ctx.unit.save();
    const existingOrder = ctx.unit.getPageOrder();
    const totalPages = Math.max(1, params.pageSizes.length || params.sourceDocumentRef.pageCount || 1);

    const nextPages: Record<string, IPdfPage> = {};
    const nextPageOrder: string[] = [];
    const nextElementsByPage = Tools.deepClone(prevSnapshot.editState.elementsByPage);
    const nextElementOrderByPage = Tools.deepClone(prevSnapshot.editState.elementOrderByPage);

    for (let i = 0; i < totalPages; i++) {
      const pid = existingOrder[i] || `page-${generateRandomId(6)}`;
      nextPageOrder.push(pid);
      nextPages[pid] = {
        id: pid,
        title: `Page ${i + 1}`,
        sourcePageNumber: i + 1,
        pageSize: params.pageSizes[i] ?? params.pageSizes[0] ?? prevSnapshot.document.pageSize,
        backgroundColor: '#ffffff',
      };
      if (!nextElementsByPage[pid]) nextElementsByPage[pid] = {};
      if (!nextElementOrderByPage[pid]) nextElementOrderByPage[pid] = [];
    }

    const nextDocument = {
      pageSize: params.pageSizes[0] ?? prevSnapshot.document.pageSize,
      pages: nextPages,
      pageOrder: nextPageOrder,
    };
    const nextEditState = {
      ...prevSnapshot.editState,
      elementsByPage: nextElementsByPage,
      elementOrderByPage: nextElementOrderByPage,
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);

    const redoPatch = {
      sourceDocumentRef: params.sourceDocumentRef,
      document: nextDocument,
      editState: nextEditState,
    };
    const undoPatch = {
      sourceDocumentRef: prevSnapshot.sourceDocumentRef ?? null,
      document: prevSnapshot.document,
      editState: prevSnapshot.editState,
    };

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
      ctx.selectionService.setActivePage(nextPageOrder[0]);
    }
    return Boolean(result);
  },
};

export const ReplacePdfSnapshotCommand: ICommand<{ unitId?: string; snapshot: IPdfUnitData }> = {
  id: 'pdfs.command.replace-snapshot',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx || !params?.snapshot) return false;

    const prev = ctx.unit.save();
    const next = Tools.deepClone(params.snapshot);

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);

    const redoPatch = {
      name: next.name,
      sourceDocumentRef: next.sourceDocumentRef ?? null,
      document: next.document,
      editState: next.editState,
      layers: next.layers ?? null,
      bookmarks: next.bookmarks ?? next.metadata?.bookmarks ?? null,
      attachments: next.attachments ?? null,
      security: next.security ?? next.metadata?.security ?? null,
      securityPermissions: next.securityPermissions ?? null,
      signatureEnvelope: next.signatureEnvelope ?? null,
      pdfACompliant: next.pdfACompliant ?? null,
      accessibilityTagged: next.accessibilityTagged ?? null,
      resourceBindings: next.resourceBindings ?? {},
      metadata: next.metadata ?? {},
      replaceMetadata: true,
    };
    const undoPatch = {
      name: prev.name,
      sourceDocumentRef: prev.sourceDocumentRef ?? null,
      document: prev.document,
      editState: prev.editState,
      layers: prev.layers ?? null,
      bookmarks: prev.bookmarks ?? prev.metadata?.bookmarks ?? null,
      attachments: prev.attachments ?? null,
      security: prev.security ?? prev.metadata?.security ?? null,
      securityPermissions: prev.securityPermissions ?? null,
      signatureEnvelope: prev.signatureEnvelope ?? null,
      pdfACompliant: prev.pdfACompliant ?? null,
      accessibilityTagged: prev.accessibilityTagged ?? null,
      resourceBindings: prev.resourceBindings ?? {},
      metadata: prev.metadata ?? {},
      replaceMetadata: true,
    };

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
      const firstPage = next.document.pageOrder[0];
      if (firstPage) ctx.selectionService.setActivePage(firstPage);
    }
    return Boolean(result);
  },
};

export const SavePdfVersionCommand: ICommand<{ unitId?: string; label?: string }> = {
  id: 'pdfs.command.save-version',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx) return false;
    return Boolean(ctx.selectionService.saveVersionSnapshot(ctx.unitId, params?.label));
  },
};

export const RestorePdfVersionCommand: ICommand<{ unitId?: string; versionId: string }> = {
  id: 'pdfs.command.restore-version',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.versionId) return false;
    const ctx = resolveContext(accessor, params.unitId);
    if (!ctx) return false;
    const ver = ctx.selectionService.getVersionSnapshot(ctx.unitId, params.versionId);
    if (!ver) return false;
    return accessor.get(ICommandService).syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
      unitId: ctx.unitId,
      snapshot: ver.snapshot,
    });
  },
};

function escapeRegExpLiteral(raw: string): string {
  return raw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

export interface ISetPdfNativeTextSpansCommandParams {
  unitId?: string;
  sourceDocumentRef?: IPdfSourceDocumentRef;
  pageSizes?: IPdfPageSize[];
  targetPageIds?: string[];
  nativeTextSpansByPage: Record<string, IPdfNativeTextSpan[]>;
}

export const SetPdfNativeTextSpansCommand: ICommand<ISetPdfNativeTextSpansCommandParams> = {
  id: 'pdfs.command.set-native-text-spans',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.nativeTextSpansByPage) return false;
    const ctx = resolveContext(accessor, params.unitId);
    if (!ctx) return false;

    const prevSnapshot = ctx.unit.save();
    const clonedSpans = Tools.deepClone(params.nativeTextSpansByPage);

    let nextDocument = Tools.deepClone(prevSnapshot.document);
    const nextElementsByPage = Tools.deepClone(prevSnapshot.editState.elementsByPage);
    const nextElementOrderByPage = Tools.deepClone(prevSnapshot.editState.elementOrderByPage);

    if (params.sourceDocumentRef) {
      const existingOrder = ctx.unit.getPageOrder();
      const totalPages = Math.max(
        1,
        params.targetPageIds?.length || params.pageSizes?.length || params.sourceDocumentRef.pageCount || 1
      );
      const nextPages: Record<string, IPdfPage> = {};
      const nextPageOrder: string[] = [];

      for (let i = 0; i < totalPages; i++) {
        const pid = params.targetPageIds?.[i] || existingOrder[i] || `page-${generateRandomId(6)}`;
        nextPageOrder.push(pid);
        nextPages[pid] = {
          id: pid,
          title: `Page ${i + 1}`,
          sourcePageNumber: i + 1,
          pageSize: params.pageSizes?.[i] ?? params.pageSizes?.[0] ?? prevSnapshot.document.pageSize,
          backgroundColor: '#ffffff',
        };
        if (!nextElementsByPage[pid]) nextElementsByPage[pid] = {};
        if (!nextElementOrderByPage[pid]) nextElementOrderByPage[pid] = [];
      }

      nextDocument = {
        ...prevSnapshot.document,
        pageSize: params.pageSizes?.[0] ?? prevSnapshot.document.pageSize,
        pages: nextPages,
        pageOrder: nextPageOrder,
      };
    }

    const nextEditState: IPdfUnitData['editState'] = {
      ...prevSnapshot.editState,
      elementsByPage: nextElementsByPage,
      elementOrderByPage: nextElementOrderByPage,
      suppressedSourceIds: [],
      nativeTextSpansByPage: clonedSpans,
    };

    const nextMetadata = {
      ...(prevSnapshot.metadata ?? {}),
      nativeTextSpansByPage: Tools.deepClone(clonedSpans),
    };

    const redoPatch = {
      ...(params.sourceDocumentRef ? { sourceDocumentRef: params.sourceDocumentRef } : {}),
      document: nextDocument,
      editState: nextEditState,
      metadata: nextMetadata,
      replaceMetadata: true,
    };

    const undoPatch = {
      ...(params.sourceDocumentRef ? { sourceDocumentRef: prevSnapshot.sourceDocumentRef ?? null } : {}),
      document: prevSnapshot.document,
      editState: prevSnapshot.editState,
      metadata: prevSnapshot.metadata ?? {},
      replaceMetadata: true,
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });

    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
      if (nextDocument.pageOrder[0]) {
        ctx.selectionService.setActivePage(nextDocument.pageOrder[0]);
      }
    }
    return Boolean(result);
  },
};

export interface IReplacePdfNativeTextCommandParams {
  unitId?: string;
  spanId: string;
  newText: string;
  style?: Partial<IPdfTextStyle>;
  newElementId?: string;
}

export const ReplacePdfNativeTextCommand: ICommand<IReplacePdfNativeTextCommandParams> = {
  id: 'pdfs.command.replace-native-text',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spanId) return false;
    const ctx = resolveContext(accessor, params.unitId);
    if (!ctx) return false;

    const prevSnapshot = ctx.unit.save();
    const rawSpansMap =
      prevSnapshot.metadata?.nativeTextSpansByPage ?? prevSnapshot.editState.nativeTextSpansByPage ?? {};
    const nextSpansMap = Tools.deepClone(rawSpansMap);
    const suppressedSet = new Set(prevSnapshot.editState.suppressedSourceIds ?? []);

    let matchedSpan: IPdfNativeTextSpan | null = null;
    let matchedPageId: string | null = null;

    for (const [pageId, spans] of Object.entries(nextSpansMap)) {
      const hit = spans.find((s) => s.id === params.spanId && !s.suppressed && !suppressedSet.has(s.id));
      if (hit) {
        hit.suppressed = true;
        matchedSpan = hit;
        matchedPageId = hit.pageId || pageId;
        break;
      }
    }

    if (!matchedSpan || !matchedPageId || !ctx.unit.getPage(matchedPageId)) {
      return false;
    }

    suppressedSet.add(matchedSpan.id);

    const newElementId = params.newElementId || `el-${generateRandomId(6)}`;
    const promotedTextEl: IPdfTextElement = {
      id: newElementId,
      type: PdfElementType.TEXT,
      name: 'Promoted Native Text',
      content: params.newText,
      metadata: {
        promotedFromNativeSpanId: matchedSpan.id,
      },
      transform: {
        left: matchedSpan.left,
        top: matchedSpan.top,
        width: matchedSpan.width,
        height: matchedSpan.height,
        angle: 0,
      },
      style: {
        fontFamily: 'Inter, PingFang SC, Microsoft YaHei, sans-serif',
        fontSize: matchedSpan.fontSize,
        fontWeight: 'normal',
        color: '#1B1C1F',
        backgroundColor: '#ffffff',
        textAlign: 'left',
        verticalAlign: 'middle',
        lineHeight: 1.2,
        padding: 0,
        ...(params.style ?? {}),
      },
    };

    const nextElementsByPage = Tools.deepClone(prevSnapshot.editState.elementsByPage);
    const nextElementOrderByPage = Tools.deepClone(prevSnapshot.editState.elementOrderByPage);
    if (!nextElementsByPage[matchedPageId]) nextElementsByPage[matchedPageId] = {};
    if (!nextElementOrderByPage[matchedPageId]) nextElementOrderByPage[matchedPageId] = [];
    nextElementsByPage[matchedPageId][newElementId] = promotedTextEl;
    nextElementOrderByPage[matchedPageId] = [
      ...nextElementOrderByPage[matchedPageId].filter((id) => id !== newElementId),
      newElementId,
    ];

    const nextEditState: IPdfUnitData['editState'] = {
      ...prevSnapshot.editState,
      elementsByPage: nextElementsByPage,
      elementOrderByPage: nextElementOrderByPage,
      suppressedSourceIds: Array.from(suppressedSet),
      nativeTextSpansByPage: Tools.deepClone(nextSpansMap),
    };

    const nextMetadata = {
      ...(prevSnapshot.metadata ?? {}),
      nativeTextSpansByPage: Tools.deepClone(nextSpansMap),
    };

    const redoPatch = {
      editState: nextEditState,
      metadata: nextMetadata,
      replaceMetadata: true,
    };
    const undoPatch = {
      editState: prevSnapshot.editState,
      metadata: prevSnapshot.metadata ?? {},
      replaceMetadata: true,
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });

    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
      ctx.selectionService.setActivePage(matchedPageId);
      ctx.selectionService.selectElements([newElementId]);
    }
    return Boolean(result);
  },
};

export interface IFindAndReplacePdfTextCommandParams {
  unitId?: string;
  query: string;
  replacement: string;
  matchCase?: boolean;
  includeNativeText?: boolean;
  onResult?: (replacedCount: number) => void;
}

export const FindAndReplacePdfTextCommand: ICommand<IFindAndReplacePdfTextCommandParams> = {
  id: 'pdfs.command.find-and-replace-text',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.query) {
      params?.onResult?.(0);
      return false;
    }
    const ctx = resolveContext(accessor, params.unitId);
    if (!ctx) {
      params.onResult?.(0);
      return false;
    }

    const prevSnapshot = ctx.unit.save();
    const re = new RegExp(escapeRegExpLiteral(params.query), params.matchCase ? 'g' : 'gi');
    const includeNative = params.includeNativeText !== false;

    const nextElementsByPage = Tools.deepClone(prevSnapshot.editState.elementsByPage);
    const nextElementOrderByPage = Tools.deepClone(prevSnapshot.editState.elementOrderByPage);
    const rawSpansMap =
      prevSnapshot.metadata?.nativeTextSpansByPage ?? prevSnapshot.editState.nativeTextSpansByPage ?? {};
    const nextSpansMap = Tools.deepClone(rawSpansMap);
    const suppressedSet = new Set(prevSnapshot.editState.suppressedSourceIds ?? []);

    let totalReplacements = 0;

    for (const pageId of prevSnapshot.document.pageOrder) {
      if (!nextElementsByPage[pageId]) nextElementsByPage[pageId] = {};
      if (!nextElementOrderByPage[pageId]) {
        nextElementOrderByPage[pageId] = Object.keys(nextElementsByPage[pageId]);
      }

      // 1. Replace inside existing TEXT elements
      for (const elId of nextElementOrderByPage[pageId]) {
        const el = nextElementsByPage[pageId][elId];
        if (!el || el.type !== PdfElementType.TEXT) continue;

        let spanReplacedInEl = 0;
        if (el.richSpans?.length) {
          const updatedSpans: IPdfRichTextSpan[] = el.richSpans.map((sp) => {
            const hits = (sp.text.match(re) ?? []).length;
            if (hits > 0) {
              spanReplacedInEl += hits;
              return { ...sp, text: sp.text.replace(re, () => params.replacement) };
            }
            return sp;
          });
          if (spanReplacedInEl > 0) {
            el.richSpans = updatedSpans;
            el.content = el.content.replace(re, () => params.replacement);
            totalReplacements += spanReplacedInEl;
            continue;
          }
        }

        const contentHits = (el.content.match(re) ?? []).length;
        if (contentHits > 0) {
          el.content = el.content.replace(re, () => params.replacement);
          totalReplacements += contentHits;
        }
      }

      // 2. Promote & replace matching native text spans when enabled
      if (includeNative) {
        const pageSpans = nextSpansMap[pageId] ?? [];
        for (const span of pageSpans) {
          if (span.suppressed || suppressedSet.has(span.id)) continue;
          const spanHits = (span.text.match(re) ?? []).length;
          if (spanHits <= 0) continue;

          totalReplacements += spanHits;
          span.suppressed = true;
          suppressedSet.add(span.id);

          const promotedId = `el-${generateRandomId(6)}`;
          const promotedEl: IPdfTextElement = {
            id: promotedId,
            type: PdfElementType.TEXT,
            name: 'Promoted Native Text',
            content: span.text.replace(re, () => params.replacement),
            metadata: {
              promotedFromNativeSpanId: span.id,
            },
            transform: {
              left: span.left,
              top: span.top,
              width: span.width,
              height: span.height,
              angle: 0,
            },
            style: {
              fontFamily: 'Inter, PingFang SC, Microsoft YaHei, sans-serif',
              fontSize: span.fontSize,
              fontWeight: 'normal',
              color: '#1B1C1F',
              backgroundColor: '#ffffff',
              textAlign: 'left',
              verticalAlign: 'middle',
              lineHeight: 1.2,
              padding: 0,
            },
          };
          nextElementsByPage[pageId][promotedId] = promotedEl;
          nextElementOrderByPage[pageId].push(promotedId);
        }
      }
    }

    params.onResult?.(totalReplacements);
    if (totalReplacements === 0) {
      return false;
    }

    const nextEditState: IPdfUnitData['editState'] = {
      ...prevSnapshot.editState,
      elementsByPage: nextElementsByPage,
      elementOrderByPage: nextElementOrderByPage,
      suppressedSourceIds: Array.from(suppressedSet),
      nativeTextSpansByPage: Tools.deepClone(nextSpansMap),
    };
    const nextMetadata = {
      ...(prevSnapshot.metadata ?? {}),
      nativeTextSpansByPage: Tools.deepClone(nextSpansMap),
    };

    const redoPatch = {
      editState: nextEditState,
      metadata: nextMetadata,
      replaceMetadata: true,
    };
    const undoPatch = {
      editState: prevSnapshot.editState,
      metadata: prevSnapshot.metadata ?? {},
      replaceMetadata: true,
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });

    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
    }
    return Boolean(result);
  },
};

export interface ISetPdfBookmarksCommandParams {
  unitId?: string;
  bookmarks: IPdfBookmarkItem[];
}

export const SetPdfBookmarksCommand: ICommand<ISetPdfBookmarksCommandParams> = {
  id: 'pdfs.command.set-bookmarks',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx || !Array.isArray(params?.bookmarks)) return false;

    const prevSnap = ctx.unit.save();
    const prevBookmarks = Tools.deepClone(prevSnap.bookmarks ?? prevSnap.metadata?.bookmarks ?? []);
    const nextBookmarks = Tools.deepClone(params.bookmarks);
    const prevMetadata = Tools.deepClone(prevSnap.metadata ?? {});
    const nextMetadata = {
      ...Tools.deepClone(prevMetadata),
      bookmarks: Tools.deepClone(nextBookmarks),
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoPatch = {
      bookmarks: nextBookmarks,
      metadata: nextMetadata,
      replaceMetadata: true,
    };
    const undoPatch = {
      bookmarks: prevSnap.bookmarks !== undefined || prevSnap.metadata?.bookmarks !== undefined ? prevBookmarks : null,
      metadata: prevMetadata,
      replaceMetadata: true,
    };

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
    }
    return Boolean(result);
  },
};

export interface ISetPdfBatesConfigCommandParams {
  unitId?: string;
  batesConfig?: IPdfBatesConfig;
}

export const SetPdfBatesConfigCommand: ICommand<ISetPdfBatesConfigCommandParams> = {
  id: 'pdfs.command.set-bates-config',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx) return false;

    const prevMetadata = Tools.deepClone(ctx.unit.save().metadata ?? {});
    const nextMetadata = Tools.deepClone(prevMetadata);
    if (params?.batesConfig) {
      nextMetadata.batesConfig = Tools.deepClone(params.batesConfig);
    } else {
      delete nextMetadata.batesConfig;
    }

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoPatch = { metadata: nextMetadata, replaceMetadata: true };
    const undoPatch = { metadata: prevMetadata, replaceMetadata: true };

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
    }
    return Boolean(result);
  },
};

export interface IAddPdfLayerCommandParams {
  unitId?: string;
  layer: Partial<IPdfLayer> & { name: string };
  onCreated?: (created: IPdfLayer) => void;
}

export const AddPdfLayerCommand: ICommand<IAddPdfLayerCommandParams> = {
  id: 'pdfs.command.add-layer',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx || !params?.layer?.name?.trim()) return false;

    const prevLayers = Tools.deepClone(ctx.unit.getLayers());
    const newLayer: IPdfLayer = {
      id: params.layer.id || `layer-${generateRandomId(6)}`,
      name: params.layer.name.trim(),
      visible: params.layer.visible ?? true,
      locked: Boolean(params.layer.locked ?? false),
      printable: params.layer.printable ?? true,
    };
    const nextLayers = [...prevLayers.filter((l) => l.id !== newLayer.id), newLayer];

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoPatch = { layers: nextLayers };
    const undoPatch = { layers: prevLayers.length > 0 ? prevLayers : null };

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
      params.onCreated?.(Tools.deepClone(newLayer));
    }
    return Boolean(result);
  },
};

export interface IUpdatePdfLayerCommandParams {
  unitId?: string;
  layerId: string;
  patch: Partial<Omit<IPdfLayer, 'id'>>;
}

export const UpdatePdfLayerCommand: ICommand<IUpdatePdfLayerCommandParams> = {
  id: 'pdfs.command.update-layer',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx || !params?.layerId || !params?.patch) return false;

    const prevLayers = Tools.deepClone(ctx.unit.getLayers());
    const targetIdx = prevLayers.findIndex((l) => l.id === params.layerId);
    if (targetIdx === -1) return false;

    const nextLayers = Tools.deepClone(prevLayers);
    nextLayers[targetIdx] = {
      ...nextLayers[targetIdx],
      ...Tools.deepClone(params.patch),
      id: params.layerId,
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoPatch = { layers: nextLayers };
    const undoPatch = { layers: prevLayers };

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
    }
    return Boolean(result);
  },
};

export interface IRemovePdfLayerCommandParams {
  unitId?: string;
  layerId: string;
}

export const RemovePdfLayerCommand: ICommand<IRemovePdfLayerCommandParams> = {
  id: 'pdfs.command.remove-layer',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx || !params?.layerId) return false;

    const prevSnap = ctx.unit.save();
    const prevLayers = Tools.deepClone(prevSnap.layers ?? []);
    if (!prevLayers.some((l) => l.id === params.layerId)) return false;

    const nextLayers = prevLayers.filter((l) => l.id !== params.layerId);
    const nextEditState = Tools.deepClone(prevSnap.editState);
    for (const pageMap of Object.values(nextEditState.elementsByPage)) {
      for (const el of Object.values(pageMap)) {
        if (el.layerId === params.layerId) {
          delete el.layerId;
        }
      }
    }

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoPatch = {
      layers: nextLayers.length > 0 ? nextLayers : null,
      editState: nextEditState,
    };
    const undoPatch = {
      layers: prevLayers,
      editState: prevSnap.editState,
    };

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
    }
    return Boolean(result);
  },
};

export interface IAssignPdfElementLayerCommandParams {
  unitId?: string;
  pageId?: string;
  elementIds: string[];
  layerId?: string;
}

export const AssignPdfElementLayerCommand: ICommand<IAssignPdfElementLayerCommandParams> = {
  id: 'pdfs.command.assign-element-layer',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId, params?.pageId);
    if (!ctx || !params?.elementIds?.length) return false;

    const prevSnap = ctx.unit.save();
    if (params.layerId && !(prevSnap.layers ?? []).some((l) => l.id === params.layerId)) {
      return false;
    }

    const idSet = new Set(params.elementIds);
    const targetPages = params.pageId ? [params.pageId] : prevSnap.document.pageOrder;
    const nextEditState = Tools.deepClone(prevSnap.editState);
    let touched = 0;

    for (const pid of targetPages) {
      const pageMap = nextEditState.elementsByPage[pid];
      if (!pageMap) continue;
      for (const [elId, el] of Object.entries(pageMap)) {
        if (!idSet.has(elId)) continue;
        if (params.layerId) {
          el.layerId = params.layerId;
        } else {
          delete el.layerId;
        }
        touched++;
      }
    }

    if (touched === 0) return false;

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoPatch = { editState: nextEditState };
    const undoPatch = { editState: prevSnap.editState };

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
    }
    return Boolean(result);
  },
};

export interface ISetPdfHeaderFooterConfigCommandParams {
  unitId?: string;
  headerFooterConfig?: IPdfHeaderFooterConfig;
}

export const SetPdfHeaderFooterConfigCommand: ICommand<ISetPdfHeaderFooterConfigCommandParams> = {
  id: 'pdfs.command.set-header-footer-config',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx) return false;

    const prevMetadata = Tools.deepClone(ctx.unit.save().metadata ?? {});
    const nextMetadata = Tools.deepClone(prevMetadata);
    if (params?.headerFooterConfig) {
      nextMetadata.headerFooterConfig = Tools.deepClone(params.headerFooterConfig);
    } else {
      delete nextMetadata.headerFooterConfig;
    }

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoPatch = { metadata: nextMetadata, replaceMetadata: true };
    const undoPatch = { metadata: prevMetadata, replaceMetadata: true };

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
    }
    return Boolean(result);
  },
};

export interface ISetPdfWatermarkConfigCommandParams {
  unitId?: string;
  watermarkConfig?: IPdfWatermarkConfig;
}

export const SetPdfWatermarkConfigCommand: ICommand<ISetPdfWatermarkConfigCommandParams> = {
  id: 'pdfs.command.set-watermark-config',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx) return false;

    const prevMetadata = Tools.deepClone(ctx.unit.save().metadata ?? {});
    const nextMetadata = Tools.deepClone(prevMetadata);
    if (params?.watermarkConfig) {
      nextMetadata.watermarkConfig = Tools.deepClone(params.watermarkConfig);
      if (params.watermarkConfig.text !== undefined) {
        nextMetadata.watermarkText = params.watermarkConfig.enabled === false ? '' : params.watermarkConfig.text;
      }
    } else {
      delete nextMetadata.watermarkConfig;
    }

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoPatch = { metadata: nextMetadata, replaceMetadata: true };
    const undoPatch = { metadata: prevMetadata, replaceMetadata: true };

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
    }
    return Boolean(result);
  },
};

export interface ISetPdfAttachmentsCommandParams {
  unitId?: string;
  attachments: IPdfAttachment[];
}

export const SetPdfAttachmentsCommand: ICommand<ISetPdfAttachmentsCommandParams> = {
  id: 'pdfs.command.set-attachments',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx || !Array.isArray(params?.attachments)) return false;

    const prevSnap = ctx.unit.save();
    const prevAttachments = Tools.deepClone(prevSnap.attachments ?? prevSnap.metadata?.attachments ?? []);
    const nextAttachments = Tools.deepClone(params.attachments);
    const prevMetadata = Tools.deepClone(prevSnap.metadata ?? {});
    const nextMetadata = Tools.deepClone(prevMetadata);
    if (nextAttachments.length > 0) {
      nextMetadata.attachments = Tools.deepClone(nextAttachments);
    } else {
      delete nextMetadata.attachments;
    }

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoPatch = {
      attachments: nextAttachments.length > 0 ? nextAttachments : null,
      metadata: nextMetadata,
      replaceMetadata: true,
    };
    const undoPatch = {
      attachments: prevAttachments.length > 0 ? prevAttachments : null,
      metadata: prevMetadata,
      replaceMetadata: true,
    };

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
    }
    return Boolean(result);
  },
};

export interface ISetPdfSecurityConfigCommandParams {
  unitId?: string;
  security?: IPdfSecurityConfig | null;
}

export const SetPdfSecurityConfigCommand: ICommand<ISetPdfSecurityConfigCommandParams> = {
  id: 'pdfs.command.set-security-config',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId);
    if (!ctx) return false;

    const prevSnap = ctx.unit.save();
    const prevSecurity = prevSnap.security ?? prevSnap.metadata?.security ?? null;
    const nextSecurity = params?.security ? Tools.deepClone(params.security) : null;
    const prevMetadata = Tools.deepClone(prevSnap.metadata ?? {});
    const nextMetadata = Tools.deepClone(prevMetadata);
    if (nextSecurity) {
      nextMetadata.security = Tools.deepClone(nextSecurity);
    } else {
      delete nextMetadata.security;
    }

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoPatch = {
      security: nextSecurity,
      metadata: nextMetadata,
      replaceMetadata: true,
    };
    const undoPatch = {
      security: prevSecurity ? Tools.deepClone(prevSecurity) : null,
      metadata: prevMetadata,
      replaceMetadata: true,
    };

    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId: ctx.unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId: ctx.unitId, patch: redoPatch } }],
      });
    }
    return Boolean(result);
  },
};

export interface IUpdatePdfPagePropsCommandParams {
  unitId?: string;
  pageId?: string;
  patch: Partial<Omit<IPdfPage, 'id'>>;
}

export const UpdatePdfPagePropsCommand: ICommand<IUpdatePdfPagePropsCommandParams> = {
  id: 'pdfs.command.update-page-props',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.patch || typeof params.patch !== 'object') return false;
    const ctx = resolveContext(accessor, params.unitId, params.pageId);
    if (!ctx) return false;
    const targetPageId = params.pageId ?? ctx.pageId;
    const prevPage = ctx.unit.getPage(targetPageId);
    if (!prevPage) return false;

    const beforePage = Tools.deepClone(prevPage);
    const afterPage: IPdfPage = {
      ...Tools.deepClone(prevPage),
      ...Tools.deepClone(params.patch),
      id: targetPageId,
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoParams = { unitId: ctx.unitId, pageId: targetPageId, page: afterPage };
    const undoParams = { unitId: ctx.unitId, pageId: targetPageId, page: beforePage };

    const result = commandService.syncExecuteCommand(UpdatePdfPageMutation.id, redoParams);
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfPageMutation.id, params: undoParams }],
        redoMutations: [{ id: UpdatePdfPageMutation.id, params: redoParams }],
      });
    }
    return Boolean(result);
  },
};

export interface IUpdatePdfUnitPropsCommandParams {
  unitId?: string;
  patch?: IPdfUnitPropsPatch;
  /** Legacy fallback alias when `patch` is omitted */
  props?: IPdfUnitPropsPatch;
}

export const UpdatePdfUnitPropsCommand: ICommand<IUpdatePdfUnitPropsCommandParams> = {
  id: 'pdfs.command.update-unit-props',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params || typeof params !== 'object') return false;
    const rawPatch = params.patch ?? (params as { props?: IPdfUnitPropsPatch }).props;
    if (!rawPatch || typeof rawPatch !== 'object') return false;

    const instanceService = accessor.get(IUniverInstanceService);
    const unit = params.unitId
      ? instanceService.getUnit<PdfUnitModel>(params.unitId, UniverInstanceType.UNIVER_PDF)
      : instanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF);
    if (!unit) return false;

    const unitId = unit.getUnitId();
    const prevSnap = unit.save();
    const redoPatch = Tools.deepClone(rawPatch);
    const undoPatch: IPdfUnitPropsPatch = {};

    if (rawPatch.name !== undefined) {
      undoPatch.name = prevSnap.name;
    }
    if (rawPatch.pageSize !== undefined) {
      undoPatch.pageSize = Tools.deepClone(prevSnap.document.pageSize);
    }
    if (rawPatch.sourceDocumentRef !== undefined) {
      undoPatch.sourceDocumentRef = prevSnap.sourceDocumentRef
        ? Tools.deepClone(prevSnap.sourceDocumentRef)
        : null;
    }
    if (rawPatch.resourceBindings !== undefined) {
      undoPatch.resourceBindings = Tools.deepClone(prevSnap.resourceBindings ?? {});
      undoPatch.replaceResourceBindings = true;
    }
    if (rawPatch.metadata !== undefined) {
      undoPatch.metadata = Tools.deepClone(prevSnap.metadata ?? {});
      undoPatch.replaceMetadata = true;
    }
    if (rawPatch.document !== undefined) {
      undoPatch.document = Tools.deepClone(prevSnap.document);
    }
    if (rawPatch.editState !== undefined) {
      undoPatch.editState = Tools.deepClone(prevSnap.editState);
    }
    if (rawPatch.layers !== undefined) {
      undoPatch.layers = prevSnap.layers ? Tools.deepClone(prevSnap.layers) : null;
    }
    if (rawPatch.bookmarks !== undefined) {
      const prevBm = prevSnap.bookmarks ?? prevSnap.metadata?.bookmarks;
      undoPatch.bookmarks = prevBm ? Tools.deepClone(prevBm) : null;
    }
    if (rawPatch.attachments !== undefined) {
      undoPatch.attachments = prevSnap.attachments ? Tools.deepClone(prevSnap.attachments) : null;
    }
    if (rawPatch.security !== undefined) {
      const prevSec = prevSnap.security ?? prevSnap.metadata?.security;
      undoPatch.security = prevSec ? Tools.deepClone(prevSec) : null;
    }
    if (rawPatch.securityPermissions !== undefined) {
      undoPatch.securityPermissions = prevSnap.securityPermissions
        ? Tools.deepClone(prevSnap.securityPermissions)
        : null;
    }
    if (rawPatch.signatureEnvelope !== undefined) {
      undoPatch.signatureEnvelope = prevSnap.signatureEnvelope
        ? Tools.deepClone(prevSnap.signatureEnvelope)
        : null;
    }
    if (rawPatch.pdfACompliant !== undefined) {
      undoPatch.pdfACompliant = prevSnap.pdfACompliant ?? null;
    }
    if (rawPatch.accessibilityTagged !== undefined) {
      undoPatch.accessibilityTagged = prevSnap.accessibilityTagged ?? null;
    }

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const result = commandService.syncExecuteCommand(UpdatePdfUnitPropsMutation.id, {
      unitId,
      patch: redoPatch,
    });
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: unitId,
        undoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId, patch: undoPatch } }],
        redoMutations: [{ id: UpdatePdfUnitPropsMutation.id, params: { unitId, patch: redoPatch } }],
      });
    }
    return Boolean(result);
  },
};

function resolveAnnotationTarget(
  unit: PdfUnitModel,
  preferredPageId: string,
  elementId: string
): { pageId: string; element: IPdfAnnotationElement } | null {
  const direct = unit.getElement(preferredPageId, elementId);
  if (direct && direct.type === PdfElementType.ANNOTATION) {
    return { pageId: preferredPageId, element: direct };
  }
  for (const pid of unit.getPageOrder()) {
    const found = unit.getElement(pid, elementId);
    if (found && found.type === PdfElementType.ANNOTATION) {
      return { pageId: pid, element: found };
    }
  }
  return null;
}

export interface IAddPdfAnnotationReplyCommandParams {
  unitId?: string;
  pageId?: string;
  elementId: string;
  reply?: Partial<IPdfAnnotationReply> & { content: string };
  id?: string;
  author?: string;
  content?: string;
  createdAt?: string;
  onCreated?: (reply: IPdfAnnotationReply) => void;
}

export const AddPdfAnnotationReplyCommand: ICommand<IAddPdfAnnotationReplyCommandParams> = {
  id: 'pdfs.command.add-annotation-reply',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.elementId) return false;
    const rawContent = (params.reply?.content ?? params.content ?? '').trim();
    if (!rawContent) return false;

    const ctx = resolveContext(accessor, params.unitId, params.pageId);
    if (!ctx) return false;
    const target = resolveAnnotationTarget(ctx.unit, ctx.pageId, params.elementId);
    if (!target) return false;

    const newReply: IPdfAnnotationReply = {
      id: params.reply?.id || params.id || `reply-${generateRandomId(6)}`,
      author: (params.reply?.author ?? params.author ?? 'Reviewer').trim() || 'Reviewer',
      content: rawContent,
      createdAt: params.reply?.createdAt || params.createdAt || new Date().toISOString(),
    };

    const beforeEl = Tools.deepClone(target.element);
    const afterEl: IPdfAnnotationElement = {
      ...Tools.deepClone(target.element),
      replies: [...Tools.deepClone(target.element.replies ?? []), Tools.deepClone(newReply)],
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoParams = {
      unitId: ctx.unitId,
      pageId: target.pageId,
      updates: [{ id: target.element.id, element: afterEl }],
    };
    const undoParams = {
      unitId: ctx.unitId,
      pageId: target.pageId,
      updates: [{ id: target.element.id, element: beforeEl }],
    };

    const result = commandService.syncExecuteCommand(UpdatePdfElementsMutation.id, redoParams);
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfElementsMutation.id, params: undoParams }],
        redoMutations: [{ id: UpdatePdfElementsMutation.id, params: redoParams }],
      });
      params.onCreated?.(Tools.deepClone(newReply));
    }
    return Boolean(result);
  },
};

export interface IDeletePdfAnnotationReplyCommandParams {
  unitId?: string;
  pageId?: string;
  elementId: string;
  replyId: string;
}

export const DeletePdfAnnotationReplyCommand: ICommand<IDeletePdfAnnotationReplyCommandParams> = {
  id: 'pdfs.command.delete-annotation-reply',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.elementId || !params?.replyId) return false;
    const ctx = resolveContext(accessor, params.unitId, params.pageId);
    if (!ctx) return false;
    const target = resolveAnnotationTarget(ctx.unit, ctx.pageId, params.elementId);
    if (!target) return false;

    const prevReplies = target.element.replies ?? [];
    if (!prevReplies.some((r) => r.id === params.replyId)) {
      return false;
    }

    const beforeEl = Tools.deepClone(target.element);
    const afterEl: IPdfAnnotationElement = {
      ...Tools.deepClone(target.element),
      replies: Tools.deepClone(prevReplies.filter((r) => r.id !== params.replyId)),
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoParams = {
      unitId: ctx.unitId,
      pageId: target.pageId,
      updates: [{ id: target.element.id, element: afterEl }],
    };
    const undoParams = {
      unitId: ctx.unitId,
      pageId: target.pageId,
      updates: [{ id: target.element.id, element: beforeEl }],
    };

    const result = commandService.syncExecuteCommand(UpdatePdfElementsMutation.id, redoParams);
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfElementsMutation.id, params: undoParams }],
        redoMutations: [{ id: UpdatePdfElementsMutation.id, params: redoParams }],
      });
    }
    return Boolean(result);
  },
};

const VALID_ANNOTATION_REVIEW_STATUSES = new Set<PdfAnnotationReviewStatus>([
  'open',
  'accepted',
  'rejected',
  'completed',
  'cancelled',
]);

export interface ISetPdfAnnotationReviewStatusCommandParams {
  unitId?: string;
  pageId?: string;
  elementId: string;
  reviewStatus: PdfAnnotationReviewStatus;
}

export const SetPdfAnnotationReviewStatusCommand: ICommand<ISetPdfAnnotationReviewStatusCommandParams> = {
  id: 'pdfs.command.set-annotation-review-status',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.elementId || !VALID_ANNOTATION_REVIEW_STATUSES.has(params.reviewStatus)) {
      return false;
    }
    const ctx = resolveContext(accessor, params.unitId, params.pageId);
    if (!ctx) return false;
    const target = resolveAnnotationTarget(ctx.unit, ctx.pageId, params.elementId);
    if (!target) return false;

    const beforeEl = Tools.deepClone(target.element);
    const afterEl: IPdfAnnotationElement = {
      ...Tools.deepClone(target.element),
      reviewStatus: params.reviewStatus,
      status: params.reviewStatus,
    };

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoParams = {
      unitId: ctx.unitId,
      pageId: target.pageId,
      updates: [{ id: target.element.id, element: afterEl }],
    };
    const undoParams = {
      unitId: ctx.unitId,
      pageId: target.pageId,
      updates: [{ id: target.element.id, element: beforeEl }],
    };

    const result = commandService.syncExecuteCommand(UpdatePdfElementsMutation.id, redoParams);
    if (result) {
      undoRedoService.pushUndoRedo({
        unitID: ctx.unitId,
        undoMutations: [{ id: UpdatePdfElementsMutation.id, params: undoParams }],
        redoMutations: [{ id: UpdatePdfElementsMutation.id, params: redoParams }],
      });
    }
    return Boolean(result);
  },
};

export interface IAutoDetectPdfFormFieldsCommandParams {
  unitId?: string;
  /** Optional explicit 0-based page index */
  pageIndex?: number;
  /** Optional explicit page ID */
  pageId?: string;
  /** Detection scope (`'all'` default when neither `pageIndex` nor `pageId` is provided, or `'page'` for active page only) */
  scope?: 'page' | 'all';
  /** Optional callback receiving all newly detected & inserted interactive form elements */
  onDetected?: (elements: IPdfPageElement[]) => void;
}

export const AutoDetectPdfFormFieldsCommand: ICommand<IAutoDetectPdfFormFieldsCommandParams> = {
  id: 'pdfs.command.auto-detect-form-fields',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId, params?.pageId);
    if (!ctx) {
      params?.onDetected?.([]);
      return false;
    }

    const pageOrder = ctx.unit.getPageOrder();
    let targetIndices: number[] = [];

    if (typeof params?.pageIndex === 'number' && Number.isInteger(params.pageIndex)) {
      if (params.pageIndex >= 0 && params.pageIndex < pageOrder.length) {
        targetIndices = [params.pageIndex];
      }
    } else if (params?.pageId) {
      const idx = pageOrder.indexOf(params.pageId);
      if (idx >= 0) targetIndices = [idx];
    } else if (params?.scope === 'page') {
      const activeIdx = pageOrder.indexOf(ctx.pageId);
      targetIndices = [activeIdx >= 0 ? activeIdx : 0];
    } else {
      targetIndices = pageOrder.map((_, idx) => idx);
    }

    if (targetIndices.length === 0) {
      params?.onDetected?.([]);
      return false;
    }

    const workingSnapshot = ctx.unit.save();
    const detectedByPage: Array<{ pageId: string; elements: IPdfPageElement[] }> = [];
    const allDetected: IPdfPageElement[] = [];

    for (const pIdx of targetIndices) {
      const pid = pageOrder[pIdx];
      if (!pid) continue;
      const detected = detectFormFieldsFromPageSpans(workingSnapshot, pIdx);
      if (detected.length > 0) {
        detectedByPage.push({ pageId: pid, elements: detected });
        allDetected.push(...detected);
        if (!workingSnapshot.editState.elementsByPage[pid]) {
          workingSnapshot.editState.elementsByPage[pid] = {};
        }
        if (!workingSnapshot.editState.elementOrderByPage[pid]) {
          workingSnapshot.editState.elementOrderByPage[pid] = [];
        }
        for (const el of detected) {
          workingSnapshot.editState.elementsByPage[pid][el.id] = Tools.deepClone(el);
          workingSnapshot.editState.elementOrderByPage[pid].push(el.id);
        }
      }
    }

    if (allDetected.length === 0) {
      params?.onDetected?.([]);
      return false;
    }

    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const redoMutations: Array<{ id: string; params: Record<string, unknown> }> = [];
    const undoMutations: Array<{ id: string; params: Record<string, unknown> }> = [];

    for (const group of detectedByPage) {
      for (const el of group.elements) {
        const addParams = {
          unitId: ctx.unitId,
          pageId: group.pageId,
          element: Tools.deepClone(el),
        };
        commandService.syncExecuteCommand(AddPdfElementMutation.id, addParams);
        redoMutations.push({ id: AddPdfElementMutation.id, params: addParams });
      }
      undoMutations.unshift({
        id: RemovePdfElementsMutation.id,
        params: {
          unitId: ctx.unitId,
          pageId: group.pageId,
          elementIds: group.elements.map((e) => e.id),
        },
      });
    }

    undoRedoService.pushUndoRedo({
      unitID: ctx.unitId,
      undoMutations,
      redoMutations,
    });

    const firstGroup = detectedByPage[0];
    if (firstGroup) {
      ctx.selectionService.setActivePage(firstGroup.pageId);
      ctx.selectionService.selectElements(firstGroup.elements.map((e) => e.id));
    }

    params?.onDetected?.(Tools.deepClone(allDetected));
    return true;
  },
};
