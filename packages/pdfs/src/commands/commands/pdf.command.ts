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
import type { PdfUnitModel } from '../../models/pdf-unit-model';
import { IPdfSelectionService } from '../../services/pdf-selection.service';
import {
  type IPdfPage,
  type IPdfPageElement,
  type IPdfPageSize,
  type IPdfSourceDocumentRef,
  type IPdfUnitData,
  PdfElementType,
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
  UpdatePdfUnitPropsMutation,
} from '../mutations/pdf.mutation';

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
    ...(partial?.required !== undefined ? { required: partial.required } : {}),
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
        autoFitFontSize: (partial as any)?.autoFitFontSize,
        minFontSize: (partial as any)?.minFontSize,
        ...((partial as any)?.richSpans ? { richSpans: (partial as any).richSpans } : {}),
        ...((partial as any)?.columns ? { columns: (partial as any).columns } : {}),
        ...((partial as any)?.columnGapPt !== undefined ? { columnGapPt: (partial as any).columnGapPt } : {}),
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
        bindingField: partial?.bindingField ?? 'items',
        transform: {
          ...baseTransform,
          width: partial?.transform?.width ?? 450,
          height: partial?.transform?.height ?? 140,
        },
        headerHeight: (partial as any)?.headerHeight ?? 26,
        rowHeight: (partial as any)?.rowHeight ?? 24,
        borderColor: (partial as any)?.borderColor ?? '#d0d7de',
        borderWidth: (partial as any)?.borderWidth ?? 1,
        stripedColor: (partial as any)?.stripedColor ?? '#f8fafc',
        ...((partial as any)?.zebraStripeColor !== undefined
          ? { zebraStripeColor: (partial as any).zebraStripeColor }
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
        primaryText: (partial as any)?.primaryText ?? '芋道科技合同专用章',
        secondaryText: (partial as any)?.secondaryText ?? '已审核 · APPROVED',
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

    const redoParams = { unitId: ctx.unitId, pageId: ctx.pageId, element };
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
      if (idSet.has(el.id) && !el.locked) {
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
    const selected = ctx.selectionService.getSelectedElements().filter((el) => !el.locked);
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

    const targetElements = rawElements.filter((el) => !el.locked);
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

export const ReorderPdfLayerCommand: ICommand<{ mode: PdfLayerOrderMode; elementId?: string }> = {
  id: 'pdfs.command.reorder-layer',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor);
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

export const AddPdfPageCommand: ICommand<{ unitId?: string; afterPageId?: string; page?: Partial<IPdfPage> }> = {
  id: 'pdfs.command.add-page',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const ctx = resolveContext(accessor, params?.unitId, params?.afterPageId);
    if (!ctx) return false;
    const order = ctx.unit.getPageOrder();
    const afterIdx = order.indexOf(ctx.pageId);
    const insertIndex = afterIdx >= 0 ? afterIdx + 1 : order.length;

    const newPage: IPdfPage = {
      id: params?.page?.id || `page-${generateRandomId(6)}`,
      title: params?.page?.title || `Page ${order.length + 1}`,
      backgroundColor: params?.page?.backgroundColor || '#ffffff',
      pageSize: params?.page?.pageSize,
      sourcePageNumber: params?.page?.sourcePageNumber,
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
      resourceBindings: next.resourceBindings ?? {},
      metadata: next.metadata ?? {},
    };
    const undoPatch = {
      name: prev.name,
      sourceDocumentRef: prev.sourceDocumentRef ?? null,
      document: prev.document,
      editState: prev.editState,
      resourceBindings: prev.resourceBindings ?? {},
      metadata: prev.metadata ?? {},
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
