import {
  CommandType,
  type DocumentDataModel,
  generateRandomId,
  type IAccessor,
  ICommandService,
  type IOperation,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { ISidebarService } from '@univerjs/ui';
import {
  DEFAULT_CASCADER_OPTIONS,
  type DocIoTarget,
  type DocSdtControlKind,
  exportDocToPdfBytes,
  FillDocDatasetCommand,
  IDocIoService,
  type IDocPdfExportOptions,
  IDocSdtService,
  InsertDocSdtCommand,
  ReplaceDocUnitSnapshotCommand,
} from '@yudaocode/univer-docs';
import {
  type DocModalTabMode,
  type IDocIoModalConfig,
  IDocsUIFeatureService,
  type IResolvedDocsUIFeatures,
  isDocSdtKindAllowed,
  type IUniverDocsUIFeatures,
} from '../services/docs-ui-feature.service';

export type { DocModalTabMode };

export const DOC_INSPECTOR_SIDEBAR_ID = 'yudao.docs.inspector.sidebar';
export const DOC_INSPECTOR_COMPONENT_KEY = 'yudao.docs.inspector.component';

export function openDocInspectorSidebar(sidebarService: ISidebarService): void {
  sidebarService.open({
    id: DOC_INSPECTOR_SIDEBAR_ID,
    header: { title: 'yudaoDocs.sidebar.inspectorTitle' },
    children: { label: DOC_INSPECTOR_COMPONENT_KEY },
    width: 312,
  });
}

export const ToggleDocInspectorOperation: IOperation = {
  id: 'yudao-docs-ui.operation.toggle-inspector',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const sidebarService = accessor.get(ISidebarService);
    if (sidebarService.visible && sidebarService.options?.id === DOC_INSPECTOR_SIDEBAR_ID) {
      sidebarService.close(DOC_INSPECTOR_SIDEBAR_ID);
    } else {
      openDocInspectorSidebar(sidebarService);
    }
    return true;
  },
};

export interface IOpenDocModalOperationParams {
  tab?: DocModalTabMode | string;
  ioModal?: IDocIoModalConfig;
}

export const OpenDocModalOperation: IOperation<IOpenDocModalOperationParams> = {
  id: 'yudao-docs-ui.operation.open-modal',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const featureService = accessor.get(IDocsUIFeatureService);
    if (featureService.getFeatures().builtinPreviewModal === false) {
      return false;
    }
    featureService.openModal(params?.tab, params?.ioModal);
    return true;
  },
};

export const PrintDocOperation: IOperation<{ unitId?: string; options?: IDocPdfExportOptions }> = {
  id: 'yudao-docs-ui.operation.print-doc',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const instanceService = accessor.get(IUniverInstanceService);
    const docModel = params?.unitId
      ? instanceService.getUnit<DocumentDataModel>(params.unitId, UniverInstanceType.UNIVER_DOC)
      : instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC);
    if (!docModel) return false;

    const snapshot = docModel.getSnapshot();
    const triggerIframePrint = (pdfBytes: Uint8Array): boolean => {
      if (!pdfBytes || pdfBytes.byteLength < 10) return false;
      if (
        typeof document !== 'undefined' &&
        typeof URL !== 'undefined' &&
        typeof URL.createObjectURL === 'function'
      ) {
        try {
          const ab = pdfBytes.buffer.slice(
            pdfBytes.byteOffset,
            pdfBytes.byteOffset + pdfBytes.byteLength
          ) as ArrayBuffer;
          const blob = new Blob([ab], { type: 'application/pdf' });
          const blobUrl = URL.createObjectURL(blob);
          const iframe = document.createElement('iframe');
          iframe.style.position = 'fixed';
          iframe.style.right = '0';
          iframe.style.bottom = '0';
          iframe.style.width = '0';
          iframe.style.height = '0';
          iframe.style.border = '0';
          iframe.setAttribute('aria-hidden', 'true');
          let done = false;
          const cleanup = () => {
            setTimeout(() => {
              try {
                iframe.remove();
              } catch {
                // ignore
              }
              try {
                URL.revokeObjectURL(blobUrl);
              } catch {
                // ignore
              }
            }, 1500);
          };
          iframe.onload = () => {
            if (done) return;
            done = true;
            try {
              iframe.contentWindow?.focus?.();
              iframe.contentWindow?.print?.();
            } catch {
              // ignore
            }
            cleanup();
          };
          document.body.appendChild(iframe);
          iframe.src = blobUrl;
          setTimeout(() => {
            if (!done) {
              done = true;
              try {
                iframe.contentWindow?.print?.();
              } catch {
                // ignore
              }
              cleanup();
            }
          }, 300);
        } catch {
          // Clean headless fallback
        }
      }
      return true;
    };

    try {
      if (accessor.has(IDocIoService)) {
        const ioService = accessor.get(IDocIoService);
        void ioService
          .exportDoc({
            unitId: docModel.getUnitId(),
            snapshot,
            format: 'pdf',
            pdfOptions: params?.options,
          })
          .then((bytes) => triggerIframePrint(bytes));
        return true;
      }
    } catch {
      // Fallback to direct synchronous vector PDF compiler
    }

    const pdfBytes = exportDocToPdfBytes(snapshot, params?.options);
    return triggerIframePrint(pdfBytes);
  },
};

export const DOC_IMPORT_ACCEPT_EXTENSIONS = '.docx,.doc,.rtf,.odt,.xml,.md,.html,.txt,.json';

export const ImportDocFileOperation: IOperation<{
  file?: File;
  target?: DocIoTarget;
  signal?: AbortSignal;
  ioModal?: IDocIoModalConfig;
}> = {
  id: 'yudao-docs-ui.operation.import-file',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const commandService = accessor.get(ICommandService);

    if (params?.file) {
      const instanceService = accessor.get(IUniverInstanceService);
      const ioService = accessor.get(IDocIoService);
      const docModel = instanceService.getCurrentUnitOfType<DocumentDataModel>(
        UniverInstanceType.UNIVER_DOC
      );
      if (!docModel) return false;
      void ioService
        .importDoc(
          params.file,
          docModel.getUnitId(),
          params.signal
            ? { target: params.target, signal: params.signal }
            : { target: params.target }
        )
        .then((parsed) => {
          if (params.signal?.aborted) return;
          if (parsed.body) {
            commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
              unitId: docModel.getUnitId(),
              snapshot: parsed,
            });
          }
        })
        .catch(() => {
          // Aborted or rejected async file import
        });
      return true;
    }

    try {
      if (accessor.has(IDocsUIFeatureService)) {
        const featureService = accessor.get(IDocsUIFeatureService);
        if (featureService.getFeatures().builtinPreviewModal !== false) {
          featureService.openModal('import', params?.ioModal);
          return true;
        }
        return false;
      }
    } catch {
      // Fall through to OpenDocModalOperation command execution
    }
    return commandService.syncExecuteCommand(OpenDocModalOperation.id, {
      tab: 'import',
      ...(params?.ioModal ? { ioModal: params.ioModal } : {}),
    });
  },
};

export const QuickInsertDocSdtOperation: IOperation<{ kind: DocSdtControlKind }> = {
  id: 'yudao-docs-ui.operation.quick-insert-sdt',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor, params) => {
    const commandService = accessor.get(ICommandService);
    const kind = params?.kind ?? 'text';
    try {
      if (accessor.has(IDocsUIFeatureService)) {
        const featureService = accessor.get(IDocsUIFeatureService);
        if (!isDocSdtKindAllowed(featureService.getFeatures(), kind)) {
          return false;
        }
      }
    } catch {
      // Optional feature service in standalone operation tests
    }
    const suffix = generateRandomId(3);

    if (kind === 'picture') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'picture',
          alias: '图片占位域',
          tag: `pic_${suffix}`,
          lock: 'sdtLocked',
          widthPt: 96,
          heightPt: 64,
        },
      });
    }

    if (kind === 'signature') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'signature',
          alias: '手写签名处',
          tag: `sig_${suffix}`,
          lock: 'sdtLocked',
          widthPt: 110,
          heightPt: 42,
        },
      });
    }

    if (kind === 'group') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'group',
          alias: '组合锁定组',
          tag: `grp_${suffix}`,
          lock: 'sdtLocked',
        },
        initialValue: '固定条款内容（内部可嵌入可填写子控件）',
      });
    }

    if (kind === 'richText') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'richText',
          alias: '富文本域',
          tag: `rich_${suffix}`,
          lock: 'sdtLocked',
        },
      });
    }

    if (kind === 'date') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'date',
          alias: '日期选择',
          tag: `date_${suffix}`,
          dateFormat: 'YYYY-MM-DD',
          lock: 'sdtLocked',
        },
      });
    }

    if (kind === 'dateRange') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'dateRange',
          alias: '合同有效期区间',
          tag: `date_range_${suffix}`,
          dateFormat: 'YYYY-MM-DD',
          lock: 'sdtLocked',
          required: true,
        },
        initialValue: '2026-01-01 至 2027-01-01',
      });
    }

    if (kind === 'dropDownList') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'dropDownList',
          alias: '下拉选项',
          tag: `select_${suffix}`,
          lock: 'sdtLocked',
          listItems: [
            { displayText: '银行电汇（30天账期）', value: 'wire_30' },
            { displayText: '验收后一次性付清', value: 'full_after_accept' },
            { displayText: '分阶段里程碑付款', value: 'milestone' },
          ],
        },
      });
    }

    if (kind === 'checkbox') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'checkbox',
          alias: '确认条款',
          tag: `check_${suffix}`,
          lock: 'sdtLocked',
        },
        initialValue: false,
      });
    }

    if (kind === 'radio') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'radio',
          alias: '争议解决方式',
          tag: `radio_${suffix}`,
          lock: 'sdtLocked',
          listItems: [
            { displayText: '诉讼管辖', value: 'court' },
            { displayText: '仲裁裁决', value: 'arbitration' },
          ],
        },
        initialValue: 'court',
      });
    }

    if (kind === 'multiSelect') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'multiSelect',
          alias: '交付物清单',
          tag: `multi_${suffix}`,
          lock: 'sdtLocked',
          listItems: [
            { displayText: '源代码包', value: 'src' },
            { displayText: '部署手册', value: 'deploy_doc' },
            { displayText: '安全测评报告', value: 'sec_report' },
          ],
        },
        initialValue: 'src,deploy_doc',
      });
    }

    if (kind === 'cascader') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'cascader',
          alias: '履约交付地区',
          tag: `cascader_${suffix}`,
          lock: 'sdtLocked',
          cascaderOptions: DEFAULT_CASCADER_OPTIONS,
          cascaderSeparator: ' / ',
        },
        initialValue: 'gd / sz / ns',
      });
    }

    if (kind === 'docPartObj') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'docPartObj',
          alias: '文档部件',
          tag: `docpart_${suffix}`,
          lock: 'sdtLocked',
          docPart: {
            gallery: 'Quick Parts',
            category: 'General',
            unique: false,
          },
        },
      });
    }

    if (kind === 'number') {
      return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
        spec: {
          kind: 'number',
          alias: '质保月数',
          tag: `num_${suffix}`,
          lock: 'sdtLocked',
          min: 1,
          max: 120,
          required: true,
        },
        initialValue: '12',
      });
    }

    return commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
      spec: {
        kind: 'text',
        alias: '文本填写项',
        tag: `text_${suffix}`,
        lock: 'sdtLocked',
        required: true,
      },
    });
  },
};

export const FillDocSampleDatasetOperation: IOperation = {
  id: 'yudao-docs-ui.operation.fill-sample-dataset',
  type: CommandType.OPERATION,
  handler: (accessor: IAccessor) => {
    const instanceService = accessor.get(IUniverInstanceService);
    const commandService = accessor.get(ICommandService);
    const sdtService = accessor.get(IDocSdtService);
    const featureService = accessor.get(IDocsUIFeatureService);
    const docModel = instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC);
    if (!docModel) return false;

    const meta = sdtService.getTemplateMetadata(docModel.getUnitId());
    if (featureService.getFeatures().sampleFill === false) {
      return false;
    }
    if (!meta.sampleData) {
      if (featureService.getFeatures().builtinPreviewModal !== false) {
        featureService.openModal('preview');
      }
      return true;
    }

    return commandService.syncExecuteCommand(FillDocDatasetCommand.id, {
      unitId: docModel.getUnitId(),
      data: meta.sampleData,
    });
  },
};

export const UpdateDocsUIFeaturesOperation: IOperation<{
  features?: IUniverDocsUIFeatures;
  patch?: Partial<IResolvedDocsUIFeatures>;
  ioModal?: IDocIoModalConfig;
}> = {
  id: 'yudao-docs-ui.operation.update-features',
  type: CommandType.OPERATION,
  handler: (accessor, params) => {
    const featureService = accessor.get(IDocsUIFeatureService);
    if (params?.features) {
      featureService.setFeatures(params.features);
    } else if (params?.patch) {
      featureService.patchFeatures(params.patch);
    }
    if (params?.ioModal !== undefined) {
      featureService.setIoModalConfig(params.ioModal);
    }
    return true;
  },
};
