import {
  type Dependency,
  ICommandService,
  Inject,
  Injector,
  IUniverInstanceService,
  Plugin,
  UniverInstanceType,
} from '@univerjs/core';
import {
  AddPdfAnnotationReplyCommand,
  AddPdfElementCommand,
  AddPdfLayerCommand,
  AddPdfPageCommand,
  AlignSelectedPdfElementsCommand,
  AssignPdfElementLayerCommand,
  AutoDetectPdfFormFieldsCommand,
  DeletePdfAnnotationReplyCommand,
  DeleteSelectedPdfElementsCommand,
  DistributeSelectedPdfElementsCommand,
  DuplicateSelectedPdfElementsCommand,
  FindAndReplacePdfTextCommand,
  ImportPdfSourceCommand,
  RemovePdfLayerCommand,
  RemovePdfPageCommand,
  ReorderPdfLayerCommand,
  ReorderPdfPagesCommand,
  ReplacePdfNativeTextCommand,
  ReplacePdfSnapshotCommand,
  RestorePdfVersionCommand,
  RotatePdfPageCommand,
  SavePdfVersionCommand,
  SetPdfAnnotationReviewStatusCommand,
  SetPdfAttachmentsCommand,
  SetPdfBatesConfigCommand,
  SetPdfBookmarksCommand,
  SetPdfHeaderFooterConfigCommand,
  SetPdfNativeTextSpansCommand,
  SetPdfPageCropBoxCommand,
  SetPdfPageSizeCommand,
  SetPdfSecurityConfigCommand,
  SetPdfWatermarkConfigCommand,
  UpdatePdfElementsCommand,
  UpdatePdfLayerCommand,
  UpdatePdfPagePropsCommand,
  UpdatePdfUnitPropsCommand,
} from './commands/commands/pdf.command';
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
} from './commands/mutations/pdf.mutation';
import type { IPdfAiCopilotAdapter } from './adapters/pdf-ai-copilot';
import { PdfUnitModel } from './models/pdf-unit-model';
import {
  type IPdfIoAdapter,
  IPdfIoService,
  PdfIoService,
  type PdfIoTarget,
} from './services/pdf-io.service';
import { IPdfSelectionService, PdfSelectionService } from './services/pdf-selection.service';
import type { IPdfjsAssetsConfig } from './types/pdf-data';

export interface IUniverPdfsConfig {
  /** Default physical unit displayed in rulers and inspector (`'mm'` or `'pt'`) */
  defaultDisplayUnit?: 'pt' | 'mm';
  /** Default IO execution target (`'auto' | 'browser' | 'server'`, defaults to `'auto'`) */
  defaultIoTarget?: PdfIoTarget;
  /**
   * Optional pluggable Import / Export / Save / Silent-Print IO adapter.
   * Defaults to built-in pure frontend engine (`pdfjs-dist` + `pdf-lib`);
   * override `importPdf`, `exportPdf`, `onSave`, or `onSilentPrint` to connect to your backend / print agent.
   */
  io?: IPdfIoAdapter;
  /** Optional pluggable AI Copilot adapter for receipt / waybill template generation & OCR reconstruction */
  aiCopilot?: IPdfAiCopilotAdapter;
  /** Optional PDF.js worker, CMap, and standard font asset URLs */
  pdfjsAssets?: IPdfjsAssetsConfig;
}

export const UNIVER_PDFS_PLUGIN_NAME = 'UNIVER_PDFS_PLUGIN';

export class UniverPdfsPlugin extends Plugin {
  static override pluginName = UNIVER_PDFS_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-pdfs';

  constructor(
    private readonly _config: Partial<IUniverPdfsConfig> = {},
    @Inject(Injector) protected override readonly _injector: Injector,
    @IUniverInstanceService private readonly _univerInstanceService: IUniverInstanceService,
    @ICommandService private readonly _commandService: ICommandService
  ) {
    super();
  }

  override onStarting(): void {
    this.disposeWithMe(
      this._univerInstanceService.registerCtorForType(UniverInstanceType.UNIVER_PDF, PdfUnitModel)
    );

    // Automatically focus current UNIVER_PDF unit so IUndoRedoService & Ribbon Undo/Redo bind immediately
    const focusSub = this._univerInstanceService
      .getCurrentTypeOfUnit$<PdfUnitModel>(UniverInstanceType.UNIVER_PDF)
      .subscribe((unit) => {
        if (unit && this._univerInstanceService.getFocusedUnit()?.getUnitId() !== unit.getUnitId()) {
          this._univerInstanceService.focusUnit(unit.getUnitId());
        }
      });
    this.disposeWithMe({ dispose: () => focusSub.unsubscribe() });

    const dependencies: Dependency[] = [
      [IPdfSelectionService, { useClass: PdfSelectionService }],
      [IPdfIoService, { useClass: PdfIoService }],
    ];
    dependencies.forEach((dep) => this._injector.add(dep));

    if (this._config.defaultDisplayUnit) {
      this._injector.get(IPdfSelectionService).setDisplayUnit(this._config.defaultDisplayUnit);
    }

    if (this._config.io) {
      this._injector.get(IPdfIoService).setAdapter(this._config.io);
    }

    if (this._config.defaultIoTarget) {
      this._injector.get(IPdfIoService).setDefaultIoTarget(this._config.defaultIoTarget);
    }

    if (this._config.aiCopilot) {
      this._injector.get(IPdfIoService).setAiCopilotAdapter(this._config.aiCopilot);
    }

    if (this._config.pdfjsAssets) {
      this._injector.get(IPdfIoService).setPdfjsAssets(this._config.pdfjsAssets);
    }

    const commands = [
      // Mutations
      AddPdfElementMutation,
      UpdatePdfElementsMutation,
      RemovePdfElementsMutation,
      ReorderPdfElementOrderMutation,
      AddPdfPageMutation,
      RemovePdfPageMutation,
      ReorderPdfPagesMutation,
      UpdatePdfPageMutation,
      UpdatePdfUnitPropsMutation,
      // Commands
      AddPdfElementCommand,
      UpdatePdfElementsCommand,
      DeleteSelectedPdfElementsCommand,
      DuplicateSelectedPdfElementsCommand,
      AlignSelectedPdfElementsCommand,
      DistributeSelectedPdfElementsCommand,
      ReorderPdfLayerCommand,
      AddPdfPageCommand,
      RemovePdfPageCommand,
      ReorderPdfPagesCommand,
      RotatePdfPageCommand,
      SetPdfPageCropBoxCommand,
      SetPdfPageSizeCommand,
      UpdatePdfPagePropsCommand,
      UpdatePdfUnitPropsCommand,
      ImportPdfSourceCommand,
      SetPdfNativeTextSpansCommand,
      ReplacePdfNativeTextCommand,
      FindAndReplacePdfTextCommand,
      SetPdfBookmarksCommand,
      SetPdfBatesConfigCommand,
      SetPdfHeaderFooterConfigCommand,
      SetPdfWatermarkConfigCommand,
      SetPdfAttachmentsCommand,
      SetPdfSecurityConfigCommand,
      AddPdfLayerCommand,
      UpdatePdfLayerCommand,
      RemovePdfLayerCommand,
      AssignPdfElementLayerCommand,
      AddPdfAnnotationReplyCommand,
      DeletePdfAnnotationReplyCommand,
      SetPdfAnnotationReviewStatusCommand,
      AutoDetectPdfFormFieldsCommand,
      ReplacePdfSnapshotCommand,
      SavePdfVersionCommand,
      RestorePdfVersionCommand,
    ];

    for (const cmd of commands) {
      this.disposeWithMe(this._commandService.registerCommand(cmd));
    }
  }
}

export const UNIVER_PDF_EDITOR_PLUGIN_NAME = 'UNIVER_PDF_EDITOR_PLUGIN';

export class UniverPdfEditorPlugin extends Plugin {
  static override pluginName = UNIVER_PDF_EDITOR_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-pdfs';
  static override type = UniverInstanceType.UNIVER_PDF;

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}

export const UNIVER_PDFS_EXCHANGE_CLIENT_PLUGIN_NAME = 'UNIVER_PDFS_EXCHANGE_CLIENT_PLUGIN';

export class UniverPdfsExchangeClientPlugin extends Plugin {
  static override pluginName = UNIVER_PDFS_EXCHANGE_CLIENT_PLUGIN_NAME;
  static override packageName = '@yudaocode/univer-pdfs';
  static override type = UniverInstanceType.UNIVER_PDF;

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected override readonly _injector: Injector
  ) {
    super();
  }
}
