import { FEnum } from '@univerjs/core/facade';
import {
  BaseConditionalColorOperator,
  BaseConditionalColorTarget,
  BaseConditionalDateMode,
  BaseEventSource,
  BaseFieldKeyEnum,
  BaseFieldType,
  BaseFilterConjunction,
  BaseFilterOperator,
  BaseHierarchyErrorCode,
  BaseHierarchyInvalidReason,
  BaseRecordLinkRole,
  BaseSortDirection,
  BaseViewType,
  ExchangeBaseExportMode,
  ExchangeBaseFormulaPolicy,
  ExchangeBaseImportMode,
  ExchangeFormat,
} from '@yudaocode/univer-bases';

export interface IFEnumBasesMixin {
  readonly BaseFieldType: typeof BaseFieldType;
  readonly BaseViewType: typeof BaseViewType;
  readonly BaseFieldKeyEnum: typeof BaseFieldKeyEnum;
  readonly BaseFilterConjunction: typeof BaseFilterConjunction;
  readonly BaseFilterOperator: typeof BaseFilterOperator;
  readonly BaseSortDirection: typeof BaseSortDirection;
  readonly BaseConditionalColorOperator: typeof BaseConditionalColorOperator;
  readonly BaseConditionalColorTarget: typeof BaseConditionalColorTarget;
  readonly BaseConditionalDateMode: typeof BaseConditionalDateMode;
  readonly BaseEventSource: typeof BaseEventSource;
  readonly BaseHierarchyErrorCode: typeof BaseHierarchyErrorCode;
  readonly BaseHierarchyInvalidReason: typeof BaseHierarchyInvalidReason;
  readonly BaseRecordLinkRole: typeof BaseRecordLinkRole;
  readonly ExchangeFormat: typeof ExchangeFormat;
  readonly ExchangeBaseImportMode: typeof ExchangeBaseImportMode;
  readonly ExchangeBaseExportMode: typeof ExchangeBaseExportMode;
  readonly ExchangeBaseFormulaPolicy: typeof ExchangeBaseFormulaPolicy;
}

export class FEnumBasesMixin extends FEnum implements IFEnumBasesMixin {
  override get BaseFieldType(): typeof BaseFieldType {
    return BaseFieldType;
  }

  override get BaseViewType(): typeof BaseViewType {
    return BaseViewType;
  }

  override get BaseFieldKeyEnum(): typeof BaseFieldKeyEnum {
    return BaseFieldKeyEnum;
  }

  override get BaseFilterConjunction(): typeof BaseFilterConjunction {
    return BaseFilterConjunction;
  }

  override get BaseFilterOperator(): typeof BaseFilterOperator {
    return BaseFilterOperator;
  }

  override get BaseSortDirection(): typeof BaseSortDirection {
    return BaseSortDirection;
  }

  override get BaseConditionalColorOperator(): typeof BaseConditionalColorOperator {
    return BaseConditionalColorOperator;
  }

  override get BaseConditionalColorTarget(): typeof BaseConditionalColorTarget {
    return BaseConditionalColorTarget;
  }

  override get BaseConditionalDateMode(): typeof BaseConditionalDateMode {
    return BaseConditionalDateMode;
  }

  override get BaseEventSource(): typeof BaseEventSource {
    return BaseEventSource;
  }

  override get BaseHierarchyErrorCode(): typeof BaseHierarchyErrorCode {
    return BaseHierarchyErrorCode;
  }

  override get BaseHierarchyInvalidReason(): typeof BaseHierarchyInvalidReason {
    return BaseHierarchyInvalidReason;
  }

  override get BaseRecordLinkRole(): typeof BaseRecordLinkRole {
    return BaseRecordLinkRole;
  }

  override get ExchangeFormat(): typeof ExchangeFormat {
    return ExchangeFormat;
  }

  override get ExchangeBaseImportMode(): typeof ExchangeBaseImportMode {
    return ExchangeBaseImportMode;
  }

  override get ExchangeBaseExportMode(): typeof ExchangeBaseExportMode {
    return ExchangeBaseExportMode;
  }

  override get ExchangeBaseFormulaPolicy(): typeof ExchangeBaseFormulaPolicy {
    return ExchangeBaseFormulaPolicy;
  }
}

FEnum.extend(FEnumBasesMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEnum extends IFEnumBasesMixin {}
}
