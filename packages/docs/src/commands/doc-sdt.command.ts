import {
  CommandType,
  CustomRangeType,
  type DocumentDataModel,
  generateRandomId,
  type IAccessor,
  type ICommand,
  ICommandService,
  type IDocumentBody,
  type IDocumentData,
  type Injector,
  IResourceManagerService,
  IUniverInstanceService,
  JSONX,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { DocSelectionManagerService, RichTextEditingMutation } from '@univerjs/docs';
import { IDocSdtService } from '../services/doc-sdt.service';
import {
  DOC_DRAWING_PLUGIN_RESOURCE,
  type DocTrackRevisionType,
  type DocWorkMode,
  type IDocBarcodeBlockSpec,
  type IDocMedicalFormulaSpec,
  type IDocSdtControlSpec,
  type IDocTableRowLoopConfig,
} from '../types/doc-sdt';
import { isOffsetReadonlyByArea } from '../utils/doc-areas-and-badges';
import { evaluateDocCascadeRulesInPlace } from '../utils/doc-cascade-and-particles';
import {
  buildQrOrBarcodeDataUri,
  insertInlineDrawingIntoSnapshot,
  insertSyntaxCodeBlockIntoSnapshot,
  layoutMedicalFormulaWidget,
} from '../utils/doc-medical-and-blocks';
import {
  applyPictureOrSignatureSdtValueInSnapshot,
  buildSdtPropertiesFromSpec,
  canRoleEditSdtControl,
  computeSdtVisualStyle,
  evaluateComputedSdtControlsInPlace,
  evaluateDocTableFormulas,
  evaluateLiveVisibilityClauses,
  fillDatasetIntoDocSnapshot,
  formatSdtDisplayText,
  insertSdtControlIntoBody,
  listDocSdtControls,
  matchSdtHighlightRule,
  normalizeDocDrawingsAndPluginResource,
  parseSdtRangeToResolved,
  readDocTemplateMetadataFromSnapshot,
  recordDocTrackRevisionOnSnapshot,
  resolveDocTrackRevisionOnSnapshot,
  resolveRangeAnchorTypography,
  resolveSegmentBodyInSnapshot,
  shiftTrackRevisions,
  spliceDocumentBodySpan,
  writeDocTemplateMetadataToSnapshot,
  writeSegmentBodyInSnapshot,
} from '../utils/doc-sdt-utils';
import { recalculateInlineFormulasInPlace } from '../utils/doc-v204-enhancements';
import { executeWave2SnapshotUpdateWithUndoRedo } from './doc-wave2.command';

export function getTargetDocModel(accessor: IAccessor, unitId?: string): DocumentDataModel | null {
  const instanceService = accessor.get(IUniverInstanceService);
  if (unitId) {
    return instanceService.getUnit<DocumentDataModel>(unitId, UniverInstanceType.UNIVER_DOC) ?? null;
  }
  return instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC) ?? null;
}

function buildBodyReplaceEditOp(prevBody: IDocumentBody, nextBody: IDocumentBody) {
  return JSONX.getInstance().replaceOp(['body'], prevBody, nextBody);
}

export function reinitializeDocHeaderFooterModels(docModel: DocumentDataModel): void {
  const anyModel = docModel as any;
  anyModel.headerModelMap?.forEach?.((m: any) => m?.dispose?.());
  anyModel.headerModelMap?.clear?.();
  anyModel.footerModelMap?.forEach?.((m: any) => m?.dispose?.());
  anyModel.footerModelMap?.clear?.();
  anyModel.noteModelMap?.forEach?.((m: any) => m?.dispose?.());
  anyModel.noteModelMap?.clear?.();
  anyModel._initializeHeaderFooterModel?.();
  anyModel._initializeNoteModels?.();
}

/**
 * Normalizes `snapshot` drawings + `DOC_DRAWING_PLUGIN` resource and synchronizes them into live
 * Univer `DocumentDataModel.resetDrawing` and `IResourceManagerService` (`DOC_DRAWING_PLUGIN` `onLoad`).
 */
export function syncDocDrawingsToUniverServices(
  injector: IAccessor | Injector,
  unitId: string,
  snapshot: Partial<IDocumentData>
): void {
  if (!snapshot || typeof snapshot !== 'object') return;
  if (!snapshot.id && unitId) {
    snapshot.id = unitId;
  }
  normalizeDocDrawingsAndPluginResource(snapshot);

  const accessor = injector as IAccessor;
  const docModel = getTargetDocModel(accessor, unitId);
  const nextDrawings = Tools.deepClone((snapshot.drawings as Record<string, any>) ?? {});
  const nextOrder = Tools.deepClone(snapshot.drawingsOrder ?? []);

  if (docModel) {
    const liveSnap = docModel.getSnapshot();
    liveSnap.drawings = Tools.deepClone(nextDrawings);
    liveSnap.drawingsOrder = Tools.deepClone(nextOrder);
    if (snapshot.resources !== undefined) {
      liveSnap.resources = Tools.deepClone(snapshot.resources);
    }
    (docModel as any).resetDrawing?.(Tools.deepClone(nextDrawings), Tools.deepClone(nextOrder));
  }

  try {
    const resourceManagerService = accessor.get(IResourceManagerService);
    const hook = resourceManagerService
      ?.getAllResourceHooks?.()
      .find((h) => h.pluginName === DOC_DRAWING_PLUGIN_RESOURCE);
    if (hook) {
      if (Object.keys(nextDrawings).length > 0) {
        hook.onLoad(unitId, {
          data: Tools.deepClone(nextDrawings),
          order: Tools.deepClone(nextOrder),
        });
      } else {
        hook.onUnLoad?.(unitId);
      }
    }
  } catch {
    // Headless environment without IResourceManagerService or DOC_DRAWING_PLUGIN registered
  }
}

export function syncSnapshotAuxFields(docModel: DocumentDataModel, nextSnapshot: Partial<IDocumentData>): void {
  const liveSnap = docModel.getSnapshot();
  if (nextSnapshot.tableSource !== undefined) {
    liveSnap.tableSource = Tools.deepClone(nextSnapshot.tableSource);
  }
  if (nextSnapshot.headers !== undefined) {
    liveSnap.headers = Tools.deepClone(nextSnapshot.headers);
  }
  if (nextSnapshot.footers !== undefined) {
    liveSnap.footers = Tools.deepClone(nextSnapshot.footers);
  }
  if (nextSnapshot.notes !== undefined) {
    liveSnap.notes = Tools.deepClone(nextSnapshot.notes);
  }
  if (nextSnapshot.noteSettings !== undefined) {
    liveSnap.noteSettings = Tools.deepClone(nextSnapshot.noteSettings);
  }
  if (nextSnapshot.footnotes !== undefined) {
    liveSnap.footnotes = Tools.deepClone(nextSnapshot.footnotes);
  }
  if (nextSnapshot.endnotes !== undefined) {
    liveSnap.endnotes = Tools.deepClone(nextSnapshot.endnotes);
  }
  if (nextSnapshot.drawings !== undefined) {
    liveSnap.drawings = Tools.deepClone(nextSnapshot.drawings);
  }
  if (nextSnapshot.drawingsOrder !== undefined) {
    liveSnap.drawingsOrder = Tools.deepClone(nextSnapshot.drawingsOrder);
  }
  if (nextSnapshot.lists !== undefined) {
    liveSnap.lists = Tools.deepClone(nextSnapshot.lists);
  }
  if (nextSnapshot.styles !== undefined) {
    liveSnap.styles = Tools.deepClone(nextSnapshot.styles);
  }
  if (nextSnapshot.resources !== undefined) {
    liveSnap.resources = Tools.deepClone(nextSnapshot.resources);
  }
  if (nextSnapshot.documentStyle) {
    liveSnap.documentStyle = Tools.deepClone(nextSnapshot.documentStyle);
  }
  if (
    nextSnapshot.headers !== undefined ||
    nextSnapshot.footers !== undefined ||
    nextSnapshot.notes !== undefined
  ) {
    reinitializeDocHeaderFooterModels(docModel);
  }
}

/**
 * Applies `nextBody` via `RichTextEditingMutation` so Univer's skeleton, canvas layout,
 * selection state, and `IUndoRedoService` undo/redo stack stay 100% synchronized.
 */
export function executeBodyUpdateViaRichTextMutation(
  accessor: IAccessor,
  docModel: DocumentDataModel,
  nextBody: IDocumentBody,
  cursorOffset?: number,
  bypassContentLock = false,
  allowInViewMode = false,
  forceRecalculate = false
): boolean {
  const sdtService = accessor.get(IDocSdtService);
  const unitId = docModel.getUnitId();
  if (!allowInViewMode && sdtService.getDocMode(unitId) === 'view') {
    return false;
  }

  const commandService = accessor.get(ICommandService);
  const prevSnap = docModel.getSnapshot();
  const prevBody = prevSnap.body;
  if (!prevBody) return false;
  const bodyEqual = Tools.diffValue(prevBody, nextBody);
  if (bodyEqual && !forceRecalculate) return true;

  const wasDisabled = Boolean(prevSnap.disabled);
  if (allowInViewMode && wasDisabled) {
    prevSnap.disabled = false;
  }

  try {
    if (bodyEqual && forceRecalculate) {
      const tempBody: IDocumentBody = {
        ...Tools.deepClone(prevBody),
        payloads: { ...(prevBody.payloads ?? {}), __recalc: generateRandomId(4) },
      };
      const recalcUnlockOp = buildBodyReplaceEditOp(prevBody, tempBody);
      if (recalcUnlockOp) {
        commandService.syncExecuteCommand(RichTextEditingMutation.id, {
          unitId,
          actions: recalcUnlockOp,
          noHistory: true,
          noNeedSetTextRange: true,
        });
      }
    }

    const liveBeforeLockCheck = docModel.getSnapshot().body!;
    const hasLockedSdt =
      bypassContentLock &&
      (liveBeforeLockCheck.customRanges ?? []).some(
        (r) =>
          r.rangeType === CustomRangeType.SDT &&
          r.properties?.lock &&
          r.properties.lock !== 'unlocked'
      );

    if (hasLockedSdt) {
      const unlockedBody = Tools.deepClone(liveBeforeLockCheck);
      unlockedBody.customRanges = (unlockedBody.customRanges ?? []).map((r) =>
        r.rangeType === CustomRangeType.SDT
          ? {
              ...r,
              properties: {
                ...r.properties,
                lock: 'unlocked',
              },
            }
          : r
      );
      const unlockActions = buildBodyReplaceEditOp(liveBeforeLockCheck, unlockedBody);
      if (unlockActions) {
        commandService.syncExecuteCommand(RichTextEditingMutation.id, {
          unitId,
          actions: unlockActions,
          noHistory: true,
          noNeedSetTextRange: true,
        });
      }
    }

    const latestPrevBody = docModel.getSnapshot().body!;
    const actions = buildBodyReplaceEditOp(latestPrevBody, nextBody);
    if (!actions) return true;

    const clampedCursor =
      typeof cursorOffset === 'number'
        ? Math.min(Math.max(0, cursorOffset), Math.max(0, nextBody.dataStream.length - 2))
        : undefined;

    const result = commandService.syncExecuteCommand(RichTextEditingMutation.id, {
      unitId,
      actions,
      textRanges:
        clampedCursor !== undefined
          ? [{ startOffset: clampedCursor, endOffset: clampedCursor, collapsed: true }]
          : undefined,
      noNeedSetTextRange: clampedCursor === undefined,
      noHistory: (allowInViewMode && wasDisabled) || bodyEqual ? true : undefined,
    }) as { actions?: unknown[] } | boolean;

    if (typeof result === 'boolean') return result;
    return Boolean(result && Array.isArray(result.actions) && result.actions.length > 0);
  } finally {
    if (allowInViewMode && wasDisabled) {
      docModel.getSnapshot().disabled = true;
    }
  }
}

function locateSdtControlInSnapshot(
  snapshot: IDocumentData,
  controlId: string,
  explicitSegmentId?: string
): { body: IDocumentBody; segmentId?: string; range: NonNullable<IDocumentBody['customRanges']>[number] } | null {
  if (explicitSegmentId) {
    const segBody = resolveSegmentBodyInSnapshot(snapshot, explicitSegmentId);
    const rng = segBody?.customRanges?.find(
      (r) => r.rangeId === controlId && r.rangeType === CustomRangeType.SDT
    );
    return segBody && rng ? { body: segBody, segmentId: explicitSegmentId, range: rng } : null;
  }
  const mainRange = snapshot.body?.customRanges?.find(
    (r) => r.rangeId === controlId && r.rangeType === CustomRangeType.SDT
  );
  if (snapshot.body && mainRange) {
    return { body: snapshot.body, range: mainRange };
  }
  for (const [segId, hEntry] of Object.entries(snapshot.headers ?? {})) {
    const rng = hEntry?.body?.customRanges?.find(
      (r) => r.rangeId === controlId && r.rangeType === CustomRangeType.SDT
    );
    if (hEntry?.body && rng) return { body: hEntry.body, segmentId: segId, range: rng };
  }
  for (const [segId, fEntry] of Object.entries(snapshot.footers ?? {})) {
    const rng = fEntry?.body?.customRanges?.find(
      (r) => r.rangeId === controlId && r.rangeType === CustomRangeType.SDT
    );
    if (fEntry?.body && rng) return { body: fEntry.body, segmentId: segId, range: rng };
  }
  return null;
}

export interface IInsertDocSdtCommandParams {
  unitId?: string;
  offset?: number;
  endOffset?: number;
  segmentId?: string;
  spec: Partial<IDocSdtControlSpec> & { alias: string };
  initialValue?: string | boolean;
}

export const InsertDocSdtCommand: ICommand<IInsertDocSdtCommandParams> = {
  id: 'yudao-docs.command.insert-sdt',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    let targetSegmentId = params.segmentId ?? (params.spec as { segmentId?: string }).segmentId;
    let insertOffset = params.offset;
    let wrapEndOffset = params.endOffset;

    if (typeof insertOffset !== 'number') {
      try {
        const selService = accessor.get(DocSelectionManagerService);
        const activeRange = selService.getActiveTextRange();
        if (activeRange && typeof activeRange.startOffset === 'number') {
          insertOffset = activeRange.startOffset;
          if (
            typeof wrapEndOffset !== 'number' &&
            typeof activeRange.endOffset === 'number' &&
            activeRange.endOffset > activeRange.startOffset
          ) {
            wrapEndOffset = activeRange.endOffset;
          }
          if (!targetSegmentId && (activeRange as { segmentId?: string }).segmentId) {
            targetSegmentId = (activeRange as { segmentId?: string }).segmentId;
          }
        }
      } catch {
        // Headless environment without active selection
      }
    }

    const liveSnap = docModel.getSnapshot();
    const targetBody = resolveSegmentBodyInSnapshot(liveSnap, targetSegmentId);
    if (!targetBody) return false;

    if (typeof insertOffset !== 'number') {
      insertOffset = Math.max(0, targetBody.dataStream.length - 2);
    }

    const isImgInitial =
      (params.spec.kind === 'picture' || params.spec.kind === 'signature') &&
      typeof params.initialValue === 'string' &&
      params.initialValue.trim().length > 0;

    const { body: insertedBody, controlId, endOffset } = insertSdtControlIntoBody(
      targetBody,
      insertOffset,
      params.spec,
      isImgInitial ? undefined : params.initialValue,
      typeof wrapEndOffset === 'number' && wrapEndOffset > insertOffset
        ? { wrapEndOffset }
        : undefined
    );

    if (targetSegmentId && targetBody !== liveSnap.body) {
      const clonedSnap = Tools.deepClone(liveSnap);
      writeSegmentBodyInSnapshot(clonedSnap, insertedBody, targetSegmentId);
      if (isImgInitial) {
        const insertedRange = insertedBody.customRanges?.find((r) => r.rangeId === controlId);
        const resolved = insertedRange
          ? parseSdtRangeToResolved(insertedBody, insertedRange, targetSegmentId)
          : null;
        if (resolved) {
          applyPictureOrSignatureSdtValueInSnapshot(
            clonedSnap,
            resolved,
            String(params.initialValue),
            targetSegmentId
          );
        }
      }
      syncSnapshotAuxFields(docModel, clonedSnap);
      sdtService.setActiveControlId(controlId);
      sdtService.bumpRevision();
      return true;
    }

    let finalBody = insertedBody;
    let finalCursor = endOffset;
    if (isImgInitial) {
      const clonedSnap = { ...Tools.deepClone(liveSnap), body: insertedBody };
      const insertedRange = insertedBody.customRanges?.find((r) => r.rangeId === controlId);
      const resolved = insertedRange ? parseSdtRangeToResolved(insertedBody, insertedRange) : null;
      if (resolved && applyPictureOrSignatureSdtValueInSnapshot(clonedSnap, resolved, String(params.initialValue))) {
        syncSnapshotAuxFields(docModel, clonedSnap);
        finalBody = clonedSnap.body!;
        const updatedRange = finalBody.customRanges?.find((r) => r.rangeId === controlId);
        if (updatedRange) finalCursor = updatedRange.endIndex + 1;
      }
    }

    const ok = executeBodyUpdateViaRichTextMutation(accessor, docModel, finalBody, finalCursor, true);
    if (ok) {
      sdtService.setActiveControlId(controlId);
    }
    return ok;
  },
};

export interface IUpdateDocSdtValueCommandParams {
  unitId?: string;
  controlId: string;
  value: string | boolean;
  segmentId?: string;
  /** Allow programmatic form/dataset updates even if `contentLocked` is set */
  force?: boolean;
}

export const UpdateDocSdtValueCommand: ICommand<IUpdateDocSdtValueCommandParams> = {
  id: 'yudao-docs.command.update-sdt-value',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.controlId) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    const currentMode = sdtService.getDocMode(unitId);
    if (currentMode === 'view') return false;

    const liveSnap = docModel.getSnapshot();
    const located = locateSdtControlInSnapshot(liveSnap, params.controlId, params.segmentId);
    if (!located) return false;

    const { body: prevBody, segmentId: hitSegmentId, range: targetRange } = located;
    const resolved = parseSdtRangeToResolved(prevBody, targetRange, hitSegmentId);
    if (!resolved) return false;

    const isContentLocked =
      resolved.kind === 'group' ||
      resolved.lock === 'contentLocked' ||
      resolved.lock === 'sdtContentLocked';
    if (isContentLocked && !params.force) {
      return false;
    }

    if (
      !params.force &&
      !canRoleEditSdtControl(resolved, currentMode, sdtService.getActiveRole(unitId))
    ) {
      return false;
    }

    if (
      !params.force &&
      !hitSegmentId &&
      isOffsetReadonlyByArea(liveSnap, targetRange.startIndex, currentMode)
    ) {
      return false;
    }

    // Header / Footer SDT update (`segmentId`)
    if (hitSegmentId && prevBody !== liveSnap.body) {
      const clonedSnap = Tools.deepClone(liveSnap);
      if (resolved.kind === 'picture' || resolved.kind === 'signature') {
        applyPictureOrSignatureSdtValueInSnapshot(
          clonedSnap,
          resolved,
          String(params.value ?? ''),
          hitSegmentId
        );
      } else {
        const anchorTypo = resolveRangeAnchorTypography(prevBody, targetRange);
        const { text, showingPlaceholder, normalizedValue } = formatSdtDisplayText(
          resolved,
          params.value
        );
        const nextProps = buildSdtPropertiesFromSpec(
          { ...resolved, anchorTextStyle: anchorTypo },
          showingPlaceholder,
          normalizedValue
        );
        const matchedHighlight = !showingPlaceholder
          ? matchSdtHighlightRule(resolved.highlightRules, `${text} ${String(normalizedValue)}`)
          : undefined;
        const style = computeSdtVisualStyle(
          resolved.kind,
          resolved.lock,
          showingPlaceholder,
          Boolean(resolved.bindingPath),
          matchedHighlight,
          resolved.visualChrome,
          anchorTypo,
          { underlineBlank: resolved.underlineBlank, minWidthPt: resolved.minWidthPt }
        );
        const nextSegBody = spliceDocumentBodySpan(
          prevBody,
          targetRange.startIndex,
          targetRange.endIndex,
          text,
          {
            targetRangeId: resolved.id,
            updatedRangeProperties: nextProps,
            textStyle: style,
          }
        );
        writeSegmentBodyInSnapshot(clonedSnap, nextSegBody, hitSegmentId);
      }
      syncSnapshotAuxFields(docModel, clonedSnap);
      sdtService.bumpRevision();
      const latestCtrl =
        listDocSdtControls(docModel.getSnapshot(), { includeSegments: true }).find(
          (c) => c.id === resolved.id
        ) ?? null;
      sdtService.emitControlValueChange({
        unitId,
        controlId: resolved.id,
        tag: resolved.tag,
        previousValue: resolved.showingPlaceholder ? '' : resolved.value,
        value: latestCtrl ? latestCtrl.value : params.value,
        control: latestCtrl,
      });
      return true;
    }

    const baseMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap: IDocumentData = Tools.deepClone(liveSnap);
    let approxNewLen = 1;

    if (resolved.kind === 'picture' || resolved.kind === 'signature') {
      applyPictureOrSignatureSdtValueInSnapshot(
        workingSnap,
        resolved,
        String(params.value ?? '')
      );
      syncSnapshotAuxFields(docModel, workingSnap);
    } else {
      const anchorTypo = resolveRangeAnchorTypography(prevBody, targetRange);
      const { text, showingPlaceholder, normalizedValue } = formatSdtDisplayText(
        resolved,
        params.value
      );
      approxNewLen = text.length;
      const nextProps = buildSdtPropertiesFromSpec(
        { ...resolved, anchorTextStyle: anchorTypo, invalidHighlight: false },
        showingPlaceholder,
        normalizedValue
      );
      const matchedHighlight = !showingPlaceholder
        ? matchSdtHighlightRule(resolved.highlightRules, `${text} ${String(normalizedValue)}`)
        : undefined;
      const style = computeSdtVisualStyle(
        resolved.kind,
        resolved.lock,
        showingPlaceholder,
        Boolean(resolved.bindingPath),
        matchedHighlight,
        resolved.visualChrome,
        anchorTypo,
        { underlineBlank: resolved.underlineBlank, minWidthPt: resolved.minWidthPt }
      );

      const oldLen = targetRange.endIndex - targetRange.startIndex + 1;
      workingSnap.body = spliceDocumentBodySpan(
        prevBody,
        targetRange.startIndex,
        targetRange.endIndex,
        text,
        {
          targetRangeId: resolved.id,
          updatedRangeProperties: nextProps,
          textStyle: style,
        }
      );
      if (baseMeta.revisions?.length && text.length !== oldLen) {
        baseMeta.revisions = shiftTrackRevisions(
          baseMeta.revisions,
          targetRange.startIndex,
          oldLen,
          text.length
        );
      }
    }

    writeDocTemplateMetadataToSnapshot(workingSnap, baseMeta);

    // 1. Live reactive cross-control `computedExpr` cascade
    const computedChanged = evaluateComputedSdtControlsInPlace(workingSnap, baseMeta.sampleData);

    // 2. Live reactive `visibleIf` clause hide + restore toggling
    const latestMeta = readDocTemplateMetadataFromSnapshot(workingSnap);
    const visOutcome = evaluateLiveVisibilityClauses(workingSnap, latestMeta);

    // 2b. Declarative `IDocCascadeRule` evaluation (`conceptId` / `controlId` / `headingTitle` + `elseEffects`)
    const cascadeOutcome = evaluateDocCascadeRulesInPlace(visOutcome.snapshot, baseMeta.sampleData);

    // 3. Live reactive inline document formulas (`IDocInlineFormula`)
    const inlineChanged = recalculateInlineFormulasInPlace(visOutcome.snapshot, baseMeta.sampleData);
    const syncedMeta = readDocTemplateMetadataFromSnapshot(visOutcome.snapshot);

    if (cascadeOutcome.changed) {
      syncSnapshotAuxFields(docModel, visOutcome.snapshot);
    }
    sdtService.setTemplateMetadata(unitId, syncedMeta);

    const finalBody = visOutcome.snapshot.body!;
    const finalCtrlRange = finalBody.customRanges?.find((r) => r.rangeId === resolved.id);
    const nextCursor = finalCtrlRange
      ? finalCtrlRange.endIndex + 1
      : targetRange.startIndex + approxNewLen;

    const ok = executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      finalBody,
      nextCursor,
      Boolean(
        params.force ||
          resolved.kind === 'picture' ||
          resolved.kind === 'signature' ||
          computedChanged ||
          visOutcome.changed ||
          cascadeOutcome.changed ||
          inlineChanged
      )
    );
    if (ok) {
      const latestCtrl =
        listDocSdtControls(docModel.getSnapshot(), { includeSegments: true }).find(
          (c) => c.id === resolved.id
        ) ?? null;
      sdtService.emitControlValueChange({
        unitId,
        controlId: resolved.id,
        tag: resolved.tag,
        previousValue: resolved.showingPlaceholder ? '' : resolved.value,
        value: latestCtrl ? latestCtrl.value : params.value,
        control: latestCtrl,
      });
    }
    return ok;
  },
};

export interface IUpdateDocSdtPropertiesCommandParams {
  unitId?: string;
  controlId: string;
  segmentId?: string;
  patch: Partial<IDocSdtControlSpec>;
}

export const UpdateDocSdtPropertiesCommand: ICommand<IUpdateDocSdtPropertiesCommandParams> = {
  id: 'yudao-docs.command.update-sdt-props',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.controlId || !params.patch) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const liveSnap = docModel.getSnapshot();
    const located = locateSdtControlInSnapshot(liveSnap, params.controlId, params.segmentId);
    if (!located) return false;
    const { body: prevBody, segmentId: hitSegmentId, range: targetRange } = located;

    const current = parseSdtRangeToResolved(prevBody, targetRange, hitSegmentId);
    if (!current) return false;

    const anchorTypo = resolveRangeAnchorTypography(prevBody, targetRange);
    const mergedSpec: IDocSdtControlSpec & { anchorTextStyle?: typeof anchorTypo } = {
      ...current,
      ...params.patch,
      id: current.id,
      anchorTextStyle: anchorTypo,
    };

    // For `group`, `picture`, or `signature` with embedded drawing, update properties in place without destroying children/customBlocks
    const hasEmbeddedBlock = prevBody.dataStream
      .slice(targetRange.startIndex, targetRange.endIndex + 1)
      .includes('\b');
    if (
      mergedSpec.kind === 'group' ||
      ((mergedSpec.kind === 'picture' || mergedSpec.kind === 'signature') && hasEmbeddedBlock)
    ) {
      const nextBody = Tools.deepClone(prevBody);
      const nextProps = buildSdtPropertiesFromSpec(
        mergedSpec,
        current.showingPlaceholder,
        current.showingPlaceholder ? '' : current.value
      );
      nextBody.customRanges = (nextBody.customRanges ?? []).map((r) =>
        r.rangeId === current.id ? { ...r, properties: nextProps } : r
      );
      if (hitSegmentId && prevBody !== liveSnap.body) {
        const clonedSnap = Tools.deepClone(liveSnap);
        writeSegmentBodyInSnapshot(clonedSnap, nextBody, hitSegmentId);
        syncSnapshotAuxFields(docModel, clonedSnap);
        sdtService.bumpRevision();
        return true;
      }
      return executeBodyUpdateViaRichTextMutation(accessor, docModel, nextBody, undefined, true);
    }

    const currentRawVal =
      mergedSpec.kind === 'checkbox'
        ? current.options?.length || mergedSpec.options?.length
          ? current.showingPlaceholder
            ? ''
            : current.value
          : Boolean(params.patch.checked ?? current.checked)
        : current.showingPlaceholder
          ? ''
          : current.value;

    const { text, showingPlaceholder, normalizedValue } = formatSdtDisplayText(
      mergedSpec,
      currentRawVal
    );
    const nextProps = buildSdtPropertiesFromSpec(mergedSpec, showingPlaceholder, normalizedValue);
    const matchedHighlight = !showingPlaceholder
      ? matchSdtHighlightRule(mergedSpec.highlightRules, `${text} ${String(normalizedValue)}`)
      : undefined;
    const style = computeSdtVisualStyle(
      mergedSpec.kind,
      mergedSpec.lock,
      showingPlaceholder,
      Boolean(mergedSpec.bindingPath),
      matchedHighlight,
      mergedSpec.visualChrome,
      anchorTypo,
      {
        underlineBlank: mergedSpec.underlineBlank,
        minWidthPt: mergedSpec.minWidthPt,
        invalidHighlight: mergedSpec.invalidHighlight,
      }
    );

    const existingSlice = prevBody.dataStream.slice(
      targetRange.startIndex,
      targetRange.endIndex + 1
    );
    const preserveRuns =
      mergedSpec.kind === 'richText' && !showingPlaceholder && text === existingSlice;

    const nextBody = spliceDocumentBodySpan(
      prevBody,
      targetRange.startIndex,
      targetRange.endIndex,
      text,
      {
        targetRangeId: current.id,
        updatedRangeProperties: nextProps,
        textStyle: preserveRuns ? undefined : style,
        preserveInternalRuns: preserveRuns,
      }
    );

    if (hitSegmentId && prevBody !== liveSnap.body) {
      const clonedSnap = Tools.deepClone(liveSnap);
      writeSegmentBodyInSnapshot(clonedSnap, nextBody, hitSegmentId);
      syncSnapshotAuxFields(docModel, clonedSnap);
      sdtService.bumpRevision();
      return true;
    }

    const baseMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const workingSnap: IDocumentData = {
      ...Tools.deepClone(liveSnap),
      body: nextBody,
    };
    writeDocTemplateMetadataToSnapshot(workingSnap, baseMeta);
    evaluateComputedSdtControlsInPlace(workingSnap, baseMeta.sampleData);
    const visOutcome = evaluateLiveVisibilityClauses(
      workingSnap,
      readDocTemplateMetadataFromSnapshot(workingSnap)
    );
    recalculateInlineFormulasInPlace(visOutcome.snapshot, baseMeta.sampleData);
    sdtService.setTemplateMetadata(unitId, readDocTemplateMetadataFromSnapshot(visOutcome.snapshot));

    return executeBodyUpdateViaRichTextMutation(accessor, docModel, visOutcome.snapshot.body!, undefined, true);
  },
};

export interface IDeleteDocSdtCommandParams {
  unitId?: string;
  controlId: string;
  segmentId?: string;
  keepText?: boolean;
  force?: boolean;
}

export const DeleteDocSdtCommand: ICommand<IDeleteDocSdtCommandParams> = {
  id: 'yudao-docs.command.delete-sdt',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.controlId) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    const currentMode = sdtService.getDocMode(unitId);
    if (currentMode === 'view') return false;

    const liveSnap = docModel.getSnapshot();
    const located = locateSdtControlInSnapshot(liveSnap, params.controlId, params.segmentId);
    if (!located) return false;
    const { body: prevBody, segmentId: hitSegmentId, range: targetRange } = located;

    if ((targetRange.properties as Record<string, unknown> | undefined)?.deletable === false && !params.force) {
      return false;
    }
    if (
      !params.force &&
      !hitSegmentId &&
      isOffsetReadonlyByArea(liveSnap, targetRange.startIndex, currentMode)
    ) {
      return false;
    }

    if (hitSegmentId && prevBody !== liveSnap.body) {
      const clonedSnap = Tools.deepClone(liveSnap);
      let nextSegBody: IDocumentBody;
      if (params.keepText) {
        nextSegBody = Tools.deepClone(prevBody);
        nextSegBody.customRanges = (nextSegBody.customRanges ?? []).filter(
          (r) => r.rangeId !== params.controlId
        );
      } else {
        nextSegBody = spliceDocumentBodySpan(prevBody, targetRange.startIndex, targetRange.endIndex, '');
        nextSegBody.customRanges = (nextSegBody.customRanges ?? []).filter(
          (r) => r.rangeId !== params.controlId
        );
      }
      writeSegmentBodyInSnapshot(clonedSnap, nextSegBody, hitSegmentId);
      syncSnapshotAuxFields(docModel, clonedSnap);
      if (sdtService.getActiveControlId() === params.controlId) {
        sdtService.setActiveControlId(null);
      }
      sdtService.bumpRevision();
      return true;
    }

    const unlockedPrev = Tools.deepClone(prevBody);
    unlockedPrev.customRanges = (unlockedPrev.customRanges ?? []).map((r) =>
      r.rangeId === params.controlId
        ? { ...r, properties: { ...r.properties, lock: 'unlocked' } }
        : r
    );
    if (!Tools.diffValue(prevBody, unlockedPrev)) {
      const unlockOp = buildBodyReplaceEditOp(prevBody, unlockedPrev);
      accessor.get(ICommandService).syncExecuteCommand(RichTextEditingMutation.id, {
        unitId: docModel.getUnitId(),
        actions: unlockOp,
        noHistory: true,
        noNeedSetTextRange: true,
      });
    }

    const baseBody = docModel.getSnapshot().body!;
    let nextBody: IDocumentBody;
    if (params.keepText) {
      nextBody = Tools.deepClone(baseBody);
      nextBody.customRanges = (nextBody.customRanges ?? []).filter((r) => r.rangeId !== params.controlId);
    } else {
      nextBody = spliceDocumentBodySpan(baseBody, targetRange.startIndex, targetRange.endIndex, '');
      nextBody.customRanges = (nextBody.customRanges ?? []).filter((r) => r.rangeId !== params.controlId);
    }

    const ok = executeBodyUpdateViaRichTextMutation(accessor, docModel, nextBody, targetRange.startIndex, true);
    if (ok && sdtService.getActiveControlId() === params.controlId) {
      sdtService.setActiveControlId(null);
    }
    return ok;
  },
};

export interface IFillDocDatasetCommandParams {
  unitId?: string;
  data: Record<string, unknown>;
}

export const FillDocDatasetCommand: ICommand<IFillDocDatasetCommandParams> = {
  id: 'yudao-docs.command.fill-dataset',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.data) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel) return false;
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(docModel.getUnitId()) === 'view') return false;

    const unitId = docModel.getUnitId();
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const prevSnap = Tools.deepClone(docModel.getSnapshot());
    const baseSnap = Tools.deepClone(prevSnap);
    writeDocTemplateMetadataToSnapshot(baseSnap, prevMeta);
    const filledSnapshot = fillDatasetIntoDocSnapshot(baseSnap, params.data, {
      tableRowLoops: prevMeta.tableRowLoops,
    });
    if (!filledSnapshot.body) return false;

    return executeWave2SnapshotUpdateWithUndoRedo(
      accessor,
      docModel,
      prevSnap,
      prevMeta,
      filledSnapshot
    );
  },
};

export interface IReplaceDocUnitSnapshotCommandParams {
  unitId?: string;
  snapshot: Partial<IDocumentData>;
  /** Allow host preview refresh even when unit is in `view` mode */
  allowInViewMode?: boolean;
}

function isValidReplacementDocSnapshot(snapshot: unknown): snapshot is Partial<IDocumentData> & {
  body: IDocumentBody;
} {
  if (!snapshot || typeof snapshot !== 'object') return false;
  const candidate = snapshot as Partial<IDocumentData>;
  const body = candidate.body;
  if (!body || typeof body !== 'object') return false;
  if (typeof body.dataStream !== 'string' || body.dataStream.length < 2) return false;
  if (!body.dataStream.endsWith('\r\n')) return false;
  if (body.paragraphs !== undefined && !Array.isArray(body.paragraphs)) return false;
  if (body.sectionBreaks !== undefined && !Array.isArray(body.sectionBreaks)) return false;
  if (body.tables !== undefined && !Array.isArray(body.tables)) return false;
  if (body.customRanges !== undefined && !Array.isArray(body.customRanges)) return false;
  if (body.textRuns !== undefined && !Array.isArray(body.textRuns)) return false;
  return true;
}

function restoreDocUnitStateOnFailure(
  accessor: IAccessor,
  docModel: DocumentDataModel,
  unitId: string,
  prevSnapClone: IDocumentData,
  prevMetaClone: ReturnType<typeof readDocTemplateMetadataFromSnapshot>
): void {
  const commandService = accessor.get(ICommandService);
  const sdtService = accessor.get(IDocSdtService);

  try {
    const curBody = docModel.getSnapshot().body;
    if (curBody && prevSnapClone.body && !Tools.diffValue(curBody, prevSnapClone.body)) {
      const revertActions = buildBodyReplaceEditOp(curBody, Tools.deepClone(prevSnapClone.body));
      if (revertActions) {
        const liveRef = docModel.getSnapshot();
        const wasDisabled = Boolean(liveRef.disabled);
        if (wasDisabled) liveRef.disabled = false;
        try {
          commandService.syncExecuteCommand(RichTextEditingMutation.id, {
            unitId,
            actions: revertActions,
            noHistory: true,
            noNeedSetTextRange: true,
          });
        } finally {
          if (wasDisabled) liveRef.disabled = true;
        }
      }
    }
  } catch {
    // Ignore mutation revert error; direct snapshot restoration below still enforces exact equality
  }

  try {
    syncDocDrawingsToUniverServices(accessor, unitId, Tools.deepClone(prevSnapClone));
  } catch {
    // Ignore drawing service restore error in headless mode
  }

  sdtService.setTemplateMetadata(unitId, Tools.deepClone(prevMetaClone));

  const liveSnap = docModel.getSnapshot() as unknown as Record<string, unknown>;
  const exactPrev = Tools.deepClone(prevSnapClone) as unknown as Record<string, unknown>;
  for (const key of Object.keys(liveSnap)) {
    if (!(key in exactPrev)) {
      delete liveSnap[key];
    }
  }
  Object.assign(liveSnap, exactPrev);
  reinitializeDocHeaderFooterModels(docModel);
}

export const ReplaceDocUnitSnapshotCommand: ICommand<IReplaceDocUnitSnapshotCommandParams> = {
  id: 'yudao-docs.command.replace-snapshot',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!isValidReplacementDocSnapshot(params?.snapshot)) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    const allowInViewMode = Boolean(params.allowInViewMode);
    if (!allowInViewMode && sdtService.getDocMode(unitId) === 'view') {
      return false;
    }

    const prevSnapClone = Tools.deepClone(docModel.getSnapshot());
    const prevMetaClone = Tools.deepClone(sdtService.getTemplateMetadata(unitId));

    try {
      const normalizedSnap = Tools.deepClone(params.snapshot);
      if (!normalizedSnap.id) {
        normalizedSnap.id = unitId;
      }
      normalizeDocDrawingsAndPluginResource(normalizedSnap);
      if (!isValidReplacementDocSnapshot(normalizedSnap)) {
        return false;
      }

      const auxChanged =
        (normalizedSnap.headers !== undefined &&
          !Tools.diffValue(prevSnapClone.headers ?? {}, normalizedSnap.headers ?? {})) ||
        (normalizedSnap.footers !== undefined &&
          !Tools.diffValue(prevSnapClone.footers ?? {}, normalizedSnap.footers ?? {})) ||
        (normalizedSnap.drawings !== undefined &&
          !Tools.diffValue(prevSnapClone.drawings ?? {}, normalizedSnap.drawings ?? {})) ||
        (normalizedSnap.drawingsOrder !== undefined &&
          !Tools.diffValue(prevSnapClone.drawingsOrder ?? [], normalizedSnap.drawingsOrder ?? [])) ||
        (normalizedSnap.documentStyle !== undefined &&
          !Tools.diffValue(prevSnapClone.documentStyle ?? {}, normalizedSnap.documentStyle ?? {})) ||
        (normalizedSnap.styles !== undefined &&
          !Tools.diffValue(prevSnapClone.styles ?? {}, normalizedSnap.styles ?? {})) ||
        (normalizedSnap.tableSource !== undefined &&
          !Tools.diffValue(prevSnapClone.tableSource ?? {}, normalizedSnap.tableSource ?? {}));

      syncSnapshotAuxFields(docModel, normalizedSnap);
      reinitializeDocHeaderFooterModels(docModel);
      syncDocDrawingsToUniverServices(accessor, unitId, normalizedSnap);

      const snapMeta = readDocTemplateMetadataFromSnapshot(normalizedSnap);
      sdtService.setTemplateMetadata(unitId, snapMeta);

      const ok = executeBodyUpdateViaRichTextMutation(
        accessor,
        docModel,
        normalizedSnap.body!,
        0,
        true,
        allowInViewMode,
        auxChanged
      );

      if (!ok) {
        restoreDocUnitStateOnFailure(accessor, docModel, unitId, prevSnapClone, prevMetaClone);
        return false;
      }

      sdtService.bumpRevision(unitId);
      return true;
    } catch {
      restoreDocUnitStateOnFailure(accessor, docModel, unitId, prevSnapClone, prevMetaClone);
      return false;
    }
  },
};

export interface ISetDocModeCommandParams {
  unitId?: string;
  mode: DocWorkMode;
}

export const SetDocModeCommand: ICommand<ISetDocModeCommandParams> = {
  id: 'yudao-docs.command.set-mode',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.mode) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel) return false;
    accessor.get(IDocSdtService).setDocMode(docModel.getUnitId(), params.mode);
    return true;
  },
};

export interface ISetDocTableRowLoopCommandParams {
  unitId?: string;
  tableId: string;
  rowIndex: number;
  config: Omit<IDocTableRowLoopConfig, 'tableId' | 'rowIndex'> | null;
}

export const SetDocTableRowLoopCommand: ICommand<ISetDocTableRowLoopCommandParams> = {
  id: 'yudao-docs.command.set-table-row-loop',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.tableId || typeof params.rowIndex !== 'number') return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel) return false;
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(docModel.getUnitId()) === 'view') return false;

    sdtService.setTableRowLoop(
      docModel.getUnitId(),
      params.config
        ? {
            tableId: params.tableId,
            rowIndex: params.rowIndex,
            ...params.config,
          }
        : null,
      params.tableId,
      params.rowIndex
    );
    return true;
  },
};

export interface IEvaluateDocTableFormulasCommandParams {
  unitId?: string;
}

export const EvaluateDocTableFormulasCommand: ICommand<IEvaluateDocTableFormulasCommandParams> = {
  id: 'yudao-docs.command.evaluate-table-formulas',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel) return false;
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(docModel.getUnitId()) === 'view') return false;

    const evaluated = evaluateDocTableFormulas(docModel.getSnapshot());
    if (!evaluated.body) return false;
    sdtService.setTemplateMetadata(
      docModel.getUnitId(),
      readDocTemplateMetadataFromSnapshot(evaluated)
    );
    return executeBodyUpdateViaRichTextMutation(accessor, docModel, evaluated.body, undefined, true);
  },
};

export interface ISaveDocVersionCommandParams {
  unitId?: string;
  label?: string;
}

export const SaveDocVersionCommand: ICommand<ISaveDocVersionCommandParams> = {
  id: 'yudao-docs.command.save-version',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel) return false;
    return Boolean(accessor.get(IDocSdtService).saveVersionSnapshot(docModel.getUnitId(), params?.label));
  },
};

export interface IRestoreDocVersionCommandParams {
  unitId?: string;
  versionId: string;
}

export const RestoreDocVersionCommand: ICommand<IRestoreDocVersionCommandParams> = {
  id: 'yudao-docs.command.restore-version',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.versionId) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel) return false;
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(docModel.getUnitId()) === 'view') return false;

    const version = sdtService.getVersionSnapshot(docModel.getUnitId(), params.versionId);
    if (!version?.snapshot.body) return false;

    syncSnapshotAuxFields(docModel, version.snapshot);
    accessor
      .get(IDocSdtService)
      .setTemplateMetadata(docModel.getUnitId(), readDocTemplateMetadataFromSnapshot(version.snapshot));
    return executeBodyUpdateViaRichTextMutation(accessor, docModel, version.snapshot.body, 0, true);
  },
};

export interface ISetDocTrackChangesCommandParams {
  unitId?: string;
  enabled: boolean;
  author?: string;
}

export const SetDocTrackChangesCommand: ICommand<ISetDocTrackChangesCommandParams> = {
  id: 'yudao-docs.command.set-track-changes',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.enabled !== 'boolean') return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    if (!docModel) return false;
    const sdtService = accessor.get(IDocSdtService);
    const unitId = docModel.getUnitId();
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prev = sdtService.getTemplateMetadata(unitId);
    sdtService.setTemplateMetadata(unitId, {
      ...prev,
      trackChangesEnabled: params.enabled,
      ...(params.author !== undefined ? { trackAuthor: params.author } : {}),
    });
    return true;
  },
};

export interface IRecordDocRevisionCommandParams {
  unitId?: string;
  type: DocTrackRevisionType;
  text?: string;
  index?: number;
  endIndex?: number;
  author?: string;
}

export const RecordDocRevisionCommand: ICommand<IRecordDocRevisionCommandParams> = {
  id: 'yudao-docs.command.record-revision',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.type) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const sdtService = accessor.get(IDocSdtService);
    const unitId = docModel.getUnitId();
    if (sdtService.getDocMode(unitId) === 'view') return false;

    let resolvedIndex = params.index;
    let resolvedEndIndex = params.endIndex;
    if (typeof resolvedIndex !== 'number') {
      try {
        const selService = accessor.get(DocSelectionManagerService);
        const activeRange = selService.getActiveTextRange();
        if (activeRange && typeof activeRange.startOffset === 'number') {
          resolvedIndex = activeRange.startOffset;
          if (
            params.type === 'delete' &&
            typeof resolvedEndIndex !== 'number' &&
            typeof activeRange.endOffset === 'number' &&
            activeRange.endOffset > activeRange.startOffset
          ) {
            resolvedEndIndex = activeRange.endOffset;
          }
        }
      } catch {
        // Headless environment without active selection
      }
    }

    const prevMeta = sdtService.getTemplateMetadata(unitId);
    const outcome = recordDocTrackRevisionOnSnapshot(
      docModel.getSnapshot(),
      {
        type: params.type,
        text: params.text,
        index: resolvedIndex,
        endIndex: resolvedEndIndex,
        author: params.author || prevMeta.trackAuthor,
      },
      prevMeta
    );
    if (!outcome.revision || !outcome.snapshot.body) return false;

    sdtService.setTemplateMetadata(unitId, outcome.metadata);
    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      outcome.snapshot.body,
      outcome.revision.endIndex,
      true
    );
  },
};

export interface IResolveDocRevisionCommandParams {
  unitId?: string;
  revisionId?: string;
  action: 'accept' | 'reject';
  all?: boolean;
}

export const ResolveDocRevisionCommand: ICommand<IResolveDocRevisionCommandParams> = {
  id: 'yudao-docs.command.resolve-revision',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.action || (!params.all && !params.revisionId)) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const sdtService = accessor.get(IDocSdtService);
    const unitId = docModel.getUnitId();
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevMeta = sdtService.getTemplateMetadata(unitId);
    const outcome = resolveDocTrackRevisionOnSnapshot(docModel.getSnapshot(), params, prevMeta);
    if (outcome.resolvedCount === 0 || !outcome.snapshot.body) return false;

    sdtService.setTemplateMetadata(unitId, outcome.metadata);
    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      outcome.snapshot.body,
      undefined,
      true
    );
  },
};

export function resolveActiveInsertOffset(accessor: IAccessor, body: IDocumentBody, explicitOffset?: number): number {
  if (typeof explicitOffset === 'number') return explicitOffset;
  try {
    const selService = accessor.get(DocSelectionManagerService);
    const activeRange = selService.getActiveTextRange();
    if (activeRange && typeof activeRange.startOffset === 'number') {
      return activeRange.startOffset;
    }
  } catch {
    // Headless environment without active selection
  }
  return Math.max(0, body.dataStream.length - 2);
}

export interface ISetDocActiveRoleCommandParams {
  unitId?: string;
  role?: string;
}

export const SetDocActiveRoleCommand: ICommand<ISetDocActiveRoleCommandParams> = {
  id: 'yudao-docs.command.set-active-role',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const docModel = getTargetDocModel(accessor, params?.unitId);
    if (!docModel) return false;
    accessor.get(IDocSdtService).setActiveRole(docModel.getUnitId(), params?.role);
    return true;
  },
};

export interface IInsertDocMedicalFormulaCommandParams {
  unitId?: string;
  offset?: number;
  blockId?: string;
  spec: IDocMedicalFormulaSpec;
}

export const InsertDocMedicalFormulaCommand: ICommand<IInsertDocMedicalFormulaCommandParams> = {
  id: 'yudao-docs.command.insert-medical-formula',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const layout = layoutMedicalFormulaWidget(params.spec);
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const liveSnap = docModel.getSnapshot();

    // Re-edit in place if `blockId` already exists on the document
    if (params.blockId && (liveSnap.drawings as Record<string, any> | undefined)?.[params.blockId]) {
      const drw = (liveSnap.drawings as Record<string, any>)[params.blockId];
      drw.source = layout.dataUri;
      drw.transform = {
        ...(drw.transform ?? {}),
        width: layout.widthPt,
        height: layout.heightPt,
      };
      drw.docTransform = {
        ...(drw.docTransform ?? {}),
        size: { width: layout.widthPt, height: layout.heightPt },
      };
      const nextMeta = {
        ...prevMeta,
        medicalFormulas: {
          ...(prevMeta.medicalFormulas ?? {}),
          [params.blockId]: {
            blockId: params.blockId,
            spec: Tools.deepClone(params.spec),
            widthPt: layout.widthPt,
            heightPt: layout.heightPt,
            plainSummary: layout.plainSummary,
          },
        },
      };
      sdtService.setTemplateMetadata(unitId, nextMeta);
      return true;
    }

    const offset = resolveActiveInsertOffset(accessor, prevBody, params.offset);
    const inserted = insertInlineDrawingIntoSnapshot(liveSnap, {
      offset,
      blockId: params.blockId || params.spec.id || `med_fml_${ Math.random().toString(36).slice(2, 8) }`,
      dataUri: layout.dataUri,
      widthPt: layout.widthPt,
      heightPt: layout.heightPt,
      title: layout.plainSummary,
    });

    if (prevMeta.revisions?.length) {
      prevMeta.revisions = shiftTrackRevisions(prevMeta.revisions, inserted.insertOffset, 0, 1);
    }
    if (prevMeta.codeBlocks?.length) {
      prevMeta.codeBlocks = prevMeta.codeBlocks.map((cb) =>
        cb.startIndex >= inserted.insertOffset
          ? { ...cb, startIndex: cb.startIndex + 1, endIndex: cb.endIndex + 1 }
          : cb
      );
    }

    const nextMeta = {
      ...prevMeta,
      medicalFormulas: {
        ...(prevMeta.medicalFormulas ?? {}),
        [inserted.blockId]: {
          blockId: inserted.blockId,
          spec: Tools.deepClone(params.spec),
          widthPt: layout.widthPt,
          heightPt: layout.heightPt,
          plainSummary: layout.plainSummary,
        },
      },
    };
    writeDocTemplateMetadataToSnapshot(inserted.snapshot, nextMeta);
    syncSnapshotAuxFields(docModel, inserted.snapshot);
    sdtService.setTemplateMetadata(unitId, nextMeta);

    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      inserted.snapshot.body!,
      inserted.endOffset,
      true
    );
  },
};

export interface IInsertDocCodeBlockCommandParams {
  unitId?: string;
  offset?: number;
  id?: string;
  code: string;
  language?: string;
}

export const InsertDocCodeBlockCommand: ICommand<IInsertDocCodeBlockCommandParams> = {
  id: 'yudao-docs.command.insert-code-block',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (typeof params?.code !== 'string') return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const offset = resolveActiveInsertOffset(accessor, prevBody, params.offset);
    const inserted = insertSyntaxCodeBlockIntoSnapshot(
      docModel.getSnapshot(),
      {
        id: params.id,
        code: params.code,
        language: params.language,
      },
      offset
    );

    const insertedLen = inserted.entry.endIndex - inserted.entry.startIndex;
    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    if (prevMeta.revisions?.length && insertedLen > 0) {
      prevMeta.revisions = shiftTrackRevisions(
        prevMeta.revisions,
        inserted.entry.startIndex,
        0,
        insertedLen
      );
    }
    const existingCodeBlocks = (prevMeta.codeBlocks ?? []).map((cb) =>
      cb.startIndex >= inserted.entry.startIndex
        ? { ...cb, startIndex: cb.startIndex + insertedLen, endIndex: cb.endIndex + insertedLen }
        : cb
    );
    const nextMeta = {
      ...prevMeta,
      codeBlocks: [...existingCodeBlocks, inserted.entry],
    };
    sdtService.setTemplateMetadata(unitId, nextMeta);

    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      inserted.snapshot.body!,
      inserted.endOffset,
      true
    );
  },
};

export interface IInsertDocQrOrBarcodeBlockCommandParams {
  unitId?: string;
  offset?: number;
  blockId?: string;
  spec: IDocBarcodeBlockSpec;
}

export const InsertDocQrOrBarcodeBlockCommand: ICommand<IInsertDocQrOrBarcodeBlockCommandParams> = {
  id: 'yudao-docs.command.insert-qr-or-barcode',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.spec) return false;
    const docModel = getTargetDocModel(accessor, params.unitId);
    const prevBody = docModel?.getSnapshot().body;
    if (!docModel || !prevBody) return false;
    const unitId = docModel.getUnitId();
    const sdtService = accessor.get(IDocSdtService);
    if (sdtService.getDocMode(unitId) === 'view') return false;

    const prevMeta = Tools.deepClone(sdtService.getTemplateMetadata(unitId));
    const widthPt = params.spec.widthPt ?? (params.spec.kind === 'barcode' ? 140 : 68);
    const heightPt = params.spec.heightPt ?? (params.spec.kind === 'barcode' ? 44 : 68);
    const dataUri = buildQrOrBarcodeDataUri(params.spec, prevMeta.sampleData);

    const offset = resolveActiveInsertOffset(accessor, prevBody, params.offset);
    const inserted = insertInlineDrawingIntoSnapshot(docModel.getSnapshot(), {
      offset,
      blockId:
        params.blockId ||
        params.spec.id ||
        `${params.spec.kind === 'barcode' ? 'bar' : 'qr'}_${Math.random().toString(36).slice(2, 8)}`,
      dataUri,
      widthPt,
      heightPt,
      title: params.spec.label || params.spec.value || params.spec.bindingPath || params.spec.kind,
    });

    if (prevMeta.revisions?.length) {
      prevMeta.revisions = shiftTrackRevisions(prevMeta.revisions, inserted.insertOffset, 0, 1);
    }
    if (prevMeta.codeBlocks?.length) {
      prevMeta.codeBlocks = prevMeta.codeBlocks.map((cb) =>
        cb.startIndex >= inserted.insertOffset
          ? { ...cb, startIndex: cb.startIndex + 1, endIndex: cb.endIndex + 1 }
          : cb
      );
    }

    const nextMeta = {
      ...prevMeta,
      barcodeBlocks: {
        ...(prevMeta.barcodeBlocks ?? {}),
        [inserted.blockId]: {
          blockId: inserted.blockId,
          spec: Tools.deepClone(params.spec),
          widthPt,
          heightPt,
        },
      },
    };
    writeDocTemplateMetadataToSnapshot(inserted.snapshot, nextMeta);
    syncSnapshotAuxFields(docModel, inserted.snapshot);
    sdtService.setTemplateMetadata(unitId, nextMeta);

    return executeBodyUpdateViaRichTextMutation(
      accessor,
      docModel,
      inserted.snapshot.body!,
      inserted.endOffset,
      true
    );
  },
};

export * from './doc-v204.command';
export * from './doc-wave2.command';
export * from './doc-batch3.command';
export * from './doc-round1.command';
export * from './doc-round3.command';
export * from './doc-pro.command';
