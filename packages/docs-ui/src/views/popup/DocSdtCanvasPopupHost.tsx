import {
  CustomRangeType,
  type DocumentDataModel,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { DocSelectionManagerService } from '@univerjs/docs';
import { DocEventManagerService } from '@univerjs/docs-ui';
import { IRenderManagerService } from '@univerjs/engine-render';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  applyCopyPolicyToSelectedText,
  autoCropCanvasToPngDataUrl,
  canRoleEditSdtControl,
  DEFAULT_CASCADER_OPTIONS,
  type DocSdtKind,
  evaluateSafeDocExpression,
  getDocCopyPastePolicyFromSnapshot,
  type IDocCascaderNode,
  type IDocResolvedSdtControl,
  IDocSdtService,
  type IDocSignatureStroke,
  InsertDocSdtCommand,
  isOffsetReadonlyByArea,
  JumpDocSdtControlCommand,
  listDocSdtControls,
  normalizeSdtListItems,
  parseDateRangePair,
  parseSdtRangeToResolved,
  renderSignatureStrokesToSvgDataUri,
  resolveCascaderPath,
  UpdateDocSdtValueCommand,
} from '@yudao/univer-docs';
import React, { useEffect, useRef, useState } from 'react';
import {
  IDocsUIFeatureService,
  isDocSdtKindAllowed,
} from '../../services/docs-ui-feature.service';
import { YUDAO_DOC_FIELD_DND_MIME } from '../left-sidebar/DocLeftSidebar';

interface IPopoverState {
  control: IDocResolvedSdtControl;
  x: number;
  y: number;
}

const SIGNATURE_PEN_COLORS = [
  { hex: '#1B1C1F', label: '墨黑' },
  { hex: '#2C53F1', label: '签字蓝' },
  { hex: '#DC2626', label: '朱砂红' },
] as const;

function redrawSignatureCanvas(
  canvas: HTMLCanvasElement | null,
  strokes: IDocSignatureStroke[]
): void {
  const ctx = canvas?.getContext('2d');
  if (!canvas || !ctx) return;
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  for (const stroke of strokes) {
    if (stroke.points.length === 0) continue;
    ctx.strokeStyle = stroke.color;
    ctx.lineWidth = stroke.lineWidth;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    ctx.moveTo(stroke.points[0].x, stroke.points[0].y);
    for (let i = 1; i < stroke.points.length; i++) {
      ctx.lineTo(stroke.points[i].x, stroke.points[i].y);
    }
    if (stroke.points.length === 1) {
      ctx.lineTo(stroke.points[0].x + 0.1, stroke.points[0].y + 0.1);
    }
    ctx.stroke();
  }
}

export const DocSdtCanvasPopupHost: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const renderManagerService = useDependency(IRenderManagerService);
  const selectionManagerService = useDependency(DocSelectionManagerService);
  const commandService = useDependency(ICommandService);
  const sdtService = useDependency(IDocSdtService);
  const featureService = useDependency(IDocsUIFeatureService);
  const features = useObservable(featureService.features$, featureService.getFeatures());

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    false,
    [instanceService]
  );

  const [popover, setPopover] = useState<IPopoverState | null>(null);
  const [draftText, setDraftText] = useState<string>('');
  const [draftRangeStart, setDraftRangeStart] = useState<string>('');
  const [draftRangeEnd, setDraftRangeEnd] = useState<string>('');
  const [cascaderValues, setCascaderValues] = useState<string[]>([]);
  const [sigPenColor, setSigPenColor] = useState<string>('#1B1C1F');
  const [sigStrokes, setSigStrokes] = useState<IDocSignatureStroke[]>([]);
  const [isDrawingSig, setIsDrawingSig] = useState<boolean>(false);

  const metaTick = useObservable(sdtService.metadataChange$, '');
  const lastPointerPosRef = useRef<{ x: number; y: number }>({ x: 380, y: 180 });
  const popoverRef = useRef<HTMLDivElement | null>(null);
  const sigPopupCanvasRef = useRef<HTMLCanvasElement | null>(null);
  const picFileInputRef = useRef<HTMLInputElement | null>(null);
  void metaTick;

  // Track pointer coordinates, HTML5 field drag-and-drop, Tab jump in form mode & copy/paste policies
  useEffect(() => {
    if (!unit) return;
    const unitId = unit.getUnitId();
    const renderUnit = renderManagerService.getRenderUnitById(unitId);
    const canvasEl = renderUnit?.engine?.getCanvasElement?.()?.parentElement ?? null;
    const targetNode: EventTarget | null =
      canvasEl ?? (typeof document !== 'undefined' ? document : null);
    if (!targetNode) return;

    const onPointerDown = (ev: Event) => {
      const e = ev as PointerEvent;
      if (popoverRef.current && e.target && popoverRef.current.contains(e.target as Node)) {
        return;
      }
      lastPointerPosRef.current = { x: e.clientX, y: e.clientY };
      setPopover(null);
    };

    const onDragOver = (ev: Event) => {
      const e = ev as DragEvent;
      if (!featureService.getFeatures().fieldDrag) return;
      const types = Array.from(e.dataTransfer?.types ?? []);
      if (types.includes(YUDAO_DOC_FIELD_DND_MIME)) {
        e.preventDefault();
        if (e.dataTransfer) {
          e.dataTransfer.dropEffect = 'copy';
        }
      }
    };

    const onDrop = (ev: Event) => {
      const e = ev as DragEvent;
      if (!featureService.getFeatures().fieldDrag) return;
      const raw = e.dataTransfer?.getData(YUDAO_DOC_FIELD_DND_MIME);
      if (!raw) return;
      e.preventDefault();
      e.stopPropagation();
      if (sdtService.getDocMode(unitId) === 'view') return;
      try {
        const parsed = JSON.parse(raw) as {
          key?: string;
          label?: string;
          kind?: DocSdtKind;
          options?: Array<{ displayText: string; value: string }>;
        };
        if (!parsed.key) return;
        const kind: DocSdtKind = parsed.kind ?? 'text';
        if (!isDocSdtKindAllowed(featureService.getFeatures(), kind)) return;
        commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
          unitId,
          spec: {
            kind,
            alias: parsed.label || parsed.key,
            tag: parsed.key.replace(/\./g, '_'),
            bindingPath: parsed.key,
            lock: 'sdtLocked',
            required: true,
            listItems: parsed.options,
          },
        });
      } catch {
        // Ignore malformed drag payload
      }
    };

    const onKeyDown = (ev: Event) => {
      const e = ev as KeyboardEvent;
      if (e.key !== 'Tab') return;
      if (sdtService.getDocMode(unitId) !== 'form') return;
      const tgt = e.target as HTMLElement | null;
      if (
        tgt &&
        (tgt.tagName === 'INPUT' || tgt.tagName === 'TEXTAREA' || tgt.tagName === 'SELECT') &&
        (!popoverRef.current || !popoverRef.current.contains(tgt))
      ) {
        return;
      }
      e.preventDefault();
      setPopover(null);
      commandService.syncExecuteCommand(JumpDocSdtControlCommand.id, {
        unitId,
        direction: e.shiftKey ? 'prev' : 'next',
      });
    };

    const onCopy = (ev: Event) => {
      const e = ev as ClipboardEvent;
      const snap = unit.getSnapshot();
      const policy = getDocCopyPastePolicyFromSnapshot(snap);
      if (policy.copyDisabled) {
        e.preventDefault();
        e.stopPropagation();
        return;
      }
      if (policy.copyCopyrightSuffix && e.clipboardData) {
        const activeRange = selectionManagerService.getActiveTextRange();
        const stream = snap.body?.dataStream ?? '';
        const selectedFromDoc =
          activeRange &&
          typeof activeRange.startOffset === 'number' &&
          typeof activeRange.endOffset === 'number' &&
          activeRange.endOffset > activeRange.startOffset
            ? stream
                .slice(activeRange.startOffset, activeRange.endOffset)
                .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
            : typeof window !== 'undefined'
              ? window.getSelection()?.toString() || ''
              : '';
        if (selectedFromDoc.trim()) {
          const applied = applyCopyPolicyToSelectedText(selectedFromDoc, policy);
          e.clipboardData.setData('text/plain', applied.text);
          e.preventDefault();
        }
      }
    };

    const onPaste = (ev: Event) => {
      const e = ev as ClipboardEvent;
      const snap = unit.getSnapshot();
      const activeId = sdtService.getActiveControlId();
      if (activeId) {
        const hitCtrl = listDocSdtControls(snap, { includeSegments: false }).find(
          (c) => c.id === activeId
        );
        if (hitCtrl?.pasteDisabled) {
          e.preventDefault();
          e.stopPropagation();
          return;
        }
      }
      const policy = getDocCopyPastePolicyFromSnapshot(snap);
      if (policy.pastePlainTextOnly && e.clipboardData) {
        const types = Array.from(e.clipboardData.types ?? []);
        if (types.includes('text/html')) {
          const plain = e.clipboardData.getData('text/plain');
          e.stopPropagation();
          e.preventDefault();
          if (plain && typeof document !== 'undefined') {
            document.execCommand?.('insertText', false, plain);
          }
        }
      }
    };

    targetNode.addEventListener('pointerdown', onPointerDown, true);
    targetNode.addEventListener('dragover', onDragOver);
    targetNode.addEventListener('drop', onDrop);
    targetNode.addEventListener('keydown', onKeyDown, true);
    targetNode.addEventListener('copy', onCopy, true);
    targetNode.addEventListener('paste', onPaste, true);
    return () => {
      targetNode.removeEventListener('pointerdown', onPointerDown, true);
      targetNode.removeEventListener('dragover', onDragOver);
      targetNode.removeEventListener('drop', onDrop);
      targetNode.removeEventListener('keydown', onKeyDown, true);
      targetNode.removeEventListener('copy', onCopy, true);
      targetNode.removeEventListener('paste', onPaste, true);
    };
  }, [unit, renderManagerService, selectionManagerService, commandService, sdtService, featureService]);

  // Sync cursor selection to activeControlId in Inspector
  useEffect(() => {
    if (!unit) return;
    const sub = selectionManagerService.textSelection$.subscribe(() => {
      const activeRange = selectionManagerService.getActiveTextRange();
      const body = unit.getSnapshot().body;
      if (!activeRange || !body?.customRanges) return;
      const offset = activeRange.startOffset ?? 0;
      // Prefer innermost SDT control when nested inside a `'group'` SDT
      const hits = body.customRanges
        .filter(
          (r) =>
            r.rangeType === CustomRangeType.SDT &&
            offset >= r.startIndex &&
            offset <= r.endIndex + 1
        )
        .sort((a, b) => a.endIndex - a.startIndex - (b.endIndex - b.startIndex));
      sdtService.setActiveControlId(hits[0] ? hits[0].rangeId : null);
    });
    return () => sub.unsubscribe();
  }, [unit, selectionManagerService, sdtService]);

  // Listen to native Univer `DocEventManagerService.clickCustomRanges$` for 1-click SDT widgets!
  useEffect(() => {
    if (!unit) return;
    const unitId = unit.getUnitId();

    let clickSub: { unsubscribe(): void } | null = null;
    const tryBindRenderEvents = () => {
      const renderUnit = renderManagerService.getRenderUnitById(unitId);
      if (!renderUnit) return false;
      try {
        const docEventService = renderUnit.with(DocEventManagerService);
        clickSub = docEventService.clickCustomRanges$.subscribe((payload: any) => {
          const range = payload?.range;
          if (!range || range.rangeType !== CustomRangeType.SDT) return;

          if (sdtService.getDocMode(unitId) === 'view') return;
          sdtService.setActiveControlId(range.rangeId);
          if (!featureService.getFeatures().sdtControls) return;

          const body = unit.getSnapshot().body;
          if (!body) return;
          const latestRange = body.customRanges?.find((r) => r.rangeId === range.rangeId) ?? range;
          const resolved = parseSdtRangeToResolved(body, latestRange);
          if (!resolved || resolved.kind === 'group') return;

          const isContentLocked =
            resolved.lock === 'contentLocked' || resolved.lock === 'sdtContentLocked';
          const currentMode = sdtService.getDocMode(unitId);
          const currentActiveRole = sdtService.getActiveRole(unitId);
          const roleAllowed = canRoleEditSdtControl(resolved, currentMode, currentActiveRole);
          const normalizedOptions = normalizeSdtListItems(resolved) ?? [];

          // Single boolean checkbox (no multi-option list): instant 1-click toggle right on the page!
          if (resolved.kind === 'checkbox' && normalizedOptions.length === 0) {
            if (!isContentLocked && roleAllowed) {
              commandService.syncExecuteCommand(UpdateDocSdtValueCommand.id, {
                unitId,
                controlId: resolved.id,
                value: !resolved.checked,
              });
              return;
            }
            if (isContentLocked) return;
          }

          const { x, y } = lastPointerPosRef.current;
          const clampedX = Math.min(Math.max(24, x - 40), window.innerWidth - 340);
          const clampedY = Math.min(Math.max(64, y + 16), window.innerHeight - 280);
          const strVal = typeof resolved.value === 'string' ? resolved.value : '';
          setDraftText(strVal);
          setSigStrokes([]);
          setIsDrawingSig(false);
          if (resolved.kind === 'dateRange') {
            const pair = parseDateRangePair(strVal);
            setDraftRangeStart(pair?.startIso || '');
            setDraftRangeEnd(pair?.endIso || '');
          }
          if (resolved.kind === 'cascader') {
            const parsedPath = resolveCascaderPath(
              resolved.cascaderOptions,
              strVal,
              resolved.cascaderSeparator ?? ' / '
            );
            setCascaderValues(parsedPath.values);
          }
          setPopover({
            control: resolved,
            x: clampedX,
            y: clampedY,
          });
        });
        return true;
      } catch {
        return false;
      }
    };

    if (!tryBindRenderEvents()) {
      const timer = setInterval(() => {
        if (tryBindRenderEvents()) clearInterval(timer);
      }, 250);
      return () => {
        clearInterval(timer);
        clickSub?.unsubscribe();
      };
    }

    return () => clickSub?.unsubscribe();
  }, [unit, renderManagerService, commandService, sdtService, featureService]);

  if (!popover || !unit || !features.sdtControls) return null;

  const { control } = popover;
  const currentMode = sdtService.getDocMode(unit.getUnitId());
  const currentActiveRole = sdtService.getActiveRole(unit.getUnitId());
  const isRoleBlocked = !canRoleEditSdtControl(control, currentMode, currentActiveRole);
  const isAreaReadOnly = isOffsetReadonlyByArea(
    unit.getSnapshot(),
    control.startIndex,
    currentMode
  );
  const isReadOnly =
    control.lock === 'contentLocked' ||
    control.lock === 'sdtContentLocked' ||
    isRoleBlocked ||
    isAreaReadOnly;

  const normalizedItems = normalizeSdtListItems(control) ?? [];

  const applyValue = (val: string | boolean) => {
    commandService.syncExecuteCommand(UpdateDocSdtValueCommand.id, {
      unitId: unit.getUnitId(),
      controlId: control.id,
      segmentId: control.segmentId,
      value: val,
    });
    setPopover(null);
  };

  const evaluateCalculatorDraft = (): string => {
    const expr = draftText.trim();
    if (!expr) return '';
    const evaluated = evaluateSafeDocExpression(
      expr.startsWith('=') ? expr : `=${expr}`,
      {}
    );
    if (evaluated != null && String(evaluated).trim() !== '') {
      return String(evaluated);
    }
    return draftText;
  };

  return (
    <div
      ref={popoverRef}
      className="yudao-doc-sdt-popover"
      style={{ left: popover.x, top: popover.y, minWidth: 268 }}
      onClick={(e) => e.stopPropagation()}
    >
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8 }}>
        <div style={{ fontWeight: 600, fontSize: 12.5, color: '#1b1c1f' }}>
          {control.alias}
          {control.required && <span style={{ color: '#d93025', marginLeft: 3 }}>*</span>}
        </div>
        <span
          style={{
            fontSize: 10.5,
            padding: '1px 6px',
            borderRadius: 999,
            background: isReadOnly ? '#eeeff1' : '#f3f5ff',
            color: isReadOnly ? '#4e5565' : '#2c53f1',
            fontWeight: 500,
          }}
        >
          {isRoleBlocked
            ? `仅限 ${(control.editableRoles ?? []).join('/')}`
            : isReadOnly
              ? '内容只读'
              : control.lock === 'sdtLocked'
                ? '防删保护'
                : '可编辑'}
        </span>
      </div>

      {control.hint && (
        <div
          style={{
            fontSize: 11,
            color: '#4E5565',
            background: '#F9FAFB',
            border: '1px solid #E3E5EA',
            borderRadius: 5,
            padding: '4px 8px',
            lineHeight: 1.4,
          }}
        >
          提示：{control.hint}
        </div>
      )}

      {isRoleBlocked ? (
        <div style={{ fontSize: 11.5, color: '#4e5565', lineHeight: 1.5 }}>
          当前签署角色为「{currentActiveRole}」，该填写域仅允许角色「
          {(control.editableRoles ?? []).join(' / ')}」在表单协同签署时修改。
        </div>
      ) : isReadOnly ? (
        <div style={{ fontSize: 11.5, color: '#4e5565', lineHeight: 1.5 }}>
          该控件已被设置为只读保护，可在右侧检查器解锁后修改。
        </div>
      ) : control.kind === 'dropDownList' || control.kind === 'comboBox' ? (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
          {normalizedItems.map((item) => {
            const label = item.displayText || item.value;
            const selected = control.value === item.value || control.displayText === label;
            return (
              <button
                key={item.value}
                type="button"
                className={`yudao-doc-mini-btn ${selected ? 'is-soft-primary' : ''}`}
                style={{ textAlign: 'left', padding: '6px 10px' }}
                onClick={() => applyValue(item.value)}
              >
                {selected ? '• ' : ''}
                {label}
              </button>
            );
          })}
        </div>
      ) : control.kind === 'radio' ? (
        <div
          style={{
            display: 'flex',
            flexDirection: control.layoutDirection === 'column' ? 'column' : 'row',
            flexWrap: 'wrap',
            gap: 6,
          }}
        >
          {normalizedItems.map((item) => {
            const label = item.displayText || item.value;
            const selected = control.value === item.value || control.displayText === label;
            return (
              <button
                key={item.value}
                type="button"
                className={`yudao-doc-mini-btn ${selected ? 'is-soft-primary' : ''}`}
                style={{ textAlign: 'left', padding: '5px 10px' }}
                onClick={() => applyValue(item.value)}
              >
                {selected ? '(o) ' : '( ) '}
                {label}
              </button>
            );
          })}
        </div>
      ) : control.kind === 'multiSelect' || (control.kind === 'checkbox' && normalizedItems.length > 0) ? (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
          <div
            style={{
              display: 'flex',
              flexDirection:
                control.kind === 'checkbox' && control.layoutDirection === 'row'
                  ? 'row'
                  : 'column',
              flexWrap: 'wrap',
              gap: 6,
            }}
          >
            {normalizedItems.map((item) => {
              const label = item.displayText || item.value;
              const selectedSet = new Set(
                String(draftText || (typeof control.value === 'string' ? control.value : '') || '')
                  .split(/[,，;；]/)
                  .map((s) => s.trim())
                  .filter(Boolean)
              );
              const checked = selectedSet.has(item.value) || selectedSet.has(label);
              const markBadge =
                control.kind === 'checkbox' && control.checkboxMarkType === 'cross'
                  ? checked
                    ? '[X]'
                    : '[ ]'
                  : null;
              return (
                <label
                  key={item.value}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: 5,
                    fontSize: 12,
                    cursor: 'pointer',
                    padding: '2px 4px',
                  }}
                >
                  <input
                    type="checkbox"
                    checked={checked}
                    onChange={(e) => {
                      const next = new Set(selectedSet);
                      next.delete(label);
                      if (e.target.checked) next.add(item.value);
                      else next.delete(item.value);
                      setDraftText(Array.from(next).join(','));
                    }}
                  />
                  {markBadge && (
                    <span style={{ fontSize: 11, color: '#2C53F1', fontFamily: 'monospace' }}>
                      {markBadge}
                    </span>
                  )}
                  <span>{label}</span>
                </label>
              );
            })}
          </div>
          <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 6, marginTop: 4 }}>
            <button type="button" className="yudao-doc-mini-btn" onClick={() => applyValue('')}>
              清空
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn is-primary"
              onClick={() => applyValue(draftText)}
            >
              确认选择
            </button>
          </div>
        </div>
      ) : control.kind === 'picture' ? (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
          {typeof control.value === 'string' && control.value.startsWith('data:image/') && (
            <div
              style={{
                border: '1px solid #E3E5EA',
                borderRadius: 6,
                padding: 6,
                background: '#F9FAFB',
                textAlign: 'center',
              }}
            >
              <img
                src={control.value}
                alt={control.alias}
                style={{ maxWidth: 220, maxHeight: 110, objectFit: 'contain' }}
              />
            </div>
          )}
          <input
            ref={picFileInputRef}
            type="file"
            accept="image/png,image/jpeg,image/svg+xml,image/webp"
            style={{ display: 'none' }}
            onChange={(e) => {
              const file = e.target.files?.[0];
              if (!file) return;
              const reader = new FileReader();
              reader.onload = () => {
                if (typeof reader.result === 'string') {
                  applyValue(reader.result);
                }
              };
              reader.readAsDataURL(file);
            }}
          />
          <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 6 }}>
            <button type="button" className="yudao-doc-mini-btn" onClick={() => applyValue('')}>
              清空图片
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn is-primary"
              onClick={() => picFileInputRef.current?.click()}
            >
              上传图片
            </button>
          </div>
        </div>
      ) : control.kind === 'signature' ? (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
            <div style={{ display: 'flex', gap: 4 }}>
              {SIGNATURE_PEN_COLORS.map((pen) => (
                <button
                  key={pen.hex}
                  type="button"
                  className={`yudao-doc-mini-btn ${sigPenColor === pen.hex ? 'is-soft-primary' : ''}`}
                  style={{ padding: '2px 6px', fontSize: 10.5 }}
                  onClick={() => setSigPenColor(pen.hex)}
                >
                  <span
                    style={{
                      display: 'inline-block',
                      width: 8,
                      height: 8,
                      borderRadius: 999,
                      background: pen.hex,
                      marginRight: 4,
                    }}
                  />
                  {pen.label}
                </button>
              ))}
            </div>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              style={{ padding: '2px 6px', fontSize: 10.5 }}
              disabled={sigStrokes.length === 0}
              onClick={() => {
                const next = sigStrokes.slice(0, -1);
                setSigStrokes(next);
                redrawSignatureCanvas(sigPopupCanvasRef.current, next);
              }}
            >
              撤销上一笔
            </button>
          </div>
          <canvas
            ref={sigPopupCanvasRef}
            width={256}
            height={76}
            style={{
              border: '1px dashed #E3E5EA',
              borderRadius: 6,
              background: '#FFFFFF',
              cursor: 'crosshair',
              touchAction: 'none',
            }}
            onPointerDown={(e) => {
              const cvs = sigPopupCanvasRef.current;
              if (!cvs) return;
              const rect = cvs.getBoundingClientRect();
              const pt = { x: e.clientX - rect.left, y: e.clientY - rect.top };
              const next: IDocSignatureStroke[] = [
                ...sigStrokes,
                { points: [pt], color: sigPenColor, lineWidth: 2.2 },
              ];
              setSigStrokes(next);
              setIsDrawingSig(true);
              redrawSignatureCanvas(cvs, next);
            }}
            onPointerMove={(e) => {
              if (!isDrawingSig) return;
              const cvs = sigPopupCanvasRef.current;
              if (!cvs || sigStrokes.length === 0) return;
              const rect = cvs.getBoundingClientRect();
              const pt = { x: e.clientX - rect.left, y: e.clientY - rect.top };
              const next = [...sigStrokes];
              const last = next[next.length - 1];
              next[next.length - 1] = { ...last, points: [...last.points, pt] };
              setSigStrokes(next);
              redrawSignatureCanvas(cvs, next);
            }}
            onPointerUp={() => setIsDrawingSig(false)}
            onPointerLeave={() => setIsDrawingSig(false)}
          />
          <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 6 }}>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => {
                setSigStrokes([]);
                redrawSignatureCanvas(sigPopupCanvasRef.current, []);
                applyValue('');
              }}
            >
              清空签名
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn is-primary"
              onClick={() => {
                if (sigStrokes.length === 0) {
                  setPopover(null);
                  return;
                }
                const cropped =
                  (sigPopupCanvasRef.current
                    ? autoCropCanvasToPngDataUrl(sigPopupCanvasRef.current)
                    : '') ||
                  renderSignatureStrokesToSvgDataUri(sigStrokes)?.dataUri ||
                  '';
                if (cropped) {
                  applyValue(cropped);
                }
              }}
            >
              确认签署
            </button>
          </div>
        </div>
      ) : control.kind === 'cascader' ? (
        (() => {
          const rootTree: IDocCascaderNode[] =
            control.cascaderOptions && control.cascaderOptions.length > 0
              ? control.cascaderOptions
              : DEFAULT_CASCADER_OPTIONS;
          const sep = control.cascaderSeparator ?? ' / ';
          const columns: IDocCascaderNode[][] = [rootTree];
          let walkNodes = rootTree;
          for (const selVal of cascaderValues) {
            const hit = walkNodes.find((n) => n.value === selVal || n.label === selVal);
            if (hit?.children && hit.children.length > 0) {
              columns.push(hit.children);
              walkNodes = hit.children;
            } else {
              break;
            }
          }
          const resolvedPreview = resolveCascaderPath(
            rootTree,
            cascaderValues.join(sep),
            sep
          );

          return (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
              <div
                style={{
                  display: 'flex',
                  gap: 6,
                  maxHeight: 176,
                  overflowX: 'auto',
                  border: '1px solid #E3E5EA',
                  borderRadius: 6,
                  background: '#F9FAFB',
                  padding: 4,
                }}
              >
                {columns.map((colNodes, levelIdx) => (
                  <div
                    key={levelIdx}
                    style={{
                      minWidth: 96,
                      maxHeight: 166,
                      overflowY: 'auto',
                      display: 'flex',
                      flexDirection: 'column',
                      gap: 2,
                      borderRight:
                        levelIdx < columns.length - 1 ? '1px solid #E3E5EA' : 'none',
                      paddingRight: levelIdx < columns.length - 1 ? 4 : 0,
                    }}
                  >
                    {colNodes.map((nd) => {
                      const active = cascaderValues[levelIdx] === nd.value;
                      const hasChildren = Boolean(nd.children && nd.children.length > 0);
                      return (
                        <button
                          key={nd.value}
                          type="button"
                          onClick={() => {
                            const nextPath = [...cascaderValues.slice(0, levelIdx), nd.value];
                            setCascaderValues(nextPath);
                            if (!hasChildren) {
                              applyValue(nextPath.join(sep));
                            }
                          }}
                          style={{
                            display: 'flex',
                            justifyContent: 'space-between',
                            alignItems: 'center',
                            gap: 6,
                            padding: '5px 8px',
                            border: 'none',
                            borderRadius: 4,
                            fontSize: 11.5,
                            cursor: 'pointer',
                            textAlign: 'left',
                            background: active ? '#F3F5FF' : '#FFFFFF',
                            color: active ? '#2C53F1' : '#1B1C1F',
                            fontWeight: active ? 600 : 400,
                          }}
                        >
                          <span>{nd.label}</span>
                          {hasChildren && (
                            <span style={{ color: '#7D8698', fontSize: 10 }}>&gt;</span>
                          )}
                        </button>
                      );
                    })}
                  </div>
                ))}
              </div>
              <div
                style={{
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'center',
                  gap: 6,
                }}
              >
                <span style={{ fontSize: 11, color: '#4E5565' }}>
                  {resolvedPreview.displayText || '未选择'}
                </span>
                <div style={{ display: 'flex', gap: 6 }}>
                  <button
                    type="button"
                    className="yudao-doc-mini-btn"
                    onClick={() => {
                      setCascaderValues([]);
                      applyValue('');
                    }}
                  >
                    清空
                  </button>
                  <button
                    type="button"
                    className="yudao-doc-mini-btn is-primary"
                    onClick={() => applyValue(cascaderValues.join(sep))}
                  >
                    确认选择
                  </button>
                </div>
              </div>
            </div>
          );
        })()
      ) : control.kind === 'dateRange' ? (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
          <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
            <input
              type="date"
              min={control.minDate}
              max={control.maxDate}
              value={draftRangeStart}
              onChange={(e) => setDraftRangeStart(e.target.value)}
              style={{
                flex: 1,
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                padding: '5px 6px',
                fontSize: 11.5,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
            <span style={{ fontSize: 11.5, color: '#7d8698' }}>至</span>
            <input
              type="date"
              min={control.minDate}
              max={control.maxDate}
              value={draftRangeEnd}
              onChange={(e) => setDraftRangeEnd(e.target.value)}
              style={{
                flex: 1,
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                padding: '5px 6px',
                fontSize: 11.5,
                color: '#1b1c1f',
                background: '#ffffff',
              }}
            />
          </div>
          <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 6 }}>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => {
                const start = new Date();
                const end = new Date(start);
                end.setFullYear(start.getFullYear() + 1);
                applyValue(`${start.toISOString().slice(0, 10)} 至 ${end.toISOString().slice(0, 10)}`);
              }}
            >
              一年期
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn is-primary"
              onClick={() => {
                if (!draftRangeStart && !draftRangeEnd) {
                  applyValue('');
                  return;
                }
                const s = draftRangeStart || draftRangeEnd;
                const e = draftRangeEnd || draftRangeStart;
                applyValue(`${s} 至 ${e}`);
              }}
            >
              确认区间
            </button>
          </div>
        </div>
      ) : control.kind === 'date' ? (
        (() => {
          const fmt = control.dateFormat || 'YYYY-MM-DD';
          const hasTime = fmt.includes('HH') || fmt.includes('mm');
          const isYearMonth = fmt === 'YYYY-MM';
          const isYearOnly = fmt === 'YYYY';
          if (hasTime) {
            const dtVal = draftText.includes(' ')
              ? draftText.replace(' ', 'T').slice(0, 19)
              : draftText.slice(0, 19);
            return (
              <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
                <input
                  type="datetime-local"
                  step="1"
                  value={dtVal}
                  onChange={(e) => setDraftText(e.target.value.replace('T', ' '))}
                  style={{
                    flex: 1,
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    padding: '5px 8px',
                    fontSize: 11.5,
                    color: '#1b1c1f',
                    background: '#ffffff',
                  }}
                />
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => {
                    const now = new Date();
                    const pad = (n: number) => String(n).padStart(2, '0');
                    applyValue(
                      `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())} ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`
                    );
                  }}
                >
                  此刻
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn is-primary"
                  onClick={() => applyValue(draftText)}
                >
                  确认
                </button>
              </div>
            );
          }
          if (isYearMonth) {
            return (
              <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
                <input
                  type="month"
                  value={draftText.slice(0, 7)}
                  onChange={(e) => {
                    setDraftText(e.target.value);
                    if (e.target.value) applyValue(e.target.value);
                  }}
                  style={{
                    flex: 1,
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    padding: '5px 8px',
                    fontSize: 12,
                    color: '#1b1c1f',
                    background: '#ffffff',
                  }}
                />
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => applyValue(new Date().toISOString().slice(0, 7))}
                >
                  本月
                </button>
              </div>
            );
          }
          if (isYearOnly) {
            return (
              <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
                <input
                  type="number"
                  min={1900}
                  max={2100}
                  placeholder="YYYY"
                  value={draftText.slice(0, 4)}
                  onChange={(e) => setDraftText(e.target.value.slice(0, 4))}
                  style={{
                    flex: 1,
                    border: '1px solid #e3e5ea',
                    borderRadius: 6,
                    padding: '5px 8px',
                    fontSize: 12,
                    color: '#1b1c1f',
                    background: '#ffffff',
                  }}
                />
                <button
                  type="button"
                  className="yudao-doc-mini-btn"
                  onClick={() => applyValue(String(new Date().getFullYear()))}
                >
                  今年
                </button>
                <button
                  type="button"
                  className="yudao-doc-mini-btn is-primary"
                  onClick={() => applyValue(draftText.slice(0, 4))}
                >
                  确认
                </button>
              </div>
            );
          }
          return (
            <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
              <input
                type="date"
                min={control.minDate}
                max={control.maxDate}
                value={draftText.slice(0, 10)}
                onChange={(e) => {
                  setDraftText(e.target.value);
                  if (e.target.value) applyValue(e.target.value);
                }}
                style={{
                  flex: 1,
                  border: '1px solid #e3e5ea',
                  borderRadius: 6,
                  padding: '5px 8px',
                  fontSize: 12,
                  color: '#1b1c1f',
                  background: '#ffffff',
                }}
              />
              <button
                type="button"
                className="yudao-doc-mini-btn"
                onClick={() => applyValue(new Date().toISOString().slice(0, 10))}
              >
                今天
              </button>
            </div>
          );
        })()
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
          <input
            type={control.kind === 'number' && !control.calculatorEnabled ? 'number' : 'text'}
            autoFocus
            min={control.min}
            max={control.max}
            maxLength={control.maxLength}
            placeholder={control.placeholder || `请输入${control.alias}`}
            value={draftText}
            onPaste={(e) => {
              if (control.pasteDisabled) {
                e.preventDefault();
              }
            }}
            onChange={(e) => setDraftText(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                const finalVal = control.calculatorEnabled ? evaluateCalculatorDraft() : draftText;
                applyValue(finalVal);
              }
              if (e.key === 'Escape') setPopover(null);
            }}
            style={{
              border: '1px solid #e3e5ea',
              borderRadius: 6,
              padding: '6px 8px',
              fontSize: 12,
              color: '#1b1c1f',
              background: '#ffffff',
            }}
          />

          {control.calculatorEnabled && (
            <div
              style={{
                display: 'grid',
                gridTemplateColumns: 'repeat(4, 1fr)',
                gap: 4,
                padding: 5,
                borderRadius: 6,
                background: '#F9FAFB',
                border: '1px solid #E3E5EA',
              }}
            >
              {['7', '8', '9', '/', '4', '5', '6', '*', '1', '2', '3', '-', '0', '.', '=', '+'].map(
                (key) => (
                  <button
                    key={key}
                    type="button"
                    className={`yudao-doc-mini-btn ${key === '=' ? 'is-soft-primary' : ''}`}
                    style={{ padding: '4px 0', fontSize: 11.5, fontWeight: 600 }}
                    onClick={() => {
                      if (key === '=') {
                        setDraftText(evaluateCalculatorDraft());
                      } else {
                        setDraftText((prev) => `${prev}${key}`);
                      }
                    }}
                  >
                    {key}
                  </button>
                )
              )}
              <button
                type="button"
                className="yudao-doc-mini-btn"
                style={{ gridColumn: 'span 2', padding: '3px 0', fontSize: 11 }}
                onClick={() => setDraftText('')}
              >
                清零 (C)
              </button>
              <button
                type="button"
                className="yudao-doc-mini-btn"
                style={{ gridColumn: 'span 2', padding: '3px 0', fontSize: 11 }}
                onClick={() => setDraftText((prev) => prev.slice(0, -1))}
              >
                退格
              </button>
            </div>
          )}

          <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 6 }}>
            <button type="button" className="yudao-doc-mini-btn" onClick={() => applyValue('')}>
              清空置回占位
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn is-primary"
              onClick={() => {
                const finalVal = control.calculatorEnabled ? evaluateCalculatorDraft() : draftText;
                applyValue(finalVal);
              }}
            >
              确认填入
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
