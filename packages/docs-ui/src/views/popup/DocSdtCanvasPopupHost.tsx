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
  type IDocResolvedSdtControl,
  IDocSdtService,
  parseSdtRangeToResolved,
  UpdateDocSdtValueCommand,
} from '@yudao/univer-docs';
import React, { useEffect, useRef, useState } from 'react';
import { IDocsUIFeatureService } from '../../services/docs-ui-feature.service';

interface IPopoverState {
  control: IDocResolvedSdtControl;
  x: number;
  y: number;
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
  const lastPointerPosRef = useRef<{ x: number; y: number }>({ x: 380, y: 180 });
  const popoverRef = useRef<HTMLDivElement | null>(null);

  // Track pointer coordinates scoped to this instance's render canvas container (multi-instance safe)
  useEffect(() => {
    if (!unit) return;
    const unitId = unit.getUnitId();
    const renderUnit = renderManagerService.getRenderUnitById(unitId);
    const canvasEl = renderUnit?.engine?.getCanvasElement?.()?.parentElement ?? null;
    const targetNode: EventTarget | null = canvasEl ?? (typeof document !== 'undefined' ? document : null);
    if (!targetNode) return;

    const onPointerDown = (ev: Event) => {
      const e = ev as PointerEvent;
      if (popoverRef.current && e.target && popoverRef.current.contains(e.target as Node)) {
        return;
      }
      lastPointerPosRef.current = { x: e.clientX, y: e.clientY };
      setPopover(null);
    };
    targetNode.addEventListener('pointerdown', onPointerDown, true);
    return () => targetNode.removeEventListener('pointerdown', onPointerDown, true);
  }, [unit, renderManagerService]);

  // Sync cursor selection to activeControlId in Inspector
  useEffect(() => {
    if (!unit) return;
    const sub = selectionManagerService.textSelection$.subscribe(() => {
      const activeRange = selectionManagerService.getActiveTextRange();
      const body = unit.getSnapshot().body;
      if (!activeRange || !body?.customRanges) return;
      const offset = activeRange.startOffset ?? 0;
      const hit = body.customRanges.find(
        (r) => r.rangeType === CustomRangeType.SDT && offset >= r.startIndex && offset <= r.endIndex + 1
      );
      sdtService.setActiveControlId(hit ? hit.rangeId : null);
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
          if (!resolved) return;

          const isContentLocked =
            resolved.lock === 'contentLocked' || resolved.lock === 'sdtContentLocked';

          // Checkbox: instant 1-click toggle right on the page!
          if (resolved.kind === 'checkbox') {
            if (!isContentLocked) {
              commandService.syncExecuteCommand(UpdateDocSdtValueCommand.id, {
                unitId,
                controlId: resolved.id,
                value: !resolved.checked,
              });
            }
            return;
          }

          const { x, y } = lastPointerPosRef.current;
          const clampedX = Math.min(Math.max(24, x - 40), window.innerWidth - 320);
          const clampedY = Math.min(Math.max(64, y + 16), window.innerHeight - 240);
          setDraftText(typeof resolved.value === 'string' ? resolved.value : '');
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
  const isReadOnly = control.lock === 'contentLocked' || control.lock === 'sdtContentLocked';

  const applyValue = (val: string | boolean) => {
    commandService.syncExecuteCommand(UpdateDocSdtValueCommand.id, {
      unitId: unit.getUnitId(),
      controlId: control.id,
      value: val,
    });
    setPopover(null);
  };

  return (
    <div
      ref={popoverRef}
      className="yudao-doc-sdt-popover"
      style={{ left: popover.x, top: popover.y }}
      onClick={(e) => e.stopPropagation()}
    >
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8 }}>
        <div style={{ fontWeight: 700, fontSize: 12.5 }}>
          {control.alias}
          {control.required && <span style={{ color: '#ef4444', marginLeft: 3 }}>*</span>}
        </div>
        <span
          style={{
            fontSize: 10.5,
            padding: '1px 6px',
            borderRadius: 999,
            background: isReadOnly ? '#fef3c7' : '#eff6ff',
            color: isReadOnly ? '#92400e' : '#1d4ed8',
          }}
        >
          {isReadOnly
            ? '🔒 内容只读'
            : control.lock === 'sdtLocked'
              ? '🛡 防删保护'
              : '可编辑'}
        </span>
      </div>

      {isReadOnly ? (
        <div style={{ fontSize: 11.5, color: '#92400e', lineHeight: 1.5 }}>
          该控件已被设置为只读保护，可在右侧检查器解锁后修改。
        </div>
      ) : control.kind === 'dropDownList' || control.kind === 'comboBox' || control.kind === 'radio' ? (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
          {(control.listItems ?? []).map((item) => {
            const label = item.displayText || item.value;
            const selected = control.value === item.value || control.displayText === label;
            return (
              <button
                key={item.value}
                type="button"
                className={`yudao-doc-mini-btn ${selected ? 'is-primary' : ''}`}
                style={{ textAlign: 'left', padding: '6px 10px' }}
                onClick={() => applyValue(item.value)}
              >
                {control.kind === 'radio' ? (selected ? '◉ ' : '○ ') : selected ? '✓ ' : ''}
                {label}
              </button>
            );
          })}
        </div>
      ) : control.kind === 'multiSelect' ? (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
          {(control.listItems ?? []).map((item) => {
            const label = item.displayText || item.value;
            const selectedSet = new Set(
              String(draftText || control.value || '')
                .split(/[,，;；]/)
                .map((s) => s.trim())
                .filter(Boolean)
            );
            const checked = selectedSet.has(item.value) || selectedSet.has(label);
            return (
              <label
                key={item.value}
                style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 12, cursor: 'pointer' }}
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
                <span>{label}</span>
              </label>
            );
          })}
          <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 6, marginTop: 4 }}>
            <button type="button" className="yudao-doc-mini-btn" onClick={() => applyValue('')}>
              清空
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn is-primary"
              onClick={() => applyValue(draftText)}
            >
              确认多选
            </button>
          </div>
        </div>
      ) : control.kind === 'date' ? (
        <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
          <input
            type="date"
            value={draftText.slice(0, 10)}
            onChange={(e) => {
              setDraftText(e.target.value);
              if (e.target.value) applyValue(e.target.value);
            }}
            style={{
              flex: 1,
              border: '1px solid #cbd5e1',
              borderRadius: 6,
              padding: '5px 8px',
              fontSize: 12,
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
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
          <input
            type={control.kind === 'number' ? 'number' : 'text'}
            autoFocus
            min={control.min}
            max={control.max}
            placeholder={control.placeholder || `请输入${control.alias}`}
            value={draftText}
            onChange={(e) => setDraftText(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') applyValue(draftText);
              if (e.key === 'Escape') setPopover(null);
            }}
            style={{
              border: '1px solid #cbd5e1',
              borderRadius: 6,
              padding: '6px 8px',
              fontSize: 12,
            }}
          />
          <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 6 }}>
            <button type="button" className="yudao-doc-mini-btn" onClick={() => applyValue('')}>
              清空置回占位
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn is-primary"
              onClick={() => applyValue(draftText)}
            >
              确认填入
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
