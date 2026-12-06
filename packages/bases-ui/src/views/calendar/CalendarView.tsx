import {
  AddBaseRecordCommand,
  type IBaseEvaluatedRow,
  type IBaseViewQueryResult,
  type ICalendarViewConfig,
  toBaseIsoDate,
  UpdateBaseViewCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import { BaseChevronLeftIcon, BaseChevronRightIcon, BasePlusIcon } from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

const WEEKDAY_HEADERS = ['周一', '周二', '周三', '周四', '周五', '周六', '周日'];

export const CalendarView: React.FC<{
  query: IBaseViewQueryResult;
}> = ({ query }) => {
  const { unit, commandService, selectionService } = useActiveBaseWorkspace();
  const { table, view, allFields, rows } = query;

  const calCfg = (view.config ?? {}) as Partial<ICalendarViewConfig>;

  const dateFields = allFields.filter(
    (f) =>
      f.type === 'date' ||
      f.type === 'createdTime' ||
      f.type === 'createdAt' ||
      f.type === 'lastModifiedTime' ||
      f.type === 'updatedAt'
  );
  const startDateFieldId = calCfg.startDateFieldId ?? view.calendarDateFieldId;
  const endDateFieldId = calCfg.endDateFieldId ?? view.calendarEndDateFieldId;
  const dateField =
    (startDateFieldId ? table.fields[startDateFieldId] : undefined) ?? dateFields[0];
  const endDateField = endDateFieldId ? table.fields[endDateFieldId] : undefined;
  const resolvedColorFieldId =
    calCfg.colorFieldId ??
    (calCfg.displayColor?.type === 'selectField' ? calCfg.displayColor.fieldId : undefined) ??
    view.calendarColorFieldId;
  const colorField =
    (resolvedColorFieldId ? table.fields[resolvedColorFieldId] : undefined) ??
    allFields.find((f) => f.type === 'singleSelect');
  const primaryField =
    (calCfg.titleFieldId ? table.fields[calCfg.titleFieldId] : undefined) ??
    table.fields[table.primaryFieldId] ??
    allFields[0];

  // Default visible month to first dated record so sample data shows immediately
  const initialYm = (() => {
    if (dateField) {
      for (const r of rows) {
        const iso = toBaseIsoDate(r.values[dateField.id]);
        if (iso) {
          const [y, m] = iso.split('-').map(Number);
          return { year: y, month: m - 1 };
        }
      }
    }
    const now = new Date();
    return { year: now.getFullYear(), month: now.getMonth() };
  })();

  const [cursor, setCursor] = useState(initialYm);

  if (!unit) return null;
  const unitId = unit.getUnitId();

  // Group events by YYYY-MM-DD (supporting ISO strings, UTC epoch ms, Excel serials, and multi-day ranges)
  const eventsByDate = new Map<string, IBaseEvaluatedRow[]>();
  if (dateField) {
    for (const r of rows) {
      const startIso = toBaseIsoDate(r.values[dateField.id]);
      if (!startIso) continue;
      const endIso = endDateField ? toBaseIsoDate(r.values[endDateField.id]) : null;
      if (endIso && endIso > startIso) {
        const startMs = Date.parse(`${startIso}T00:00:00Z`);
        const endMs = Date.parse(`${endIso}T00:00:00Z`);
        const spanDays = Math.min(60, Math.max(0, Math.round((endMs - startMs) / 86400000)));
        for (let d = 0; d <= spanDays; d++) {
          const dayIso = new Date(startMs + d * 86400000).toISOString().slice(0, 10);
          const list = eventsByDate.get(dayIso) ?? [];
          list.push(r);
          eventsByDate.set(dayIso, list);
        }
      } else {
        const list = eventsByDate.get(startIso) ?? [];
        list.push(r);
        eventsByDate.set(startIso, list);
      }
    }
  }

  // Build 42-cell 6-week Monday-first grid
  const firstDayUtc = new Date(Date.UTC(cursor.year, cursor.month, 1));
  const jsDow = firstDayUtc.getUTCDay(); // 0=Sun..6=Sat
  const mondayOffset = jsDow === 0 ? 6 : jsDow - 1;
  const gridStartMs = firstDayUtc.getTime() - mondayOffset * 86400000;
  const todayIso = new Date().toISOString().slice(0, 10);

  const cells = Array.from({ length: 42 }, (_, idx) => {
    const d = new Date(gridStartMs + idx * 86400000);
    const iso = d.toISOString().slice(0, 10);
    return {
      iso,
      dayNumber: d.getUTCDate(),
      inCurrentMonth: d.getUTCMonth() === cursor.month,
      isToday: iso === todayIso,
      events: eventsByDate.get(iso) ?? [],
    };
  });

  const shiftMonth = (delta: number) => {
    setCursor((prev) => {
      const nextDate = new Date(Date.UTC(prev.year, prev.month + delta, 1));
      return { year: nextDate.getUTCFullYear(), month: nextDate.getUTCMonth() };
    });
  };

  return (
    <div className="univer-bases-calendar" data-testid="bases-calendar-view">
      <div className="univer-bases-subbar">
        <div className="univer-bases-inline-flex">
          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
            onClick={() => shiftMonth(-1)}
          >
            <BaseChevronLeftIcon />
          </button>
          <strong className="univer-bases-calendar__month-title">
            {cursor.year}年 {String(cursor.month + 1).padStart(2, '0')}月
          </strong>
          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--outline univer-bases-btn--sm"
            onClick={() => shiftMonth(1)}
          >
            <BaseChevronRightIcon />
          </button>
          <button
            type="button"
            className="univer-bases-btn univer-bases-btn--ghost univer-bases-btn--sm"
            onClick={() => {
              const now = new Date();
              setCursor({ year: now.getFullYear(), month: now.getMonth() });
            }}
          >
            今天
          </button>
        </div>

        <div className="univer-bases-inline-flex">
          <span className="univer-bases-subbar__label">绑定日期字段:</span>
          <select
            className="univer-bases-select univer-bases-select--xs"
            value={dateField?.id ?? ''}
            onChange={(e) => {
              commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
                unitId,
                tableId: table.id,
                viewId: view.id,
                patch: { calendarDateFieldId: e.target.value },
              });
            }}
          >
            {dateFields.map((f) => (
              <option key={f.id} value={f.id}>
                {f.name}
              </option>
            ))}
          </select>
        </div>
      </div>

      <div className="univer-bases-calendar__grid">
        {WEEKDAY_HEADERS.map((wd) => (
          <div key={wd} className="univer-bases-calendar__weekday">
            {wd}
          </div>
        ))}

        {cells.map((cell) => (
          <div
            key={cell.iso}
            className={`univer-bases-calendar__day ${cell.inCurrentMonth ? '' : 'is-outside'} ${cell.isToday ? 'is-today' : ''}`}
            data-testid={`bases-calendar-day-${cell.iso}`}
          >
            <div className="univer-bases-calendar__day-top">
              <span className="univer-bases-calendar__day-num">{cell.dayNumber}</span>
              {dateField && dateField.type === 'date' && (
                <button
                  type="button"
                  className="univer-bases-calendar__quick-add"
                  title={`在 ${cell.iso} 新建记录`}
                  onClick={() => {
                    commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
                      unitId,
                      tableId: table.id,
                      cells: {
                        [primaryField.id]: `${cell.iso} 待办事项`,
                        [dateField.id]: cell.iso,
                      },
                      onCreated: (rid: string) => selectionService.openRecordDrawer(rid),
                    });
                  }}
                >
                  <BasePlusIcon />
                </button>
              )}
            </div>

            <div className="univer-bases-calendar__events">
              {cell.events.map((ev) => {
                let color =
                  calCfg.displayColor?.type === 'custom' ? calCfg.displayColor.color : '#2563eb';
                if (colorField?.type === 'singleSelect') {
                  const opt = colorField.config?.options?.find(
                    (o) =>
                      o.name === ev.displayValues[colorField.id] ||
                      o.id === ev.values[colorField.id]
                  );
                  if (opt?.color) color = opt.color;
                }
                return (
                  <button
                    key={ev.recordId}
                    type="button"
                    className="univer-bases-calendar__event-pill"
                    style={{
                      backgroundColor: `${color}18`,
                      borderLeftColor: color,
                      color,
                    }}
                    onClick={() => selectionService.openRecordDrawer(ev.recordId)}
                  >
                    {ev.displayValues[primaryField.id] || ev.recordId}
                  </button>
                );
              })}
            </div>
          </div>
        ))}
      </div>
    </div>
  );
};
