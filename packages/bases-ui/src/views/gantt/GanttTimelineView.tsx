import {
  type BaseGanttZoom,
  computeBaseGanttTasks,
  getLinkTargetTableId,
  type IBaseGanttViewConfig,
  type IBaseViewQueryResult,
  isRelationalLinkField,
  UpdateBaseViewCommand,
} from '@yudaocode/univer-bases';
import React from 'react';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

const ROW_HEIGHT = 40;

export const GanttTimelineView: React.FC<{
  query: IBaseViewQueryResult;
  mode: 'gantt' | 'timeline';
}> = ({ query, mode }) => {
  const { unit, snapshot, commandService, selectionService } = useActiveBaseWorkspace();
  if (!unit || !snapshot) return null;

  const unitId = unit.getUnitId();
  const { table, view, allFields } = query;
  const ganttCfg = (view.config ?? {}) as Partial<IBaseGanttViewConfig>;
  const zoom: BaseGanttZoom =
    ganttCfg.scale ?? view.ganttZoom ?? (mode === 'timeline' ? 'week' : 'day');
  const pxPerDay = zoom === 'day' ? 36 : zoom === 'week' ? 20 : zoom === 'month' ? 9 : 5;

  const ganttLayout = computeBaseGanttTasks(snapshot, table.id, view.id);
  const { tasks, dependencies, rangeStartMs, totalDays } = ganttLayout;

  const dateFields = allFields.filter((f) => f.type === 'date');
  const linkFields = allFields.filter(
    (f) => isRelationalLinkField(f) && getLinkTargetTableId(f) === table.id
  );

  const canvasWidth = Math.max(680, totalDays * pxPerDay);
  const canvasHeight = Math.max(200, tasks.length * ROW_HEIGHT + 16);

  // Build timeline tick headers
  const dayTicks = Array.from({ length: totalDays }, (_, idx) => {
    const d = new Date(rangeStartMs + idx * 86400000);
    const iso = d.toISOString().slice(0, 10);
    return {
      idx,
      iso,
      monthDay: iso.slice(5),
      dayOfMonth: d.getUTCDate(),
      isWeekend: d.getUTCDay() === 0 || d.getUTCDay() === 6,
      isMonday: d.getUTCDay() === 1,
    };
  });

  // Compute crisp orthogonal SVG dependency paths (pred end -> succ start)
  const buildOrthogonalPath = (
    fromEndDays: number,
    fromRow: number,
    toStartDays: number,
    toRow: number
  ): string => {
    const x1 = Math.round(fromEndDays * pxPerDay);
    const y1 = Math.round(fromRow * ROW_HEIGHT + ROW_HEIGHT / 2);
    const x2 = Math.round(toStartDays * pxPerDay);
    const y2 = Math.round(toRow * ROW_HEIGHT + ROW_HEIGHT / 2);

    if (x2 >= x1 + 12) {
      const midX = Math.round((x1 + x2) / 2);
      return `M ${x1} ${y1} L ${midX} ${y1} L ${midX} ${y2} L ${x2} ${y2}`;
    }
    const detourRight = x1 + 10;
    const detourY = y2 > y1 ? y1 + ROW_HEIGHT / 2 : y1 - ROW_HEIGHT / 2;
    const detourLeft = Math.max(4, x2 - 10);
    return `M ${x1} ${y1} L ${detourRight} ${y1} L ${detourRight} ${detourY} L ${detourLeft} ${detourY} L ${detourLeft} ${y2} L ${x2} ${y2}`;
  };

  const patchGanttView = (patch: Record<string, unknown>) => {
    commandService.syncExecuteCommand(UpdateBaseViewCommand.id, {
      unitId,
      tableId: table.id,
      viewId: view.id,
      patch,
    });
  };

  return (
    <div
      className={`univer-bases-gantt is-${mode}`}
      data-testid={mode === 'timeline' ? 'bases-timeline-view' : 'bases-gantt-view'}
    >
      <div className="univer-bases-subbar">
        <div className="univer-bases-inline-flex">
          <span className="univer-bases-subbar__label">开始日期:</span>
          <select
            className="univer-bases-select univer-bases-select--xs"
            value={view.ganttStartDateFieldId ?? dateFields[0]?.id ?? ''}
            onChange={(e) => patchGanttView({ ganttStartDateFieldId: e.target.value })}
          >
            {dateFields.map((f) => (
              <option key={f.id} value={f.id}>
                {f.name}
              </option>
            ))}
          </select>

          <span className="univer-bases-subbar__label">截止日期:</span>
          <select
            className="univer-bases-select univer-bases-select--xs"
            value={view.ganttEndDateFieldId ?? dateFields[1]?.id ?? dateFields[0]?.id ?? ''}
            onChange={(e) => patchGanttView({ ganttEndDateFieldId: e.target.value })}
          >
            {dateFields.map((f) => (
              <option key={f.id} value={f.id}>
                {f.name}
              </option>
            ))}
          </select>

          {linkFields.length > 0 && (
            <>
              <span className="univer-bases-subbar__label">前置依赖:</span>
              <select
                className="univer-bases-select univer-bases-select--xs"
                value={view.ganttDependencyFieldId ?? linkFields[0]?.id ?? ''}
                onChange={(e) => patchGanttView({ ganttDependencyFieldId: e.target.value })}
              >
                {linkFields.map((f) => (
                  <option key={f.id} value={f.id}>
                    {f.name}
                  </option>
                ))}
              </select>
            </>
          )}
        </div>

        <div className="univer-bases-segmented" role="group" aria-label="时间刻度缩放">
          {(['day', 'week', 'month'] as BaseGanttZoom[]).map((z) => (
            <button
              key={z}
              type="button"
              className={`univer-bases-segmented__item ${zoom === z ? 'is-active' : ''}`}
              onClick={() => patchGanttView({ ganttZoom: z })}
            >
              {z === 'day' ? '日' : z === 'week' ? '周' : '月'}
            </button>
          ))}
        </div>
      </div>

      <div className="univer-bases-gantt__split">
        {/* Left Task List */}
        <div className="univer-bases-gantt__left">
          <div className="univer-bases-gantt__left-header">
            <span style={{ width: 32 }}>#</span>
            <span style={{ flex: 1 }}>任务与里程碑</span>
            <span style={{ width: 82 }}>开始</span>
            <span style={{ width: 82 }}>截止</span>
            <span style={{ width: 48, textAlign: 'right' }}>进度</span>
          </div>
          {tasks.map((task, idx) => (
            <div
              key={task.recordId}
              className="univer-bases-gantt__left-row"
              style={{ height: ROW_HEIGHT }}
              onClick={() => selectionService.openRecordDrawer(task.recordId)}
            >
              <span className="univer-bases-muted-key" style={{ width: 32 }}>
                {idx + 1}
              </span>
              <span className="univer-bases-gantt__task-name" title={task.title}>
                {task.title}
              </span>
              <span className="univer-bases-gantt__date-col">{task.startDate.slice(5)}</span>
              <span className="univer-bases-gantt__date-col">{task.endDate.slice(5)}</span>
              <span className="univer-bases-gantt__prog-col">{Math.round(task.progress)}%</span>
            </div>
          ))}
        </div>

        {/* Right Scrollable Timeline + SVG Orthogonal Dependency Arrows */}
        <div className="univer-bases-gantt__right">
          <div
            className="univer-bases-gantt__timeline-header"
            style={{ width: canvasWidth }}
          >
            {dayTicks.map((t) => {
              const showLabel =
                zoom === 'day' ||
                (zoom === 'week' && t.isMonday) ||
                (zoom === 'month' && t.dayOfMonth === 1);
              return (
                <div
                  key={t.iso}
                  className={`univer-bases-gantt__tick ${t.isWeekend ? 'is-weekend' : ''}`}
                  style={{ width: pxPerDay }}
                >
                  {showLabel ? t.monthDay : ''}
                </div>
              );
            })}
          </div>

          <div
            className="univer-bases-gantt__canvas"
            style={{ width: canvasWidth, height: canvasHeight }}
          >
            {/* Background Grid Columns */}
            <div className="univer-bases-gantt__bg-cols">
              {dayTicks.map((t) => (
                <div
                  key={t.iso}
                  className={`univer-bases-gantt__bg-col ${t.isWeekend ? 'is-weekend' : ''}`}
                  style={{ width: pxPerDay }}
                />
              ))}
            </div>

            {/* SVG Orthogonal Dependency Lines */}
            <svg
              width={canvasWidth}
              height={canvasHeight}
              className="univer-bases-gantt__deps-svg"
              data-testid="bases-gantt-deps-svg"
            >
              <defs>
                <marker
                  id="bases-gantt-arrowhead"
                  markerWidth="7"
                  markerHeight="7"
                  refX="6"
                  refY="3.5"
                  orient="auto"
                >
                  <path d="M 0 0.8 L 6 3.5 L 0 6.2 z" fill="#64748b" />
                </marker>
              </defs>

              {dependencies.map((dep) => (
                <path
                  key={dep.id}
                  data-testid="bases-gantt-dep-path"
                  d={buildOrthogonalPath(
                    dep.fromEndOffsetDays,
                    dep.fromRowIndex,
                    dep.toStartOffsetDays,
                    dep.toRowIndex
                  )}
                  fill="none"
                  stroke="#64748b"
                  strokeWidth="1.5"
                  markerEnd="url(#bases-gantt-arrowhead)"
                />
              ))}
            </svg>

            {/* Task Bars & Milestone Diamonds */}
            {tasks.map((task) => {
              const leftPx = task.startOffsetDays * pxPerDay;
              const topPx = task.rowIndex * ROW_HEIGHT + 9;
              const barWidth = Math.max(pxPerDay, task.durationDays * pxPerDay);

              if (task.isMilestone) {
                const cx = leftPx + pxPerDay / 2;
                const cy = task.rowIndex * ROW_HEIGHT + ROW_HEIGHT / 2;
                return (
                  <div
                    key={task.recordId}
                    className="univer-bases-gantt__milestone"
                    style={{ left: cx - 9, top: cy - 9 }}
                    title={`里程碑：${task.title} (${task.startDate})`}
                    data-testid={`bases-gantt-milestone-${task.recordId}`}
                    onClick={() => selectionService.openRecordDrawer(task.recordId)}
                  >
                    <svg viewBox="0 0 18 18" width="18" height="18">
                      <polygon
                        points="9,1 17,9 9,17 1,9"
                        fill={task.color}
                        stroke="#ffffff"
                        strokeWidth="1.5"
                      />
                    </svg>
                    <span className="univer-bases-gantt__bar-label">{task.title}</span>
                  </div>
                );
              }

              const hasPlan =
                task.planStartOffsetDays !== undefined && task.planDurationDays !== undefined;

              return (
                <React.Fragment key={task.recordId}>
                  {hasPlan && (
                    <div
                      className="univer-bases-gantt__plan-bar"
                      data-testid={`bases-gantt-plan-bar-${task.recordId}`}
                      title={`计划：${task.planStartDate} ~ ${task.planEndDate} (偏差 ${task.endVarianceDays ?? 0}d)`}
                      style={{
                        position: 'absolute',
                        left: task.planStartOffsetDays! * pxPerDay,
                        top: topPx + 20,
                        width: Math.max(pxPerDay, task.planDurationDays! * pxPerDay),
                        height: 5,
                        borderRadius: 3,
                        backgroundColor: task.planColor ?? '#94a3b8',
                        opacity: 0.75,
                      }}
                    />
                  )}
                  <div
                    className="univer-bases-gantt__bar"
                    style={{
                      left: leftPx,
                      top: hasPlan ? topPx - 2 : topPx,
                      width: barWidth,
                      backgroundColor: `${task.color}30`,
                      borderColor: task.color,
                    }}
                    data-testid={`bases-gantt-bar-${task.recordId}`}
                    onClick={() => selectionService.openRecordDrawer(task.recordId)}
                  >
                    <div
                      className="univer-bases-gantt__bar-progress"
                      style={{
                        width: `${task.progress}%`,
                        backgroundColor: task.color,
                      }}
                    />
                    <span className="univer-bases-gantt__bar-text">
                      {task.title} ({Math.round(task.progress)}%)
                    </span>
                  </div>
                </React.Fragment>
              );
            })}
          </div>
        </div>
      </div>
    </div>
  );
};
