import { queryBaseTableView } from '@yudaocode/univer-bases';
import React, { useEffect } from 'react';
import { BaseCloseIcon } from '../icons/base-icons';
import { CalendarView } from './calendar/CalendarView';
import { DashboardView } from './dashboard/DashboardView';
import { RecordDetailDrawer } from './drawer/RecordDetailDrawer';
import { FormView } from './form/FormView';
import { GalleryView } from './gallery/GalleryView';
import { GanttTimelineView } from './gantt/GanttTimelineView';
import { GridView } from './grid/GridView';
import { useActiveBaseWorkspace } from './hooks/useActiveBaseUnit';
import { KanbanView } from './kanban/KanbanView';
import { ListView } from './list/ListView';
import { BasePivotView } from './pivot/BasePivotView';
import { BasesViewToolbar } from './toolbar/BasesViewToolbar';

export const BasesMainView: React.FC = () => {
  const { unit, snapshot, selectionState, selectionService, uiState, uiStateService } =
    useActiveBaseWorkspace();

  const activeTable = unit?.getActiveTable() ?? null;
  const activeView = unit?.getActiveView() ?? null;

  useEffect(() => {
    if (!uiStateService) return;
    if (activeView) {
      uiStateService.setMountedView({
        viewId: activeView.id,
        viewType: activeView.type,
      });
    } else {
      uiStateService.setMountedView(null);
    }
  }, [uiStateService, activeView?.id, activeView?.type]);

  if (!unit || !snapshot) {
    return (
      <div className="univer-bases-empty-workspace" data-testid="bases-empty-workspace">
        未挂载多维数据表单元 (UNIVER_BASE)
      </div>
    );
  }

  if (!activeTable || !activeView) {
    return null;
  }

  const workspaceMode = snapshot.workspaceMode ?? 'table';
  const query = queryBaseTableView(snapshot, activeTable.id, activeView.id, {
    searchQuery: selectionState.searchQuery || activeView.searchQuery,
  });

  const renderActiveContent = () => {
    if (workspaceMode === 'dashboard') {
      return <DashboardView />;
    }
    switch (activeView.type) {
      case 'list':
        return <ListView query={query} />;
      case 'kanban':
        return <KanbanView query={query} />;
      case 'calendar':
        return <CalendarView query={query} />;
      case 'gallery':
        return <GalleryView query={query} />;
      case 'gantt':
        return <GanttTimelineView query={query} mode="gantt" />;
      case 'timeline':
        return <GanttTimelineView query={query} mode="timeline" />;
      case 'form':
        return <FormView query={query} />;
      case 'pivot':
        return <BasePivotView query={query} />;
      case 'grid':
      default:
        return <GridView query={query} />;
    }
  };

  return (
    <div
      className="univer-bases-main"
      data-testid="bases-main-view"
      data-disable-edit={Boolean(uiState?.disableEdit)}
      data-right-sidebar-open={Boolean(uiState?.rightSidebarOpen)}
      data-refresh-revision={uiState?.refreshRevision ?? 0}
    >
      <BasesViewToolbar
        table={activeTable}
        activeView={activeView}
        workspaceMode={workspaceMode}
      />

      {selectionState.lastToastMessage && (
        <div className="univer-bases-toast" role="status">
          <span>{selectionState.lastToastMessage}</span>
          <button
            type="button"
            className="univer-bases-icon-btn"
            onClick={() => selectionService.notifyToast(null)}
          >
            <BaseCloseIcon />
          </button>
        </div>
      )}

      <div className="univer-bases-main__viewport">{renderActiveContent()}</div>

      <RecordDetailDrawer />
    </div>
  );
};
