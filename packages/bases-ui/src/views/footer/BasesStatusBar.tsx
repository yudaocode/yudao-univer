import { queryBaseTableView } from '@yudaocode/univer-bases';
import React from 'react';
import { BaseTableIcon, BaseViewTypeIcon } from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

export const BasesStatusBar: React.FC = () => {
  const { unit, snapshot, selectionState } = useActiveBaseWorkspace();
  if (!unit || !snapshot) return null;

  const activeTable = unit.getActiveTable();
  const activeView = unit.getActiveView();
  if (!activeTable || !activeView) return null;

  const workspaceMode = snapshot.workspaceMode ?? 'table';
  const query = queryBaseTableView(snapshot, activeTable.id, activeView.id, {
    searchQuery: selectionState.searchQuery || activeView.searchQuery,
  });

  return (
    <footer className="univer-bases-statusbar" data-testid="bases-status-bar">
      <div className="univer-bases-statusbar__left">
        <span className="univer-bases-statusbar__chip">
          <BaseTableIcon />
          <strong>{activeTable.name}</strong>
        </span>
        <span className="univer-bases-statusbar__chip">
          <BaseViewTypeIcon
            type={workspaceMode === 'dashboard' ? 'dashboard' : activeView.type}
          />
          <span>
            {workspaceMode === 'dashboard' ? '数据仪表盘' : activeView.name}
          </span>
        </span>
        <span className="univer-bases-statusbar__meta">
          显示 {query.filteredRecordCount} / 共 {query.totalRecordCount} 条记录
        </span>
        <span className="univer-bases-statusbar__meta">
          {query.visibleFields.length} 个可见字段
        </span>
        {selectionState.selectedRecordIds.length > 0 && (
          <span className="univer-bases-statusbar__selected">
            已选中 {selectionState.selectedRecordIds.length} 条
          </span>
        )}
      </div>

      <div className="univer-bases-statusbar__right">
        <span className="univer-bases-statusbar__meta">
          共 {snapshot.tableOrder.length} 张关联数据表 · 版本 r{snapshot.rev}
        </span>
      </div>
    </footer>
  );
};
