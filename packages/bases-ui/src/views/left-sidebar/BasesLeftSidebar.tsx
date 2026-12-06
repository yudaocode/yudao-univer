import {
  AddBaseTableCommand,
  DeleteBaseTableCommand,
  SetActiveBaseTableCommand,
  SetBaseWorkspaceModeCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import {
  BaseDashboardIcon,
  BasePlusIcon,
  BaseTableIcon,
  BaseTrashIcon,
} from '../../icons/base-icons';
import { LoadBasePresetOperation } from '../../operations/base-ui.operation';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

export const BasesLeftSidebar: React.FC = () => {
  const { unit, snapshot, commandService, selectionService, uiState } = useActiveBaseWorkspace();
  const [creatingTable, setCreatingTable] = useState(false);
  const [newTableName, setNewTableName] = useState('');

  if (!unit || !snapshot) return null;
  if (uiState && !uiState.leftSidebarOpen) return null;
  const unitId = unit.getUnitId();
  const workspaceMode = snapshot.workspaceMode ?? 'table';

  return (
    <aside className="univer-bases-left-sidebar" data-testid="bases-left-sidebar">
      <div className="univer-bases-sidebar-section">
        <div className="univer-bases-sidebar-section__header">
          <span>数据表目录</span>
          <button
            type="button"
            className="univer-bases-icon-btn"
            title="新建数据表"
            data-testid="bases-sidebar-add-table"
            onClick={() => setCreatingTable((v) => !v)}
          >
            <BasePlusIcon />
          </button>
        </div>

        {creatingTable && (
          <div className="univer-bases-sidebar-create-box">
            <input
              type="text"
              className="univer-bases-input"
              placeholder="输入新数据表名称..."
              value={newTableName}
              onChange={(e) => setNewTableName(e.target.value)}
            />
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
              onClick={() => {
                commandService.syncExecuteCommand(AddBaseTableCommand.id, {
                  unitId,
                  name: newTableName.trim() || undefined,
                  makeActive: true,
                });
                setNewTableName('');
                setCreatingTable(false);
              }}
            >
              创建
            </button>
          </div>
        )}

        <div className="univer-bases-sidebar-list">
          {snapshot.tableOrder.map((tid) => {
            const tbl = snapshot.tables[tid];
            if (!tbl) return null;
            const isActive = workspaceMode === 'table' && snapshot.activeTableId === tid;
            return (
              <div
                key={tid}
                className={`univer-bases-sidebar-item ${isActive ? 'is-active' : ''}`}
                data-testid={`bases-sidebar-table-${tid}`}
                onClick={() => {
                  selectionService.clearSelection();
                  selectionService.openRecordDrawer(null);
                  commandService.syncExecuteCommand(SetActiveBaseTableCommand.id, {
                    unitId,
                    tableId: tid,
                  });
                }}
              >
                <div className="univer-bases-inline-flex" style={{ overflow: 'hidden' }}>
                  <BaseTableIcon />
                  <span className="univer-bases-sidebar-item__name">{tbl.name}</span>
                </div>
                <div className="univer-bases-inline-flex">
                  <span className="univer-bases-badge-count">{tbl.recordOrder.length}</span>
                  {snapshot.tableOrder.length > 1 && (
                    <button
                      type="button"
                      className="univer-bases-sidebar-del"
                      title="删除该数据表"
                      onClick={(e) => {
                        e.stopPropagation();
                        commandService.syncExecuteCommand(DeleteBaseTableCommand.id, {
                          unitId,
                          tableId: tid,
                        });
                      }}
                    >
                      <BaseTrashIcon />
                    </button>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      </div>

      <div className="univer-bases-sidebar-section">
        <div className="univer-bases-sidebar-section__header">
          <span>数据全景仪表盘</span>
        </div>
        <div className="univer-bases-sidebar-list">
          {(snapshot.dashboards ?? []).map((dash) => {
            const isActive =
              workspaceMode === 'dashboard' &&
              (snapshot.activeDashboardId ?? snapshot.dashboards?.[0]?.id) === dash.id;
            return (
              <div
                key={dash.id}
                className={`univer-bases-sidebar-item ${isActive ? 'is-active' : ''}`}
                data-testid={`bases-sidebar-dashboard-${dash.id}`}
                onClick={() => {
                  commandService.syncExecuteCommand(SetBaseWorkspaceModeCommand.id, {
                    unitId,
                    mode: 'dashboard',
                    dashboardId: dash.id,
                  });
                }}
              >
                <div className="univer-bases-inline-flex">
                  <BaseDashboardIcon />
                  <span className="univer-bases-sidebar-item__name">{dash.name}</span>
                </div>
                <span className="univer-bases-badge-count">{dash.widgets.length}</span>
              </div>
            );
          })}
        </div>
      </div>

      <div className="univer-bases-sidebar-section">
        <div className="univer-bases-sidebar-section__header">
          <span>企业内置示例库</span>
        </div>
        <div className="univer-bases-sidebar-presets">
          <button
            type="button"
            className="univer-bases-preset-btn"
            onClick={() =>
              commandService.syncExecuteCommand(LoadBasePresetOperation.id, {
                preset: 'project',
              })
            }
          >
            研发项目与冲刺协同库
          </button>
          <button
            type="button"
            className="univer-bases-preset-btn"
            onClick={() =>
              commandService.syncExecuteCommand(LoadBasePresetOperation.id, {
                preset: 'crm',
              })
            }
          >
            政企客户与商机回款库
          </button>
        </div>
      </div>
    </aside>
  );
};
