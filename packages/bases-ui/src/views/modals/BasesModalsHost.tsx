import {
  exportBasePrintHtml,
  exportBaseTableToCsv,
  exportBaseToPdfBytes,
  exportBaseToXlsxBytes,
  formatBaseCellValue,
  importCsvToBaseTable,
  importXlsxBytesToBase,
  normalizeLinkIds,
  ReplaceBaseSnapshotCommand,
  resolveBaseCellValue,
  UpdateBaseRecordCommand,
} from '@yudaocode/univer-bases';
import React, { useState } from 'react';
import {
  BaseCheckIcon,
  BaseCloseIcon,
  BaseDownloadIcon,
  BasePdfIcon,
  BasePrintIcon,
  BaseSearchIcon,
  BaseUploadIcon,
} from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';
import { AutomationBuilderModal } from './AutomationBuilderModal';

function triggerBrowserDownload(
  content: Uint8Array | string,
  fileName: string,
  mimeType: string
): void {
  if (typeof window === 'undefined' || typeof document === 'undefined') return;
  const blob =
    typeof content === 'string'
      ? new Blob([content], { type: mimeType })
      : new Blob([content as unknown as BlobPart], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export const BasesModalsHost: React.FC = () => {
  const { unit, snapshot, commandService, selectionService, selectionState } =
    useActiveBaseWorkspace();
  const [csvPasteText, setCsvPasteText] = useState('');
  const [pickerSearch, setPickerSearch] = useState('');
  const [importError, setImportError] = useState<string | null>(null);

  if (!unit || !snapshot || !selectionState.activeModal) return null;
  const unitId = unit.getUnitId();
  const activeTable = unit.getActiveTable();

  const closeModal = () => {
    setImportError(null);
    selectionService.openModal(null);
  };

  // 1. Cross-table Link Record Picker Modal
  if (selectionState.activeModal === 'linkPicker' && selectionState.linkPickerSession) {
    const session = selectionState.linkPickerSession;
    const sourceTable = snapshot.tables[session.tableId];
    const sourceRecord = sourceTable?.records[session.recordId];
    const targetTable = snapshot.tables[session.linkedTableId];
    if (!sourceTable || !sourceRecord || !targetTable) return null;

    const currentIds = normalizeLinkIds(sourceRecord.cells[session.fieldId]);
    const primaryField =
      targetTable.fields[targetTable.primaryFieldId] ?? Object.values(targetTable.fields)[0];
    const keyword = pickerSearch.trim().toLowerCase();

    const candidateRecords = targetTable.recordOrder
      .map((rid) => targetTable.records[rid])
      .filter(Boolean)
      .map((rec) => {
        const title = primaryField
          ? formatBaseCellValue(
              snapshot,
              targetTable.id,
              primaryField,
              resolveBaseCellValue(snapshot, targetTable.id, rec, primaryField)
            )
          : rec.id;
        return { id: rec.id, title: title || rec.id };
      })
      .filter((item) => !keyword || item.title.toLowerCase().includes(keyword));

    const toggleTargetRecord = (targetRecId: string) => {
      const exists = currentIds.includes(targetRecId);
      let nextIds: string[];
      if (session.allowMultiple) {
        nextIds = exists
          ? currentIds.filter((id) => id !== targetRecId)
          : [...currentIds, targetRecId];
      } else {
        nextIds = exists ? [] : [targetRecId];
      }
      commandService.syncExecuteCommand(UpdateBaseRecordCommand.id, {
        unitId,
        tableId: session.tableId,
        recordId: session.recordId,
        cells: { [session.fieldId]: nextIds },
      });
      if (!session.allowMultiple) {
        closeModal();
      }
    };

    return (
      <div className="univer-bases-modal-backdrop" onClick={closeModal}>
        <div
          className="univer-bases-modal"
          data-testid="bases-link-picker-modal"
          onClick={(e) => e.stopPropagation()}
        >
          <div className="univer-bases-popover__header">
            <strong>选择关联记录 · {targetTable.name}</strong>
            <button type="button" className="univer-bases-icon-btn" onClick={closeModal}>
              <BaseCloseIcon />
            </button>
          </div>

          <div className="univer-bases-search-box" style={{ marginBottom: 10 }}>
            <BaseSearchIcon />
            <input
              type="text"
              placeholder={`搜索 ${targetTable.name}...`}
              value={pickerSearch}
              onChange={(e) => setPickerSearch(e.target.value)}
            />
          </div>

          <div className="univer-bases-picker-list">
            {candidateRecords.map((item) => {
              const selected = currentIds.includes(item.id);
              return (
                <div
                  key={item.id}
                  className={`univer-bases-picker-item ${selected ? 'is-selected' : ''}`}
                  onClick={() => toggleTargetRecord(item.id)}
                >
                  <span>{item.title}</span>
                  {selected && <BaseCheckIcon />}
                </div>
              );
            })}
          </div>
        </div>
      </div>
    );
  }

  // 2. Import XLSX / CSV Modal
  if (selectionState.activeModal === 'import') {
    const handleFileUpload = async (file: File) => {
      try {
        setImportError(null);
        const lower = file.name.toLowerCase();
        if (lower.endsWith('.xlsx')) {
          const buf = new Uint8Array(await file.arrayBuffer());
          const importedUnit = importXlsxBytesToBase(buf, {
            id: unitId,
            name: file.name.replace(/\.xlsx$/i, ''),
          });
          commandService.syncExecuteCommand(ReplaceBaseSnapshotCommand.id, {
            unitId,
            snapshot: importedUnit,
          });
          closeModal();
          return;
        }

        const text = await file.text();
        const delimiter = lower.endsWith('.tsv') ? '\t' : ',';
        const importedTbl = importCsvToBaseTable(text, {
          tableName: file.name.replace(/\.(csv|tsv)$/i, ''),
          delimiter,
        });
        const nextSnap = {
          ...snapshot,
          activeTableId: importedTbl.id,
          activeViewId: importedTbl.activeViewId,
          tableOrder: [...snapshot.tableOrder, importedTbl.id],
          tables: {
            ...snapshot.tables,
            [importedTbl.id]: importedTbl,
          },
        };
        commandService.syncExecuteCommand(ReplaceBaseSnapshotCommand.id, {
          unitId,
          snapshot: nextSnap,
        });
        closeModal();
      } catch (err) {
        setImportError(err instanceof Error ? err.message : '导入文件解析失败');
      }
    };

    return (
      <div className="univer-bases-modal-backdrop" onClick={closeModal}>
        <div
          className="univer-bases-modal"
          data-testid="bases-import-modal"
          onClick={(e) => e.stopPropagation()}
        >
          <div className="univer-bases-popover__header">
            <strong>导入多维数据表 (.xlsx / .csv / .tsv)</strong>
            <button type="button" className="univer-bases-icon-btn" onClick={closeModal}>
              <BaseCloseIcon />
            </button>
          </div>

          {importError && <div className="univer-bases-alert-error">{importError}</div>}

          <label className="univer-bases-upload-dropzone">
            <BaseUploadIcon />
            <span>点击选择本地 .xlsx 工作簿或 .csv/.tsv 表格文件</span>
            <input
              type="file"
              accept=".xlsx,.csv,.tsv"
              style={{ display: 'none' }}
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) void handleFileUpload(f);
              }}
            />
          </label>

          <div className="univer-bases-form-row" style={{ marginTop: 12 }}>
            <label>或直接粘贴 CSV 文本快速建表</label>
            <textarea
              className="univer-bases-textarea"
              rows={4}
              placeholder={'任务名称,状态,工时\n架构评审,已完成,16'}
              value={csvPasteText}
              onChange={(e) => setCsvPasteText(e.target.value)}
            />
          </div>

          <div className="univer-bases-popover__footer">
            <button
              type="button"
              className="univer-bases-btn univer-bases-btn--primary univer-bases-btn--sm"
              disabled={!csvPasteText.trim()}
              onClick={() => {
                const tbl = importCsvToBaseTable(csvPasteText, {
                  tableName: 'CSV粘贴导入表',
                });
                commandService.syncExecuteCommand(ReplaceBaseSnapshotCommand.id, {
                  unitId,
                  snapshot: {
                    ...snapshot,
                    activeTableId: tbl.id,
                    activeViewId: tbl.activeViewId,
                    tableOrder: [...snapshot.tableOrder, tbl.id],
                    tables: { ...snapshot.tables, [tbl.id]: tbl },
                  },
                });
                setCsvPasteText('');
                closeModal();
              }}
            >
              解析 CSV 并追加数据表
            </button>
          </div>
        </div>
      </div>
    );
  }

  // 3. Export XLSX / CSV Modal
  if (selectionState.activeModal === 'export') {
    return (
      <div className="univer-bases-modal-backdrop" onClick={closeModal}>
        <div
          className="univer-bases-modal"
          data-testid="bases-export-modal"
          onClick={(e) => e.stopPropagation()}
        >
          <div className="univer-bases-popover__header">
            <strong>导出多维数据表</strong>
            <button type="button" className="univer-bases-icon-btn" onClick={closeModal}>
              <BaseCloseIcon />
            </button>
          </div>

          <div className="univer-bases-export-options">
            <button
              type="button"
              className="univer-bases-export-card"
              onClick={() => {
                const bytes = exportBaseToXlsxBytes(snapshot);
                triggerBrowserDownload(
                  bytes,
                  `${snapshot.name || 'univer-base'}.xlsx`,
                  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                );
                closeModal();
              }}
            >
              <BaseDownloadIcon />
              <div>
                <strong>导出全库为多工作表 Excel (.xlsx)</strong>
                <p>将全部 {snapshot.tableOrder.length} 张关联数据表导出为带表头样式的标准 OpenXML 工作簿</p>
              </div>
            </button>

            {activeTable && (
              <button
                type="button"
                className="univer-bases-export-card"
                onClick={() => {
                  const csv = exportBaseTableToCsv(snapshot, activeTable.id, {
                    includeBom: true,
                  });
                  triggerBrowserDownload(
                    csv,
                    `${activeTable.name}.csv`,
                    'text/csv;charset=utf-8'
                  );
                  closeModal();
                }}
              >
                <BaseDownloadIcon />
                <div>
                  <strong>导出当前表「{activeTable.name}」为 CSV (.csv)</strong>
                  <p>遵循 RFC-4180 标准，包含 UTF-8 BOM 以兼容桌面表格软件</p>
                </div>
              </button>
            )}

            <button
              type="button"
              className="univer-bases-export-card"
              data-testid="bases-export-modal-pdf"
              onClick={() => {
                const pdfBytes = exportBaseToPdfBytes(snapshot);
                triggerBrowserDownload(
                  pdfBytes,
                  `${snapshot.name || 'univer-base'}.pdf`,
                  'application/pdf'
                );
                closeModal();
              }}
            >
              <BasePdfIcon />
              <div>
                <strong>导出当前视图为多页矢量 PDF (.pdf)</strong>
                <p>纯前端生成 PDF 1.4 矢量表格、重复表头、页码与中文内嵌编码</p>
              </div>
            </button>

            <button
              type="button"
              className="univer-bases-export-card"
              data-testid="bases-export-modal-html"
              onClick={() => {
                const html = exportBasePrintHtml(snapshot);
                triggerBrowserDownload(
                  html,
                  `${snapshot.name || 'univer-base'}.html`,
                  'text/html;charset=utf-8'
                );
                closeModal();
              }}
            >
              <BasePrintIcon />
              <div>
                <strong>导出 A4 分页打印 HTML (.html)</strong>
                <p>支持表格、交叉透视图表、甘特排期与 12 列仪表盘高清矢量打印</p>
              </div>
            </button>
          </div>
        </div>
      </div>
    );
  }

  // 4. Visual Multi-Step Automation Builder Modal
  if (selectionState.activeModal === 'automationBuilder') {
    return <AutomationBuilderModal />;
  }

  return null;
};
