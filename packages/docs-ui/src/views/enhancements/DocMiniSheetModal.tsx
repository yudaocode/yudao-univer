import {
  type DocumentDataModel,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  evaluateDocMiniSheet,
  formatMiniSheetCellDisplay,
  type IDocMiniSheet,
  type IDocMiniSheetCell,
  InsertDocMiniSheetCommand,
  listDocMiniSheets,
  miniSheetCellKey,
  miniSheetColIndexToLetters,
  UpdateDocMiniSheetCommand,
} from '@yudaocode/univer-docs';
import React, { useMemo, useState } from 'react';
import { IDocsUIFeatureService } from '../../services/docs-ui-feature.service';

const CELL_BG_OPTIONS = [
  { label: '无底色', value: '' },
  { label: '表头蓝', value: '#F3F5FF' },
  { label: '提示琥珀', value: '#FEF3C7' },
  { label: '合规绿', value: '#DCFCE7' },
  { label: '浅灰', value: '#F1F5F9' },
];

export const DocMiniSheetModal: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const featureService = useDependency(IDocsUIFeatureService);

  const editingId = useObservable(
    featureService.editingMiniSheetId$,
    featureService.getEditingMiniSheetId()
  );
  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    instanceService.getCurrentUnitOfType<DocumentDataModel>(UniverInstanceType.UNIVER_DOC),
    false,
    [instanceService]
  );

  const [syncedKey, setSyncedKey] = useState<string | null>(null);
  const [title, setTitle] = useState('内嵌计算表');
  const [rows, setRows] = useState(4);
  const [cols, setCols] = useState(4);
  const [cells, setCells] = useState<Record<string, IDocMiniSheetCell>>({});
  const [selectedKey, setSelectedKey] = useState('A1');

  const activeSyncKey = editingId && unit ? `${unit.getUnitId()}:${editingId}` : null;
  if (activeSyncKey && syncedKey !== activeSyncKey && unit) {
    setSyncedKey(activeSyncKey);
    if (editingId === '__new__') {
      setTitle('预算与结算计算表');
      setRows(4);
      setCols(4);
      setCells({
        A1: { raw: '项目', bold: true, bg: '#F3F5FF' },
        B1: { raw: '数量', bold: true, bg: '#F3F5FF' },
        C1: { raw: '单价', bold: true, bg: '#F3F5FF' },
        D1: { raw: '小计', bold: true, bg: '#F3F5FF' },
        A2: { raw: '软件许可' },
        B2: { raw: '5' },
        C2: { raw: '1200' },
        D2: { raw: '=B2*C2' },
        A3: { raw: '实施服务' },
        B3: { raw: '2' },
        C3: { raw: '3000' },
        D3: { raw: '=B3*C3' },
        A4: { raw: '合计', bold: true },
        B4: { raw: '=SUM(B2:B3)', bold: true },
        C4: { raw: '' },
        D4: { raw: '=SUM(D2:D3)', bold: true },
      });
      setSelectedKey('D4');
    } else {
      const existing = listDocMiniSheets(unit.getSnapshot()).find((m) => m.id === editingId);
      if (existing) {
        setTitle(existing.title || '内嵌计算表');
        setRows(Math.max(1, existing.rows));
        setCols(Math.max(1, existing.cols));
        const cloned: Record<string, IDocMiniSheetCell> = {};
        for (const [k, v] of Object.entries(existing.cells ?? {})) {
          cloned[k.toUpperCase()] = { ...v };
        }
        setCells(cloned);
        setSelectedKey('A1');
      }
    }
  } else if (!activeSyncKey && syncedKey !== null) {
    setSyncedKey(null);
  }

  const evaluatedSheet: IDocMiniSheet = useMemo(
    () =>
      evaluateDocMiniSheet({
        id: editingId && editingId !== '__new__' ? editingId : 'preview',
        title,
        rows,
        cols,
        cells,
      }),
    [editingId, title, rows, cols, cells]
  );

  if (!editingId || !unit) return null;

  const activeCell = evaluatedSheet.cells[selectedKey] ?? { raw: '' };

  const patchCell = (key: string, patch: Partial<IDocMiniSheetCell>) => {
    setCells((prev) => ({
      ...prev,
      [key]: {
        ...(prev[key] ?? { raw: '' }),
        ...patch,
      },
    }));
  };

  const handleSave = () => {
    const unitId = unit.getUnitId();
    if (editingId === '__new__') {
      commandService.syncExecuteCommand(InsertDocMiniSheetCommand.id, {
        unitId,
        spec: {
          title,
          rows,
          cols,
          cells: evaluatedSheet.cells,
        },
      });
    } else {
      commandService.syncExecuteCommand(UpdateDocMiniSheetCommand.id, {
        unitId,
        id: editingId,
        patch: {
          title,
          rows,
          cols,
          cells: evaluatedSheet.cells,
        },
      });
    }
    featureService.closeMiniSheetEditor();
  };

  return (
    <div
      className="yudao-doc-modal-backdrop"
      data-testid="yudao-minisheet-modal"
      onClick={() => featureService.closeMiniSheetEditor()}
    >
      <div
        className="yudao-doc-modal-card"
        style={{ width: 'min(880px, 94vw)', height: 'min(620px, 88vh)' }}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="yudao-doc-modal-header">
          <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <span style={{ fontSize: 13.5, fontWeight: 600, color: '#1b1c1f' }}>
              内嵌实时计算电子表格编辑器
            </span>
            <input
              type="text"
              value={title}
              onChange={(e) => setTitle(e.target.value)}
              style={{
                fontSize: 12,
                padding: '3px 8px',
                border: '1px solid #e3e5ea',
                borderRadius: 6,
                width: 180,
              }}
              placeholder="表格标题"
            />
          </div>
          <div style={{ display: 'flex', gap: 6 }}>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => setRows((r) => Math.min(24, r + 1))}
            >
              + 行
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => setCols((c) => Math.min(12, c + 1))}
            >
              + 列
            </button>
            <button
              type="button"
              className="yudao-doc-mini-btn"
              onClick={() => featureService.closeMiniSheetEditor()}
            >
              取消
            </button>
            <button
              type="button"
              data-testid="yudao-minisheet-save"
              className="yudao-doc-mini-btn is-primary"
              onClick={handleSave}
            >
              应用到文档
            </button>
          </div>
        </div>

        {/* Formula & Cell Style Toolbar */}
        <div
          style={{
            display: 'flex',
            alignItems: 'center',
            gap: 8,
            padding: '8px 16px',
            borderBottom: '1px solid #e3e5ea',
            background: '#ffffff',
            flexWrap: 'wrap',
          }}
        >
          <span
            style={{
              minWidth: 40,
              textAlign: 'center',
              fontWeight: 700,
              fontSize: 12,
              padding: '3px 8px',
              borderRadius: 4,
              background: '#f3f5ff',
              color: '#2c53f1',
              border: '1px solid #d2dafa',
            }}
          >
            {selectedKey}
          </span>
          <span
            style={{
              fontFamily: 'ui-monospace, SFMono-Regular, Menlo, monospace',
              fontSize: 12,
              fontWeight: 700,
              color: '#4e5565',
            }}
          >
            fx
          </span>
          <input
            type="text"
            data-testid="yudao-minisheet-formula-input"
            value={activeCell.raw ?? ''}
            onChange={(e) => patchCell(selectedKey, { raw: e.target.value })}
            placeholder="输入数值、文本或公式，如 =SUM(B2:B3)、=AVERAGE(C2:C4)、=IF(D4>10000,&quot;达标&quot;,&quot;待审&quot;)"
            style={{
              flex: 1,
              minWidth: 220,
              fontSize: 12,
              fontFamily: 'ui-monospace, SFMono-Regular, Menlo, monospace',
              padding: '5px 8px',
              border: '1px solid #e3e5ea',
              borderRadius: 6,
            }}
          />
          <button
            type="button"
            className={`yudao-doc-mini-btn ${activeCell.bold ? 'is-soft-primary' : ''}`}
            onClick={() => patchCell(selectedKey, { bold: !activeCell.bold })}
          >
            B 加粗
          </button>
          <select
            value={activeCell.bg || ''}
            onChange={(e) => patchCell(selectedKey, { bg: e.target.value || undefined })}
            style={{
              fontSize: 11.5,
              padding: '4px 6px',
              border: '1px solid #e3e5ea',
              borderRadius: 6,
            }}
          >
            {CELL_BG_OPTIONS.map((opt) => (
              <option key={opt.label} value={opt.value}>
                {opt.label}
              </option>
            ))}
          </select>
          <select
            value={activeCell.numFmt || ''}
            onChange={(e) => patchCell(selectedKey, { numFmt: e.target.value || undefined })}
            style={{
              fontSize: 11.5,
              padding: '4px 6px',
              border: '1px solid #e3e5ea',
              borderRadius: 6,
            }}
          >
            <option value="">常规格式</option>
            <option value="currency">金额 (¥0.00)</option>
            <option value="percent">百分比 (0.0%)</option>
            <option value="0.00">两位小数 (0.00)</option>
          </select>
        </div>

        {/* Spreadsheet Grid */}
        <div style={{ flex: 1, overflow: 'auto', padding: 16, background: '#f9fafb' }}>
          <table
            style={{
              width: '100%',
              borderCollapse: 'collapse',
              background: '#ffffff',
              fontSize: 12,
            }}
          >
            <thead>
              <tr>
                <th
                  style={{
                    width: 36,
                    background: '#f1f5f9',
                    border: '1px solid #cbd5e1',
                    padding: '4px 0',
                    color: '#64748b',
                    fontSize: 11,
                  }}
                >
                  #
                </th>
                {Array.from({ length: cols }, (_, cIdx) => (
                  <th
                    key={cIdx}
                    style={{
                      background: '#f1f5f9',
                      border: '1px solid #cbd5e1',
                      padding: '5px 8px',
                      color: '#334155',
                      fontWeight: 600,
                      minWidth: 96,
                    }}
                  >
                    {miniSheetColIndexToLetters(cIdx)}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {Array.from({ length: rows }, (_, rIdx) => (
                <tr key={rIdx}>
                  <td
                    style={{
                      background: '#f1f5f9',
                      border: '1px solid #cbd5e1',
                      textAlign: 'center',
                      color: '#64748b',
                      fontSize: 11,
                      fontWeight: 600,
                    }}
                  >
                    {rIdx + 1}
                  </td>
                  {Array.from({ length: cols }, (_, cIdx) => {
                    const key = miniSheetCellKey(rIdx, cIdx);
                    const cellObj = evaluatedSheet.cells[key];
                    const isSelected = selectedKey === key;
                    const isFormula = Boolean(cellObj?.raw?.trim().startsWith('='));
                    const displayStr = formatMiniSheetCellDisplay(cellObj);
                    return (
                      <td
                        key={key}
                        onClick={() => setSelectedKey(key)}
                        style={{
                          border: isSelected ? '2px solid #2c53f1' : '1px solid #cbd5e1',
                          background: cellObj?.bg || (isSelected ? '#f8faff' : '#ffffff'),
                          padding: 0,
                          position: 'relative',
                        }}
                      >
                        <input
                          type="text"
                          value={isSelected ? (cellObj?.raw ?? '') : displayStr}
                          onFocus={() => setSelectedKey(key)}
                          onChange={(e) => patchCell(key, { raw: e.target.value })}
                          style={{
                            width: '100%',
                            boxSizing: 'border-box',
                            border: 'none',
                            outline: 'none',
                            background: 'transparent',
                            padding: '6px 8px',
                            fontSize: 12,
                            fontWeight: cellObj?.bold ? 700 : 400,
                            color: isFormula && !isSelected ? '#1d4ed8' : '#1b1c1f',
                          }}
                        />
                        {isFormula && !isSelected && (
                          <span
                            title={cellObj?.raw}
                            style={{
                              position: 'absolute',
                              top: 2,
                              right: 3,
                              fontSize: 9,
                              color: '#2c53f1',
                              fontFamily: 'ui-monospace, SFMono-Regular, Menlo, monospace',
                            }}
                          >
                            fx
                          </span>
                        )}
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
          <div style={{ marginTop: 8, fontSize: 11, color: '#64748b' }}>
            支持公式：<code>=SUM(A1:B4)</code> · <code>=AVERAGE(...)</code> · <code>=MIN(...)</code> ·{' '}
            <code>=MAX(...)</code> · <code>=COUNT(...)</code> · <code>=ROUND(expr, 2)</code> ·{' '}
            <code>=IF(cond, a, b)</code> 及跨单元格四则运算 <code>+ - * /</code>。导出 Word (.docx) 时保留完整公式元数据并渲染计算结果表格。
          </div>
        </div>
      </div>
    </div>
  );
};
