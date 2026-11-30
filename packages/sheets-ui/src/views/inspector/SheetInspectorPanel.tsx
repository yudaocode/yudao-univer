import {
  generateRandomId,
  ICommandService,
  IUniverInstanceService,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import {
  SetRangeValuesCommand,
  SetRangeValuesMutation,
  SheetsSelectionsService,
} from '@univerjs/sheets';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  ApplyImportedSheetDataCommand,
  BindSheetCellDatasetCommand,
  cellCoordsToA1,
  colIndexToLetter,
  DeleteSheetFillRowCommand,
  extractSheetFillChangeset,
  extractSheetFillValues,
  GenerateSheetPivotCommand,
  generateSheetFormulaByPrompt,
  generateSheetReportByPrompt,
  getCellYudaoMeta,
  importExcelIntoFillWorkbook,
  InsertSheetFillRowCommand,
  type ISheetCellYudaoMeta,
  ISheetIoService,
  ISheetTemplateService,
  RestoreSheetVersionCommand,
  SaveSheetVersionCommand,
  scanWorkbookBoundCells,
  SetSheetCellMetaCommand,
  type SheetBarcodeFormat,
  type SheetFillWidgetType,
  type SheetFloatingChartType,
  type SheetPivotAggFunc,
  type SheetPrintPaperPreset,
  type SheetRichRenderType,
  ToggleSheetGroupCollapseCommand,
  ToggleSheetTreeNodeCommand,
  validateSheetFillForm,
} from '@yudao/univer-sheets';
import React, { useEffect, useState } from 'react';
import { OpenSheetModalOperation } from '../../operations/sheets-ui.operation';
import { ISheetsUIFeatureService } from '../../services/sheets-ui-feature.service';

type InspectorSubTab = 'bind' | 'visual' | 'analytics' | 'fill';

export const SheetInspectorPanel: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(SheetsSelectionsService);
  const templateService = useDependency(ISheetTemplateService);
  const ioService = useDependency(ISheetIoService);
  const featureService = useDependency(ISheetsUIFeatureService);

  const features = useObservable(featureService.features$, featureService.getFeatures());
  const metaVersion = useObservable(templateService.metadataChange$, '');
  const protWarn = useObservable(templateService.protectionWarning$, null);

  const workbook = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<Workbook>(UniverInstanceType.UNIVER_SHEET),
    instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET),
    false,
    [instanceService]
  );

  const [subTab, setSubTab] = useState<InspectorSubTab>('bind');
  const [selTick, setSelTick] = useState(0);
  const [chartType, setChartType] = useState<SheetFloatingChartType>('bar');
  const [chartTitle, setChartTitle] = useState('明细金额趋势对比');
  const [chartCatRange, setChartCatRange] = useState('B6:B6');
  const [chartValRange, setChartValRange] = useState('F6:F6');
  const [pivotRowCol, setPivotRowCol] = useState(1);
  const [pivotColCol, setPivotColCol] = useState(-1);
  const [pivotValCol, setPivotValCol] = useState(5);
  const [pivotAgg, setPivotAgg] = useState<SheetPivotAggFunc>('SUM');
  const [withPivotChart, setWithPivotChart] = useState(true);
  const [fillResultMsg, setFillResultMsg] = useState('');
  const [verLabel, setVerLabel] = useState('');
  const [aiPrompt, setAiPrompt] = useState('');
  const [aiStatusMsg, setAiStatusMsg] = useState('');

  useEffect(() => {
    const sub = selectionService.selectionChanged$.subscribe(() => setSelTick((v) => v + 1));
    const disp = commandService.onCommandExecuted((info) => {
      if (
        info.id === SetRangeValuesMutation.id ||
        info.id === ToggleSheetTreeNodeCommand.id ||
        info.id.startsWith('yudao-sheets')
      ) {
        setSelTick((v) => v + 1);
      }
    });
    return () => {
      sub.unsubscribe();
      disp.dispose();
    };
  }, [selectionService, commandService]);

  if (!workbook) return null;
  void selTick;
  void metaVersion;

  const unitId = workbook.getUnitId();
  const sheet = workbook.getActiveSheet();
  if (!sheet) return null;

  const primary = selectionService.getCurrentLastSelectionPrimaryCell();
  const activeRow = primary?.actualRow ?? 0;
  const activeCol = primary?.actualColumn ?? 0;
  const activeRef = cellCoordsToA1(activeRow, activeCol);
  const activeCell = sheet.getCellRaw(activeRow, activeCol);
  const cellMeta = getCellYudaoMeta(activeCell) ?? {};

  const selections = selectionService.getCurrentSelections();
  let numericCount = 0;
  let nonEmptyCount = 0;
  let numericSum = 0;
  if (selections.length > 0) {
    const rng = selections[selections.length - 1].range;
    for (let r = rng.startRow; r <= Math.min(rng.endRow, rng.startRow + 200); r++) {
      for (let c = rng.startColumn; c <= Math.min(rng.endColumn, rng.startColumn + 50); c++) {
        const raw = sheet.getCellRaw(r, c);
        if (raw?.v !== undefined && raw?.v !== null && raw?.v !== '') {
          nonEmptyCount++;
          const num = Number(raw.v);
          if (typeof raw.v === 'number' || (!Number.isNaN(num) && String(raw.v).trim() !== '')) {
            numericCount++;
            numericSum += num;
          }
        }
      }
    }
  }

  const metadata = templateService.getTemplateMetadata(unitId);
  const allFields = (metadata.datasets ?? []).flatMap((g) => g.fields);
  const boundCount = scanWorkbookBoundCells(workbook.save(), metadata.sampleData).length;
  const printCfg = metadata.printConfig ?? {};
  const protectionCfg = metadata.protection;
  const charts = metadata.charts ?? [];

  const currentExprMatch =
    typeof activeCell?.v === 'string'
      ? activeCell.v.trim().match(/^(?:\$|#)\{(#?[a-zA-Z0-9_.\[\]]+)\}$/)
      : null;
  const currentBoundKey = currentExprMatch?.[1] ?? '';

  const patchCellMeta = (patch: Partial<ISheetCellYudaoMeta> | null) => {
    commandService.syncExecuteCommand(SetSheetCellMetaCommand.id, {
      unitId,
      subUnitId: sheet.getSheetId(),
      row: activeRow,
      col: activeCol,
      meta: patch,
    });
  };

  const handleImportExcelToFill = () => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.xlsx';
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) return;
      try {
        const bytes = new Uint8Array(await file.arrayBuffer());
        const res = await importExcelIntoFillWorkbook(workbook.save(), bytes, {
          sheetId: sheet.getSheetId(),
        });
        const nextSheet = res.snapshot.sheets?.[sheet.getSheetId()];
        if (nextSheet) {
          commandService.syncExecuteCommand(ApplyImportedSheetDataCommand.id, {
            unitId,
            subUnitId: sheet.getSheetId(),
            worksheetData: nextSheet,
          });
        }
        const cs = extractSheetFillChangeset(workbook.save());
        setFillResultMsg(
          res.validation.valid
            ? `✅ Excel导入回填 ${res.importedRowCount} 行！变更集：新增 ${cs.inserted.length} / 修改 ${cs.updated.length} / 删除 ${cs.deleted.length}`
            : `⚠ 已导入 ${res.importedRowCount} 行，但有 ${res.validation.errors.length} 处校验待修正`
        );
      } catch (err: any) {
        setFillResultMsg(`❌ Excel导入回填失败：${err?.message || String(err)}`);
      }
    };
    input.click();
  };

  const handleGenerateAiFormula = async () => {
    try {
      const adapter = templateService.getAiCopilotAdapter();
      const formula = adapter?.generateFormula
        ? await adapter.generateFormula(aiPrompt || '对B2:B10求和', {
            unitId,
            sheetId: sheet.getSheetId(),
            activeCellRef: activeRef,
            datasets: metadata.datasets,
          })
        : generateSheetFormulaByPrompt(aiPrompt || '对B2:B10求和');
      commandService.syncExecuteCommand(SetRangeValuesCommand.id, {
        unitId,
        subUnitId: sheet.getSheetId(),
        range: {
          startRow: activeRow,
          endRow: activeRow,
          startColumn: activeCol,
          endColumn: activeCol,
        },
        value: { f: formula },
      });
      setAiStatusMsg(`✅ 已写入公式 ${formula} -> ${activeRef}`);
    } catch (err: any) {
      setAiStatusMsg(`❌ 生成公式失败：${err?.message || String(err)}`);
    }
  };

  const handleGenerateAiTemplate = async () => {
    try {
      const promptText = aiPrompt || '按部门分组统计金额求和并加人民币大写';
      const adapter = templateService.getAiCopilotAdapter();
      const generated = adapter?.generateTemplate
        ? await adapter.generateTemplate(promptText, {
            unitId,
            sheetId: sheet.getSheetId(),
            datasets: metadata.datasets,
          })
        : generateSheetReportByPrompt(promptText, metadata.datasets);
      const firstId = generated.sheetOrder?.[0] ?? Object.keys(generated.sheets ?? {})[0];
      const firstSheet = firstId ? generated.sheets?.[firstId] : undefined;
      if (firstSheet) {
        commandService.syncExecuteCommand(ApplyImportedSheetDataCommand.id, {
          unitId,
          subUnitId: sheet.getSheetId(),
          worksheetData: firstSheet,
          styles: generated.styles,
        });
        setAiStatusMsg(`✅ 已根据指令生成智能报表模板！`);
      }
    } catch (err: any) {
      setAiStatusMsg(`❌ 智能建表失败：${err?.message || String(err)}`);
    }
  };

  return (
    <div className="yudao-sheet-inspector">
      {/* Active Cell Summary Card */}
      <div className="yudao-sheet-section" style={{ padding: '8px 10px' }}>
        <div className="yudao-sheet-section-title">
          <span>📍 当前单元格：{activeRef}</span>
          <span style={{ fontSize: 11, color: '#64748b' }}>{sheet.getName()}</span>
        </div>
        <div style={{ fontSize: 11.5, color: '#475569', lineHeight: 1.45, wordBreak: 'break-all' }}>
          <span>
            值：<code>{activeCell?.v == null || activeCell?.v === '' ? '(空)' : String(activeCell.v)}</code>
          </span>
          {Boolean(activeCell?.f) && (
            <span style={{ marginLeft: 8 }}>
              公式：<code style={{ color: '#274fee' }}>{String(activeCell?.f)}</code>
            </span>
          )}
        </div>
        {nonEmptyCount > 1 && (
          <div
            style={{
              background: '#eff6ff',
              border: '1px solid #bfdbfe',
              borderRadius: 6,
              padding: '4px 8px',
              fontSize: 11,
              color: '#1e40af',
              display: 'flex',
              justifyContent: 'space-between',
            }}
          >
            <span>计数: {nonEmptyCount}</span>
            {numericCount > 0 && (
              <>
                <span>求和: {Math.round(numericSum * 100) / 100}</span>
                <span>均值: {Math.round((numericSum / numericCount) * 100) / 100}</span>
              </>
            )}
          </div>
        )}
      </div>

      {/* 4-Mode Sub-Navigation when Enterprise Features are Active */}
      {features.datasetBinding && (
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(4, 1fr)', gap: 4 }}>
          {[
            { id: 'bind', label: '⚡ 扩展' },
            { id: 'visual', label: '🎨 视觉' },
            { id: 'analytics', label: '📊 透视' },
            { id: 'fill', label: '📝 填报' },
          ].map((item) => (
            <button
              key={item.id}
              type="button"
              className={`yudao-sheet-btn ${subTab === item.id ? 'is-primary' : ''}`}
              style={{ padding: '4px 2px', fontSize: 11 }}
              onClick={() => setSubTab(item.id as InspectorSubTab)}
            >
              {item.label}
            </button>
          ))}
        </div>
      )}

      {/* SubTab 1: Dataset Binding, Left/Top Parent Cells, Collapsible Tree, Grouping */}
      {features.datasetBinding && subTab === 'bind' && (
        <div className="yudao-sheet-section">
          <div className="yudao-sheet-section-title">
            <span>⚡ 数据集与交叉扩展</span>
            <span style={{ fontSize: 10.5, color: '#059669' }}>全表 {boundCount} 处</span>
          </div>

          <label className="yudao-sheet-field-row">
            <span>占位符语法规范</span>
            <select
              value={metadata.placeholderSyntax ?? 'dollar'}
              onChange={(e) =>
                templateService.setTemplateMetadata(unitId, {
                  ...metadata,
                  placeholderSyntax: e.target.value as 'dollar' | 'hash',
                })
              }
            >
              <option value="dollar">${'{set.field}'}（标准模板语法）</option>
              <option value="hash">#{'{set.field}'}（兼容 AJ-Report / 中国式报表）</option>
            </select>
          </label>

          <label className="yudao-sheet-field-row">
            <span>绑定字段写入 {activeRef}</span>
            <select
              value={currentBoundKey}
              onChange={(e) => {
                const val = e.target.value;
                if (!val) {
                  commandService.syncExecuteCommand(SetRangeValuesCommand.id, {
                    unitId,
                    subUnitId: sheet.getSheetId(),
                    range: {
                      startRow: activeRow,
                      endRow: activeRow,
                      startColumn: activeCol,
                      endColumn: activeCol,
                    },
                    value: { v: '' },
                  });
                } else {
                  commandService.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
                    unitId,
                    subUnitId: sheet.getSheetId(),
                    row: activeRow,
                    col: activeCol,
                    expression: val,
                  });
                }
              }}
            >
              <option value="">-- 未绑定（普通单元格） --</option>
              {allFields.map((f) => (
                <option key={f.key} value={f.key}>
                  {f.label} ({f.key})
                </option>
              ))}
            </select>
          </label>

          <label className="yudao-sheet-field-row">
            <span>扩展方向（支持交叉表横向裂变列）</span>
            <select
              value={cellMeta.expand ?? 'v'}
              onChange={(e) =>
                patchCellMeta({ expand: e.target.value as ISheetCellYudaoMeta['expand'] })
              }
            >
              <option value="v">⬇ 纵向向下扩展行 (List)</option>
              <option value="h">➡ 横向向右扩展列 (Cross-Tab 交叉表)</option>
              <option value="none">⏹ 不扩展（静态单值替换）</option>
            </select>
          </label>

          {/* Left Parent Cell / Top Parent Cell (FineReport Parity) */}
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
            <label className="yudao-sheet-field-row">
              <span>左父格 (leftParentCell)</span>
              <input
                type="text"
                placeholder="如 A6 或 none"
                value={cellMeta.leftParentCell ?? ''}
                onChange={(e) =>
                  patchCellMeta({ leftParentCell: e.target.value.trim() || undefined })
                }
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>上父格 (topParentCell)</span>
              <input
                type="text"
                placeholder="如 B5 或 none"
                value={cellMeta.topParentCell ?? ''}
                onChange={(e) =>
                  patchCellMeta({ topParentCell: e.target.value.trim() || undefined })
                }
              />
            </label>
          </div>

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={Boolean(cellMeta.group)}
              onChange={(e) => patchCellMeta({ group: e.target.checked })}
            />
            <span>相邻相同分组值自动纵向合并单元格 (Group)</span>
          </label>

          {/* Collapsible Tree Report Config */}
          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={Boolean(cellMeta.treeConfig?.enabled)}
              onChange={(e) => {
                if (!e.target.checked) {
                  patchCellMeta({ treeConfig: undefined });
                } else {
                  patchCellMeta({
                    treeConfig: {
                      enabled: true,
                      idField: cellMeta.treeConfig?.idField || 'id',
                      parentIdField: cellMeta.treeConfig?.parentIdField || 'parentId',
                      indentSpaces: 2,
                      defaultCollapsed: false,
                    },
                  });
                }
              }}
            />
            <span>🌲 启用树形折叠报表 (左父格/树形折叠)</span>
          </label>

          {cellMeta.treeConfig?.enabled && (
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
              <label className="yudao-sheet-field-row">
                <span>节点主键字段 (idField)</span>
                <input
                  type="text"
                  value={cellMeta.treeConfig.idField}
                  onChange={(e) =>
                    patchCellMeta({
                      treeConfig: { ...cellMeta.treeConfig!, idField: e.target.value },
                    })
                  }
                />
              </label>
              <label className="yudao-sheet-field-row">
                <span>父节点字段 (parentIdField)</span>
                <input
                  type="text"
                  value={cellMeta.treeConfig.parentIdField}
                  onChange={(e) =>
                    patchCellMeta({
                      treeConfig: { ...cellMeta.treeConfig!, parentIdField: e.target.value },
                    })
                  }
                />
              </label>
            </div>
          )}

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
            <label className="yudao-sheet-field-row">
              <span>分组小计 (Subtotal)</span>
              <select
                value={cellMeta.subtotal ?? 'NONE'}
                onChange={(e) =>
                  patchCellMeta({
                    subtotal:
                      e.target.value === 'NONE'
                        ? undefined
                        : (e.target.value as ISheetCellYudaoMeta['subtotal']),
                  })
                }
              >
                <option value="NONE">无分组小计</option>
                <option value="SUM">组末求和 (SUM)</option>
                <option value="AVG">组末均值 (AVG)</option>
                <option value="MAX">组末最大 (MAX)</option>
                <option value="MIN">组末最小 (MIN)</option>
                <option value="COUNT">组末计数 (COUNT)</option>
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>区域循环块行数 (工资条)</span>
              <select
                value={cellMeta.loopBlockSpanRows ?? 1}
                onChange={(e) => {
                  const n = Number(e.target.value);
                  patchCellMeta({
                    loopBlockSpanRows: n > 1 ? n : undefined,
                    loopBlockGapRows: n > 1 ? 1 : undefined,
                  });
                }}
              >
                <option value={1}>1 行（常规单行列表）</option>
                <option value={2}>2 行块循环（标签卡）</option>
                <option value={3}>3 行块循环（标准工资条）</option>
                <option value={4}>4 行块循环（出入证/工牌）</option>
              </select>
            </label>
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
            <label className="yudao-sheet-field-row">
              <span>条件隐藏行 (hideIf)</span>
              <input
                type="text"
                placeholder="如 ==0 或 <=0"
                value={cellMeta.hideIf ?? ''}
                onChange={(e) => patchCellMeta({ hideIf: e.target.value || undefined })}
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>票据补足 N 倍数空行</span>
              <input
                type="number"
                min={0}
                max={50}
                placeholder="0 不补"
                value={cellMeta.padBlankRowsToMultipleOf ?? 0}
                onChange={(e) => {
                  const n = Number(e.target.value);
                  patchCellMeta({ padBlankRowsToMultipleOf: n > 1 ? n : undefined });
                }}
              />
            </label>
          </div>

          <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap' }}>
            <button
              type="button"
              className="yudao-sheet-btn"
              style={{ flex: 1 }}
              onClick={() =>
                commandService.syncExecuteCommand(ToggleSheetGroupCollapseCommand.id, {
                  unitId,
                  collapsed: true,
                })
              }
            >
              ⊟ 收起分组
            </button>
            <button
              type="button"
              className="yudao-sheet-btn"
              style={{ flex: 1 }}
              onClick={() =>
                commandService.syncExecuteCommand(ToggleSheetGroupCollapseCommand.id, {
                  unitId,
                  collapsed: false,
                })
              }
            >
              ⊞ 展开分组
            </button>
            <button
              type="button"
              className="yudao-sheet-btn"
              style={{ flex: 1 }}
              title="折叠或展开当前选中行的树形子节点"
              onClick={() =>
                commandService.syncExecuteCommand(ToggleSheetTreeNodeCommand.id, {
                  unitId,
                  sheetId: sheet.getSheetId(),
                  rowIndex: activeRow,
                })
              }
            >
              🌲 树折叠切换
            </button>
          </div>
        </div>
      )}

      {/* SubTab 2: Diagonal Header, QRCode/Barcode/CNMONEY, Sparklines */}
      {features.datasetBinding && subTab === 'visual' && (
        <div className="yudao-sheet-section">
          <div className="yudao-sheet-section-title">🎨 斜线表头 · 条码 · 迷你图</div>

          <label className="yudao-sheet-field-row">
            <span>中国式斜线表头（用 | 分隔 2 栏或 3 栏）</span>
            <div style={{ display: 'flex', gap: 4 }}>
              <select
                style={{ width: 92 }}
                value={cellMeta.diagonal?.type ?? 'none'}
                onChange={(e) => {
                  const v = e.target.value;
                  if (v === 'none') {
                    patchCellMeta({ diagonal: undefined });
                  } else {
                    patchCellMeta({
                      diagonal: {
                        type: v as 'single' | 'double',
                        text:
                          cellMeta.diagonal?.text ||
                          (v === 'double' ? '品类|金额|季度' : '品类|项目'),
                      },
                    });
                  }
                }}
              >
                <option value="none">无斜线</option>
                <option value="single">单斜线(2栏)</option>
                <option value="double">双斜线(3栏)</option>
              </select>
              <input
                type="text"
                style={{ flex: 1, minWidth: 0 }}
                placeholder="如：部门|月份"
                disabled={!cellMeta.diagonal}
                value={cellMeta.diagonal?.text ?? ''}
                onChange={(e) =>
                  patchCellMeta({
                    diagonal: {
                      type: cellMeta.diagonal?.type ?? 'single',
                      text: e.target.value,
                    },
                  })
                }
              />
            </div>
          </label>

          <label className="yudao-sheet-field-row">
            <span>单元格内容渲染类型（二维码 / 一二维工业条码 / 大写金额）</span>
            <select
              value={cellMeta.renderType ?? 'text'}
              onChange={(e) =>
                patchCellMeta({
                  renderType:
                    e.target.value === 'text'
                      ? undefined
                      : (e.target.value as SheetRichRenderType),
                })
              }
            >
              <option value="text">普通文本 / 数值</option>
              <option value="qrcode">📱 单元格内嵌二维码 (QRCode)</option>
              <option value="barcode">🏷 单元格内嵌工业一维/二维条码 (Barcode)</option>
              <option value="image">🖼 动态图片 URL</option>
              <option value="cnMoney">💴 人民币财务大写 (CNMONEY)</option>
            </select>
          </label>

          {cellMeta.renderType === 'barcode' && (
            <label className="yudao-sheet-field-row">
              <span>工业条形码/高密二维码码制规范（9 种标准码制）</span>
              <select
                value={cellMeta.barcodeFormat ?? 'CODE128'}
                onChange={(e) =>
                  patchCellMeta({ barcodeFormat: e.target.value as SheetBarcodeFormat })
                }
              >
                <option value="CODE128">CODE128（通用物流/单号）</option>
                <option value="GS1_128">GS1_128（医疗器械/供应链 AI 追溯码）</option>
                <option value="DATAMATRIX">DATAMATRIX（电子元器件 ECC200 二维码）</option>
                <option value="PDF417">PDF417（航空登机牌/堆叠高密条码）</option>
                <option value="EAN13">EAN-13（13位零售商品码）</option>
                <option value="EAN8">EAN-8（8位短商品码）</option>
                <option value="UPC">UPC-A（北美商超码）</option>
                <option value="CODE39">CODE39（资产/车架码）</option>
                <option value="ITF14">ITF-14（物流外箱条码）</option>
              </select>
            </label>
          )}

          <label className="yudao-sheet-field-row">
            <span>单元格迷你图 Sparkline</span>
            <div style={{ display: 'flex', gap: 4 }}>
              <select
                style={{ width: 98 }}
                value={cellMeta.sparkline?.type ?? 'none'}
                onChange={(e) => {
                  const t = e.target.value;
                  if (t === 'none') {
                    patchCellMeta({ sparkline: undefined });
                  } else {
                    patchCellMeta({
                      sparkline: {
                        type: t as 'line' | 'bar' | 'winloss',
                        dataRange: cellMeta.sparkline?.dataRange || 'D6:F6',
                        color: '#2563eb',
                      },
                    });
                  }
                }}
              >
                <option value="none">无迷你图</option>
                <option value="line">📈 折线图</option>
                <option value="bar">📊 柱状图</option>
                <option value="winloss">⚖️ 盈亏图</option>
              </select>
              <input
                type="text"
                style={{ flex: 1, minWidth: 0 }}
                placeholder="数据范围 如 D6:F6"
                disabled={!cellMeta.sparkline}
                value={cellMeta.sparkline?.dataRange ?? ''}
                onChange={(e) =>
                  patchCellMeta({
                    sparkline: {
                      type: cellMeta.sparkline?.type ?? 'line',
                      dataRange: e.target.value,
                    },
                  })
                }
              />
            </div>
          </label>
        </div>
      )}

      {/* SubTab 3: Floating Charts & 2D Pivot Table Generator */}
      {features.datasetBinding && subTab === 'analytics' && (
        <div className="yudao-sheet-section">
          <div className="yudao-sheet-section-title">
            <span>📊 浮动图表 & 透视表</span>
            <span style={{ fontSize: 10.5, color: '#2563eb' }}>{charts.length} 个图表</span>
          </div>

          <label className="yudao-sheet-field-row">
            <span>新增浮动图表（展开列表时自动扩充图表区间！）</span>
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
              <select
                value={chartType}
                onChange={(e) => setChartType(e.target.value as SheetFloatingChartType)}
              >
                <option value="bar">柱状图 (Bar)</option>
                <option value="line">折线图 (Line)</option>
                <option value="area">面积图 (Area)</option>
                <option value="pie">饼图 (Pie)</option>
                <option value="doughnut">环形图 (Doughnut)</option>
                <option value="gauge">仪表盘 (Gauge)</option>
              </select>
              <input
                type="text"
                value={chartTitle}
                onChange={(e) => setChartTitle(e.target.value)}
                placeholder="图表标题"
              />
            </div>
          </label>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>分类标签区间</span>
              <input
                type="text"
                value={chartCatRange}
                onChange={(e) => setChartCatRange(e.target.value)}
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>数值系列区间</span>
              <input
                type="text"
                value={chartValRange}
                onChange={(e) => setChartValRange(e.target.value)}
              />
            </label>
          </div>

          <button
            type="button"
            className="yudao-sheet-btn is-primary"
            onClick={() => {
              templateService.addOrUpdateChart(unitId, {
                id: `chart-${generateRandomId(5)}`,
                sheetId: sheet.getSheetId(),
                title: chartTitle || '业务统计图',
                chartType,
                categoryRange: chartCatRange || 'B6:B9',
                valueRange: chartValRange || 'F6:F9',
                left: 520,
                top: 48 + charts.length * 24,
                width: 280,
                height: 175,
              });
            }}
          >
            ➕ 插入可拖拽浮动图表
          </button>

          <hr style={{ border: 'none', borderTop: '1px solid #e2e8f0', margin: '4px 0' }} />

          <div style={{ fontSize: 11.5, fontWeight: 700, color: '#0f172a' }}>
            🧮 一键生成 2D 数据透视表
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>行维度列</span>
              <select value={pivotRowCol} onChange={(e) => setPivotRowCol(Number(e.target.value))}>
                {[0, 1, 2, 3, 4, 5].map((c) => (
                  <option key={c} value={c}>
                    {colIndexToLetter(c)} 列
                  </option>
                ))}
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>列维度（可选交叉）</span>
              <select value={pivotColCol} onChange={(e) => setPivotColCol(Number(e.target.value))}>
                <option value={-1}>无（一维汇总）</option>
                {[0, 1, 2, 3, 4, 5].map((c) => (
                  <option key={c} value={c}>
                    {colIndexToLetter(c)} 列
                  </option>
                ))}
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>统计数值列</span>
              <select value={pivotValCol} onChange={(e) => setPivotValCol(Number(e.target.value))}>
                {[0, 1, 2, 3, 4, 5, 6].map((c) => (
                  <option key={c} value={c}>
                    {colIndexToLetter(c)} 列
                  </option>
                ))}
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>聚合函数</span>
              <select
                value={pivotAgg}
                onChange={(e) => setPivotAgg(e.target.value as SheetPivotAggFunc)}
              >
                <option value="SUM">求和 (SUM)</option>
                <option value="AVG">均值 (AVG)</option>
                <option value="MAX">最大值 (MAX)</option>
                <option value="MIN">最小值 (MIN)</option>
                <option value="COUNT">计数 (COUNT)</option>
              </select>
            </label>
          </div>
          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer', fontSize: 11.5 }}>
            <input
              type="checkbox"
              checked={withPivotChart}
              onChange={(e) => setWithPivotChart(e.target.checked)}
            />
            <span>同步生成透视联动图表 (Pivot Chart)</span>
          </label>
          <button
            type="button"
            className="yudao-sheet-btn"
            onClick={() =>
              commandService.syncExecuteCommand(GenerateSheetPivotCommand.id, {
                unitId,
                sourceSubUnitId: sheet.getSheetId(),
                pivotConfig: {
                  rowDimCols: [pivotRowCol],
                  colDimCols: pivotColCol >= 0 ? [pivotColCol] : [],
                  valueCol: pivotValCol,
                  aggFunc: pivotAgg,
                  showSubtotals: true,
                  withPivotChart,
                  pivotChartType: chartType,
                },
              })
            }
          >
            ⚡ 生成交叉透视表 Sheet{withPivotChart ? ' + 联动透视图' : ''}
          </button>
        </div>
      )}

      {/* SubTab 4: Online Data Fill, Dynamic Rows, Range Protection & Drill-down */}
      {features.datasetBinding && subTab === 'fill' && (
        <div className="yudao-sheet-section">
          <div className="yudao-sheet-section-title">📝 在线数据填报 & 区域保护</div>

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={Boolean(cellMeta.fillConfig?.editable)}
              onChange={(e) => {
                if (!e.target.checked) {
                  patchCellMeta({ fillConfig: undefined });
                } else {
                  patchCellMeta({
                    fillConfig: {
                      editable: true,
                      fieldKey: `field_${activeRef.toLowerCase()}`,
                      widget: 'text',
                      required: true,
                    },
                  });
                }
              }}
            />
            <span>允许填报回写 {activeRef}（右上角显示填报角标）</span>
          </label>

          {cellMeta.fillConfig?.editable && (
            <>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
                <label className="yudao-sheet-field-row">
                  <span>回写字段名 (fieldKey)</span>
                  <input
                    type="text"
                    value={cellMeta.fillConfig.fieldKey}
                    onChange={(e) =>
                      patchCellMeta({
                        fillConfig: { ...cellMeta.fillConfig!, fieldKey: e.target.value },
                      })
                    }
                  />
                </label>
                <label className="yudao-sheet-field-row">
                  <span>控件校验类型</span>
                  <select
                    value={cellMeta.fillConfig.widget}
                    onChange={(e) =>
                      patchCellMeta({
                        fillConfig: {
                          ...cellMeta.fillConfig!,
                          widget: e.target.value as SheetFillWidgetType,
                        },
                      })
                    }
                  >
                    <option value="text">文本输入</option>
                    <option value="number">数值校验</option>
                    <option value="money">千分位金额</option>
                    <option value="date">日期格式</option>
                    <option value="select">下拉字典枚举</option>
                    <option value="radio">单选按钮组</option>
                    <option value="switch">布尔开关</option>
                    <option value="cascader">省市区/级联选择</option>
                    <option value="imageUpload">图片/附件上传</option>
                  </select>
                </label>
              </div>
              <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={Boolean(cellMeta.fillConfig.required)}
                  onChange={(e) =>
                    patchCellMeta({
                      fillConfig: { ...cellMeta.fillConfig!, required: e.target.checked },
                    })
                  }
                />
                <span>必填校验（红色角标提示）</span>
              </label>
            </>
          )}

          {/* Dynamic Fill Row Actions: Insert Row / Delete Row / Import Excel */}
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1.3fr', gap: 4 }}>
            <button
              type="button"
              className="yudao-sheet-btn"
              onClick={() => {
                const ok = commandService.syncExecuteCommand(InsertSheetFillRowCommand.id, {
                  unitId,
                  sheetId: sheet.getSheetId(),
                  afterRowIndex: activeRow,
                });
                setFillResultMsg(
                  ok ? '✅ 已在当前行下方克隆插入明细填报行（支持撤销）' : '❌ 未检测到可克隆的填报模板行'
                );
              }}
            >
              ➕插行
            </button>
            <button
              type="button"
              className="yudao-sheet-btn"
              onClick={() => {
                const ok = commandService.syncExecuteCommand(DeleteSheetFillRowCommand.id, {
                  unitId,
                  sheetId: sheet.getSheetId(),
                  rowIndex: activeRow,
                });
                setFillResultMsg(
                  ok ? `✅ 已删除第 ${activeRow + 1} 行并记录变更集` : '❌ 当前行无法删除'
                );
              }}
            >
              🗑删行
            </button>
            <button
              type="button"
              className="yudao-sheet-btn"
              onClick={handleImportExcelToFill}
            >
              📥Excel导入回填
            </button>
          </div>

          <button
            type="button"
            className="yudao-sheet-btn is-primary"
            onClick={async () => {
              const snap = workbook.save();
              const res = validateSheetFillForm(snap);
              if (!res.valid) {
                setFillResultMsg(`❌ 校验未通过：${res.errors.map((e) => e.message).join('；')}`);
                return;
              }
              const payload = extractSheetFillValues(snap);
              const cs = extractSheetFillChangeset(snap);
              await ioService.submitFillData(payload);
              setFillResultMsg(
                `✅ 校验通过！单值 ${Object.keys(payload.fields).length} 项 · 变更集(增${cs.inserted.length}/改${cs.updated.length}/删${cs.deleted.length})`
              );
            }}
          >
            ✅ 校验全表填报项并提取入库数据
          </button>

          {fillResultMsg && (
            <div
              style={{
                fontSize: 11,
                padding: '6px 8px',
                borderRadius: 6,
                background: fillResultMsg.startsWith('✅') ? '#ecfdf5' : '#fff1f2',
                color: fillResultMsg.startsWith('✅') ? '#047857' : '#be123c',
                lineHeight: 1.45,
              }}
            >
              {fillResultMsg}
            </div>
          )}

          <hr style={{ border: 'none', borderTop: '1px solid #e2e8f0', margin: '4px 0' }} />

          {/* Sheet & Range Edit Protection Lock */}
          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer', fontWeight: 600 }}>
            <input
              type="checkbox"
              checked={Boolean(protectionCfg?.enabled)}
              onChange={(e) => {
                templateService.setSheetProtection(unitId, {
                  enabled: e.target.checked,
                  lockedSheet: true,
                  editableRanges: protectionCfg?.editableRanges?.length
                    ? protectionCfg.editableRanges
                    : [`${activeRef}:${activeRef}`],
                });
              }}
            />
            <span>🔒 区域保护锁（锁定非填报区域禁止修改）</span>
          </label>

          {protectionCfg?.enabled && (
            <label className="yudao-sheet-field-row">
              <span>允许编辑区间（逗号分隔，如 B6:E20, C3）</span>
              <input
                type="text"
                placeholder="如 B6:E20, F2"
                value={(protectionCfg.editableRanges ?? []).join(', ')}
                onChange={(e) =>
                  templateService.setSheetProtection(unitId, {
                    ...protectionCfg,
                    editableRanges: e.target.value
                      .split(',')
                      .map((s) => s.trim())
                      .filter(Boolean),
                  })
                }
              />
            </label>
          )}

          {protWarn && protWarn.unitId === unitId && (
            <div
              style={{
                fontSize: 10.5,
                padding: '5px 7px',
                borderRadius: 5,
                background: '#fffbeb',
                border: '1px solid #fde68a',
                color: '#92400e',
              }}
            >
              🔒 {protWarn.message}
            </div>
          )}

          <hr style={{ border: 'none', borderTop: '1px solid #e2e8f0', margin: '4px 0' }} />

          <label className="yudao-sheet-field-row">
            <span>🔗 单元格点击钻取 / 图表联动（左下蓝标）</span>
            <div style={{ display: 'flex', gap: 4 }}>
              <select
                style={{ width: 96 }}
                value={cellMeta.drillDown?.mode ?? 'none'}
                onChange={(e) => {
                  const m = e.target.value;
                  if (m === 'none') {
                    patchCellMeta({ drillDown: undefined });
                  } else {
                    patchCellMeta({
                      drillDown: {
                        mode: m as 'report' | 'url' | 'chart',
                        target:
                          m === 'chart'
                            ? charts[0]?.id || 'chart-1'
                            : m === 'url'
                              ? 'https://iocoder.cn?q={value}'
                              : 'RPT_ORDER_DETAIL',
                      },
                    });
                  }
                }}
              >
                <option value="none">无钻取</option>
                <option value="chart">联动图表</option>
                <option value="report">子报表</option>
                <option value="url">外部链接</option>
              </select>
              <input
                type="text"
                style={{ flex: 1, minWidth: 0 }}
                disabled={!cellMeta.drillDown}
                placeholder="目标报表编码 / 图表ID / URL"
                value={cellMeta.drillDown?.target ?? ''}
                onChange={(e) =>
                  patchCellMeta({
                    drillDown: {
                      mode: cellMeta.drillDown?.mode ?? 'report',
                      target: e.target.value,
                    },
                  })
                }
              />
            </div>
          </label>
        </div>
      )}

      {/* Compact AI Copilot Helper Box */}
      <div className="yudao-sheet-section">
        <div className="yudao-sheet-section-title">
          <span>🤖 AI 智能公式/建表</span>
          <span style={{ fontSize: 10, color: '#6366f1' }}>离线规则 + SPI</span>
        </div>
        <input
          type="text"
          style={{
            width: '100%',
            boxSizing: 'border-box',
            fontSize: 11.5,
            padding: '5px 7px',
            borderRadius: 5,
            border: '1px solid #cbd5e1',
          }}
          placeholder="如：按部门分组统计金额求和并加人民币大写"
          value={aiPrompt}
          onChange={(e) => setAiPrompt(e.target.value)}
        />
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 5 }}>
          <button type="button" className="yudao-sheet-btn" onClick={handleGenerateAiFormula}>
            ⚡ 生成公式
          </button>
          <button
            type="button"
            className="yudao-sheet-btn is-primary"
            onClick={handleGenerateAiTemplate}
          >
            📋 智能建表
          </button>
        </div>
        {aiStatusMsg && (
          <div style={{ fontSize: 10.5, color: '#4338ca', lineHeight: 1.35 }}>{aiStatusMsg}</div>
        )}
      </div>

      {/* Print & Pre-printed Overlay Section */}
      {features.printTemplate && (
        <div className="yudao-sheet-section">
          <div className="yudao-sheet-section-title">🖨 套打纸张 · 水印 · 页眉表头</div>

          <label className="yudao-sheet-field-row">
            <span>纸张与针式票据预设</span>
            <select
              value={printCfg.paperOrientation ?? 'A4_LANDSCAPE'}
              onChange={(e) =>
                templateService.patchPrintConfig(unitId, {
                  paperOrientation: e.target.value as SheetPrintPaperPreset,
                })
              }
            >
              <option value="A4_LANDSCAPE">A4 横向 (宽表报表)</option>
              <option value="A4_PORTRAIT">A4 纵向 (标准单据)</option>
              <option value="A3_LANDSCAPE">A3 横向 (超宽台账)</option>
              <option value="INVOICE_240_140">240×140mm 二等分针式票据</option>
              <option value="INVOICE_240_93">240×93mm 三等分针式票据</option>
            </select>
          </label>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>重复表头行 (thead)</span>
              <input
                type="number"
                min={0}
                max={20}
                value={printCfg.repeatHeaderRow ?? 5}
                onChange={(e) => {
                  const n = Number(e.target.value);
                  templateService.patchPrintConfig(unitId, {
                    repeatHeaderRow: n > 0 ? n : null,
                  });
                }}
              />
            </label>
            <label className="yudao-sheet-field-row">
              <span>防伪斜向水印文字</span>
              <input
                type="text"
                placeholder="如：内部资料"
                value={printCfg.watermarkText ?? ''}
                onChange={(e) =>
                  templateService.patchPrintConfig(unitId, {
                    watermarkText: e.target.value,
                  })
                }
              />
            </label>
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
            <label className="yudao-sheet-field-row">
              <span>分栏折行报表（价目/清册）</span>
              <select
                value={printCfg.multiColumnCount ?? 1}
                onChange={(e) =>
                  templateService.patchPrintConfig(unitId, {
                    multiColumnCount: Number(e.target.value) as 1 | 2 | 3 | 4,
                  })
                }
              >
                <option value={1}>1 栏（标准通栏）</option>
                <option value={2}>2 栏左右并排折行</option>
                <option value={3}>3 栏紧凑清单折行</option>
              </select>
            </label>
            <label className="yudao-sheet-field-row">
              <span>每栏折行行数</span>
              <input
                type="number"
                min={5}
                max={100}
                disabled={!printCfg.multiColumnCount || printCfg.multiColumnCount <= 1}
                value={printCfg.multiColumnRowsPerCol ?? 25}
                onChange={(e) =>
                  templateService.patchPrintConfig(unitId, {
                    multiColumnRowsPerCol: Math.max(5, Number(e.target.value) || 25),
                  })
                }
              />
            </label>
          </div>

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={printCfg.showPageBreakLines !== false}
              onChange={(e) =>
                templateService.patchPrintConfig(unitId, {
                  showPageBreakLines: e.target.checked,
                })
              }
            />
            <span>画布实时显示绿色打印分页边界虚线</span>
          </label>

          <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer' }}>
            <input
              type="checkbox"
              checked={Boolean(printCfg.wordFormStyle)}
              onChange={(e) =>
                templateService.patchPrintConfig(unitId, {
                  wordFormStyle: e.target.checked,
                })
              }
            />
            <span>类 Word 文书无边框打印模式</span>
          </label>

          <button
            type="button"
            className="yudao-sheet-btn is-primary"
            onClick={() =>
              commandService.syncExecuteCommand(OpenSheetModalOperation.id, { tab: 'print' })
            }
          >
            🖨 打开套打与分页打印预览
          </button>
        </div>
      )}

      {/* Milestone Version History Time-Machine */}
      <div className="yudao-sheet-section">
        <div className="yudao-sheet-section-title">
          <span>🕒 版本历史时光机</span>
          <span style={{ fontSize: 10.5, color: '#64748b' }}>
            {templateService.listVersionSnapshots(unitId).length} 个快照
          </span>
        </div>
        <div style={{ display: 'flex', gap: 4 }}>
          <input
            type="text"
            style={{ flex: 1, minWidth: 0, fontSize: 11.5, padding: '4px 6px', borderRadius: 5, border: '1px solid #cbd5e1' }}
            placeholder="里程碑备注（可选）"
            value={verLabel}
            onChange={(e) => setVerLabel(e.target.value)}
          />
          <button
            type="button"
            className="yudao-sheet-btn"
            onClick={() => {
              commandService.syncExecuteCommand(SaveSheetVersionCommand.id, {
                unitId,
                label: verLabel || undefined,
              });
              setVerLabel('');
            }}
          >
            💾 存版本
          </button>
        </div>
        {templateService.listVersionSnapshots(unitId).slice(0, 4).map((v) => (
          <div
            key={v.id}
            style={{
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              gap: 6,
              padding: '4px 6px',
              background: '#f8fafc',
              border: '1px solid #e2e8f0',
              borderRadius: 5,
              fontSize: 11,
            }}
          >
            <div style={{ minWidth: 0 }}>
              <div style={{ fontWeight: 600, color: '#0f172a' }}>{v.label}</div>
              <div style={{ color: '#64748b', fontSize: 10 }}>{v.summary}</div>
            </div>
            <button
              type="button"
              className="yudao-sheet-btn"
              style={{ padding: '2px 6px', fontSize: 10.5 }}
              onClick={() =>
                commandService.syncExecuteCommand(RestoreSheetVersionCommand.id, {
                  unitId,
                  versionId: v.id,
                })
              }
            >
              ↺ 回滚
            </button>
          </div>
        ))}
      </div>

      <button
        type="button"
        className="yudao-sheet-btn"
        onClick={() =>
          commandService.syncExecuteCommand(OpenSheetModalOperation.id, { tab: 'export' })
        }
      >
        📊 打开动态展开预览 & 导出 .xlsx / .pdf
      </button>
    </div>
  );
};
