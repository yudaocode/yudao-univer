import { createIdentifier, Disposable, generateRandomId, Tools } from '@univerjs/core';
import {
  type BaseAutomationTriggerType,
  type BaseCellValue,
  type BaseFilterConjunction,
  type IBaseAutomationRule,
  type IBaseAutomationRunLog,
  type IBaseAutomationStep,
  type IBaseField,
  type IBaseFilterRule,
  type IBaseQueuedWebhook,
  type IBaseRecord,
  type IBaseTable,
  type IBaseUnitData,
  isComputedBaseField,
} from '../types/base-data';
import {
  evaluateBaseFormula,
  formatBaseCellValue,
  normalizeLinkIds,
  resolveBaseCellValue,
  toNumericValue,
} from './base-formula-engine';
import { matchesBaseFilterRule } from './base-query-engine';

export const MAX_AUTOMATION_RECURSION_DEPTH = 3;

export interface IBaseWebhookRequest {
  url: string;
  method: string;
  headers?: Record<string, string>;
  body: unknown;
}

export interface IBaseWebhookResponse {
  status: number;
  data?: unknown;
}

export type BaseWebhookExecutor = (
  req: IBaseWebhookRequest
) => Promise<IBaseWebhookResponse> | IBaseWebhookResponse;

export interface IBaseAutomationTriggerEvent {
  trigger: BaseAutomationTriggerType | 'manual';
  tableId: string;
  recordId?: string;
  ruleId?: string;
  changedFieldIds?: string[];
  previousCells?: Record<string, BaseCellValue>;
  webhookPayload?: unknown;
  depth?: number;
}

export interface IBaseAutomationExecutionOptions {
  webhookExecutor?: BaseWebhookExecutor;
  timestamp?: string;
  maxLogs?: number;
}

export interface IBaseAutomationExecutionResult {
  unitData: IBaseUnitData;
  logs: IBaseAutomationRunLog[];
  queuedWebhooks: IBaseQueuedWebhook[];
  executedRuleIds: string[];
}

export interface IBaseAutomationService {
  setWebhookExecutor(executor: BaseWebhookExecutor | undefined): void;
  getWebhookExecutor(): BaseWebhookExecutor | undefined;
}

export const IBaseAutomationService = createIdentifier<IBaseAutomationService>(
  'univer.bases.automation.service'
);

export class BaseAutomationService extends Disposable implements IBaseAutomationService {
  private _webhookExecutor: BaseWebhookExecutor | undefined;

  setWebhookExecutor(executor: BaseWebhookExecutor | undefined): void {
    this._webhookExecutor = executor;
  }

  getWebhookExecutor(): BaseWebhookExecutor | undefined {
    return this._webhookExecutor;
  }
}

function nowTimestamp(): string {
  return new Date().toISOString().replace('T', ' ').slice(0, 19);
}

function syncLinkInTables(
  tables: Record<string, IBaseTable>,
  sourceTableId: string,
  sourceRecordId: string,
  linkField: IBaseField,
  prevLinkedIds: string[],
  nextLinkedIds: string[],
  timestamp: string
): void {
  const targetTableId = linkField.config?.linkedTableId;
  const symFieldId = linkField.config?.symmetricFieldId;
  if (!targetTableId || !symFieldId) return;

  const targetTable = tables[targetTableId];
  const sourceTable = tables[sourceTableId];
  if (!targetTable || !sourceTable) return;
  const symField = targetTable.fields[symFieldId];
  if (!symField || symField.type !== 'link') return;

  const nextSet = new Set(nextLinkedIds);

  for (const oldTargetId of prevLinkedIds) {
    if (nextSet.has(oldTargetId)) continue;
    const targetRec = targetTable.records[oldTargetId];
    if (!targetRec) continue;
    const curBackIds = normalizeLinkIds(targetRec.cells[symFieldId]);
    const filtered = curBackIds.filter((id) => id !== sourceRecordId);
    if (filtered.length !== curBackIds.length) {
      targetRec.cells[symFieldId] = filtered;
      targetRec.lastModifiedTime = timestamp;
    }
  }

  for (const newTargetId of nextLinkedIds) {
    const targetRec = targetTable.records[newTargetId];
    if (!targetRec) continue;
    const curBackIds = normalizeLinkIds(targetRec.cells[symFieldId]);
    if (symField.config?.allowMultiple === false) {
      for (const otherSourceId of curBackIds) {
        if (otherSourceId === sourceRecordId) continue;
        const otherSourceRec = sourceTable.records[otherSourceId];
        if (otherSourceRec) {
          otherSourceRec.cells[linkField.id] = normalizeLinkIds(
            otherSourceRec.cells[linkField.id]
          ).filter((id) => id !== newTargetId);
          otherSourceRec.lastModifiedTime = timestamp;
        }
      }
      targetRec.cells[symFieldId] = [sourceRecordId];
      targetRec.lastModifiedTime = timestamp;
    } else if (!curBackIds.includes(sourceRecordId)) {
      targetRec.cells[symFieldId] = [...curBackIds, sourceRecordId];
      targetRec.lastModifiedTime = timestamp;
    }
  }
}

function findFieldByIdOrName(table: IBaseTable, key: string): IBaseField | undefined {
  return table.fields[key] ?? Object.values(table.fields).find((f) => f.name === key);
}

export function evaluateAutomationConditions(
  conditions: IBaseFilterRule[] | undefined,
  conjunction: BaseFilterConjunction | undefined,
  unitData: IBaseUnitData,
  table: IBaseTable,
  record: IBaseRecord | undefined
): boolean {
  if (!conditions || conditions.length === 0) return true;
  if (!record) return false;
  const mode: BaseFilterConjunction = conjunction ?? 'and';
  const outcomes = conditions.map((rule) => {
    const field = findFieldByIdOrName(table, rule.fieldId);
    if (!field) return true;
    const rawVal = resolveBaseCellValue(unitData, table.id, record, field);
    const dispVal = formatBaseCellValue(unitData, table.id, field, rawVal);
    return matchesBaseFilterRule(rule, field, rawVal, dispVal);
  });
  return mode === 'or' ? outcomes.some(Boolean) : outcomes.every(Boolean);
}

function resolveWebhookPath(payload: unknown, path: string): unknown {
  if (!payload || typeof payload !== 'object') return '';
  const parts = path.split('.').filter(Boolean);
  let cur: unknown = payload;
  for (const p of parts) {
    if (cur && typeof cur === 'object' && p in (cur as Record<string, unknown>)) {
      cur = (cur as Record<string, unknown>)[p];
    } else {
      return '';
    }
  }
  return cur;
}

export function interpolateAutomationString(
  template: string,
  unitData: IBaseUnitData,
  table: IBaseTable,
  record: IBaseRecord | undefined,
  webhookPayload?: unknown
): string {
  if (!template) return '';
  if (template.startsWith('=') && record) {
    const evaluated = evaluateBaseFormula(template.slice(1).trim(), record, table, unitData);
    return evaluated === null || evaluated === undefined ? '' : String(evaluated);
  }
  return template.replace(/\{([^{}]+)\}/g, (_match, rawToken: string) => {
    const token = rawToken.trim();
    if (token.startsWith('webhook.')) {
      const wVal = resolveWebhookPath(webhookPayload, token.slice('webhook.'.length));
      return wVal === null || wVal === undefined ? '' : String(wVal);
    }
    if (!record) return '';
    if (token === 'recordId' || token === '_id') return record.id;
    const field = findFieldByIdOrName(table, token);
    if (!field) return '';
    const val = resolveBaseCellValue(unitData, table.id, record, field);
    return formatBaseCellValue(unitData, table.id, field, val);
  });
}

export function interpolateAutomationCellValue(
  rawTemplate: BaseCellValue,
  targetField: IBaseField | undefined,
  unitData: IBaseUnitData,
  sourceTable: IBaseTable,
  sourceRecord: IBaseRecord | undefined,
  webhookPayload?: unknown
): BaseCellValue {
  if (typeof rawTemplate !== 'string') {
    return Tools.deepClone(rawTemplate);
  }

  // Formula expression starting with '='
  if (rawTemplate.startsWith('=') && sourceRecord) {
    const res = evaluateBaseFormula(rawTemplate.slice(1).trim(), sourceRecord, sourceTable, unitData);
    if (targetField && (targetField.type === 'number' || targetField.type === 'currency' || targetField.type === 'percent' || targetField.type === 'rating')) {
      return toNumericValue(res) ?? 0;
    }
    if (targetField?.type === 'checkbox') {
      return Boolean(res);
    }
    return res as BaseCellValue;
  }

  // Exact single field token `{字段名}` — preserve typed value when compatible
  const exactMatch = /^\{([^{}]+)\}$/.exec(rawTemplate.trim());
  if (exactMatch && sourceRecord) {
    const token = exactMatch[1].trim();
    if (token.startsWith('webhook.')) {
      const wVal = resolveWebhookPath(webhookPayload, token.slice('webhook.'.length));
      return (wVal as BaseCellValue) ?? '';
    }
    if (token === 'recordId' || token === '_id') {
      return targetField?.type === 'link' ? [sourceRecord.id] : sourceRecord.id;
    }
    const srcField = findFieldByIdOrName(sourceTable, token);
    if (srcField) {
      const resolved = resolveBaseCellValue(unitData, sourceTable.id, sourceRecord, srcField);
      if (targetField && targetField.type === srcField.type) {
        return Tools.deepClone(resolved);
      }
      if (
        targetField &&
        (targetField.type === 'number' ||
          targetField.type === 'currency' ||
          targetField.type === 'percent' ||
          targetField.type === 'rating')
      ) {
        const num = toNumericValue(resolved);
        if (num !== null) return num;
      }
      if (targetField?.type === 'checkbox') {
        return Boolean(resolved);
      }
      return formatBaseCellValue(unitData, sourceTable.id, srcField, resolved);
    }
  }

  const interpolated = interpolateAutomationString(
    rawTemplate,
    unitData,
    sourceTable,
    sourceRecord,
    webhookPayload
  );

  if (
    targetField &&
    (targetField.type === 'number' ||
      targetField.type === 'currency' ||
      targetField.type === 'percent' ||
      targetField.type === 'rating')
  ) {
    const n = toNumericValue(interpolated);
    if (n !== null) return n;
  }
  if (targetField?.type === 'checkbox') {
    const lower = interpolated.trim().toLowerCase();
    return lower === 'true' || lower === '1' || lower === '是';
  }
  return interpolated;
}

function interpolateStructuredPayload(
  payload: unknown,
  unitData: IBaseUnitData,
  table: IBaseTable,
  record: IBaseRecord | undefined,
  webhookPayload?: unknown
): unknown {
  if (typeof payload === 'string') {
    const str = interpolateAutomationString(payload, unitData, table, record, webhookPayload);
    const trimmed = str.trim();
    if (
      (trimmed.startsWith('{') && trimmed.endsWith('}')) ||
      (trimmed.startsWith('[') && trimmed.endsWith(']'))
    ) {
      try {
        return JSON.parse(trimmed);
      } catch {
        return str;
      }
    }
    return str;
  }
  if (Array.isArray(payload)) {
    return payload.map((item) =>
      interpolateStructuredPayload(item, unitData, table, record, webhookPayload)
    );
  }
  if (payload && typeof payload === 'object') {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(payload as Record<string, unknown>)) {
      out[k] = interpolateStructuredPayload(v, unitData, table, record, webhookPayload);
    }
    return out;
  }
  return payload;
}

export function normalizeAutomationSteps(rule: IBaseAutomationRule): IBaseAutomationStep[] {
  if (rule.steps && rule.steps.length > 0) {
    return rule.steps;
  }
  if (!rule.action) return [];

  if (rule.action === 'updateRecord') {
    const fieldUpdates =
      (rule.actionConfig?.fieldUpdates as Record<string, BaseCellValue> | undefined) ??
      (rule.actionConfig?.cells as Record<string, BaseCellValue> | undefined) ??
      {};
    return [
      {
        id: `${rule.id}_legacy_update`,
        type: 'updateRecord',
        fieldUpdates,
      },
    ];
  }

  if (rule.action === 'webhook' || rule.action === 'httpWebhook') {
    return [
      {
        id: `${rule.id}_legacy_webhook`,
        type: 'httpWebhook',
        webhookUrl: String(rule.actionConfig?.url ?? 'https://webhook.local/automations'),
        webhookMethod:
          (rule.actionConfig?.method as 'POST' | 'GET' | 'PUT' | undefined) ?? 'POST',
        webhookBodyTemplate: rule.actionConfig?.body,
      },
    ];
  }

  return [
    {
      id: `${rule.id}_legacy_notify`,
      type: 'notify',
      notifyChannel: String(rule.actionConfig?.channel ?? '系统通知'),
      notifyMessage: String(rule.actionConfig?.message ?? rule.name),
    },
  ];
}

function cellsEqual(a: BaseCellValue, b: BaseCellValue): boolean {
  if (a === b) return true;
  if ((a === null || a === undefined || a === '') && (b === null || b === undefined || b === '')) {
    return true;
  }
  return JSON.stringify(a) === JSON.stringify(b);
}

export function doesAutomationTriggerMatch(
  rule: IBaseAutomationRule,
  event: IBaseAutomationTriggerEvent,
  unitData: IBaseUnitData,
  table: IBaseTable,
  record: IBaseRecord | undefined
): { triggerMatched: boolean; conditionsMatched: boolean } {
  if (!rule.enabled && event.ruleId !== rule.id) {
    return { triggerMatched: false, conditionsMatched: false };
  }
  if (rule.tableId !== event.tableId) {
    return { triggerMatched: false, conditionsMatched: false };
  }
  if (event.ruleId && event.ruleId !== rule.id) {
    return { triggerMatched: false, conditionsMatched: false };
  }

  // Explicit manual/dry-run invocation targeting this rule
  if (event.trigger === 'manual' && (!event.ruleId || event.ruleId === rule.id)) {
    const condOk = evaluateAutomationConditions(
      rule.conditions,
      rule.conditionConjunction,
      unitData,
      table,
      record
    );
    return { triggerMatched: true, conditionsMatched: condOk };
  }

  let triggerMatched = false;

  switch (rule.trigger) {
    case 'recordCreated':
      triggerMatched = event.trigger === 'recordCreated';
      break;
    case 'recordUpdated':
      triggerMatched = event.trigger === 'recordUpdated';
      break;
    case 'fieldChanged': {
      if (event.trigger === 'recordUpdated' || event.trigger === 'fieldChanged' || event.trigger === 'recordCreated') {
        const watchedIds = [
          ...(rule.triggerFieldIds ?? []),
          ...(rule.triggerFieldId ? [rule.triggerFieldId] : []),
        ];
        if (watchedIds.length === 0) {
          triggerMatched =
            (event.changedFieldIds?.length ?? 0) > 0 || event.trigger === 'recordCreated';
        } else {
          const changedSet = new Set(event.changedFieldIds ?? []);
          triggerMatched = watchedIds.some((fid) => {
            const resolvedField = findFieldByIdOrName(table, fid);
            const actualId = resolvedField?.id ?? fid;
            if (!changedSet.has(actualId) && !changedSet.has(fid)) {
              if (event.trigger === 'recordCreated' && record) {
                return record.cells[actualId] !== undefined && record.cells[actualId] !== '';
              }
              return false;
            }
            if (event.previousCells && record) {
              return !cellsEqual(event.previousCells[actualId], record.cells[actualId]);
            }
            return true;
          });
        }
      }
      break;
    }
    case 'conditionMatched': {
      if (
        event.trigger === 'conditionMatched' ||
        event.trigger === 'recordCreated' ||
        event.trigger === 'recordUpdated'
      ) {
        const nowMatched = evaluateAutomationConditions(
          rule.conditions,
          rule.conditionConjunction,
          unitData,
          table,
          record
        );
        if (event.previousCells && record && event.trigger === 'recordUpdated' && rule.conditions?.length) {
          const prevRec: IBaseRecord = {
            ...record,
            cells: event.previousCells,
          };
          const prevMatched = evaluateAutomationConditions(
            rule.conditions,
            rule.conditionConjunction,
            unitData,
            table,
            prevRec
          );
          if (prevMatched && nowMatched) {
            return { triggerMatched: false, conditionsMatched: false };
          }
        }
        return { triggerMatched: true, conditionsMatched: nowMatched };
      }
      break;
    }
    case 'fieldMatches': {
      if (
        (event.trigger === 'recordCreated' ||
          event.trigger === 'recordUpdated' ||
          event.trigger === 'fieldChanged') &&
        record
      ) {
        if (!rule.triggerFieldId) {
          triggerMatched = true;
        } else {
          const f = findFieldByIdOrName(table, rule.triggerFieldId);
          if (f) {
            if (
              event.changedFieldIds &&
              event.changedFieldIds.length > 0 &&
              !event.changedFieldIds.includes(f.id)
            ) {
              triggerMatched = false;
            } else {
              const rawVal = resolveBaseCellValue(unitData, table.id, record, f);
              const dispVal = formatBaseCellValue(unitData, table.id, f, rawVal);
              triggerMatched = matchesBaseFilterRule(
                {
                  id: 'legacy_match',
                  fieldId: f.id,
                  operator: 'is',
                  value: rule.triggerValue,
                },
                f,
                rawVal,
                dispVal
              );
            }
          }
        }
      }
      break;
    }
    case 'scheduled':
      triggerMatched = event.trigger === 'scheduled';
      break;
    case 'webhookReceived':
      triggerMatched = event.trigger === 'webhookReceived';
      break;
    default:
      triggerMatched = false;
  }

  if (!triggerMatched) {
    return { triggerMatched: false, conditionsMatched: false };
  }

  const conditionsMatched = evaluateAutomationConditions(
    rule.conditions,
    rule.conditionConjunction,
    unitData,
    table,
    record
  );
  return { triggerMatched: true, conditionsMatched };
}

interface ICascadeEventItem {
  event: IBaseAutomationTriggerEvent;
}

function applyCellsUpdateToRecord(
  workingUnit: IBaseUnitData,
  table: IBaseTable,
  record: IBaseRecord,
  rawUpdates: Record<string, BaseCellValue>,
  sourceTable: IBaseTable,
  sourceRecord: IBaseRecord | undefined,
  webhookPayload: unknown,
  timestamp: string
): { changedFieldIds: string[]; previousCells: Record<string, BaseCellValue> } {
  const previousCells = Tools.deepClone(record.cells);
  const changedFieldIds: string[] = [];

  for (const [key, rawTemplate] of Object.entries(rawUpdates)) {
    const targetField = findFieldByIdOrName(table, key);
    if (!targetField || isComputedBaseField(targetField.type)) continue;

    const computedVal = interpolateAutomationCellValue(
      rawTemplate,
      targetField,
      workingUnit,
      sourceTable,
      sourceRecord,
      webhookPayload
    );

    if (targetField.type === 'link') {
      const prevIds = normalizeLinkIds(record.cells[targetField.id]);
      const rawNextIds = normalizeLinkIds(computedVal);
      const nextIds =
        targetField.config?.allowMultiple === false ? rawNextIds.slice(0, 1) : rawNextIds;
      if (!cellsEqual(prevIds, nextIds)) {
        record.cells[targetField.id] = nextIds;
        syncLinkInTables(
          workingUnit.tables,
          table.id,
          record.id,
          targetField,
          prevIds,
          nextIds,
          timestamp
        );
        changedFieldIds.push(targetField.id);
      }
    } else if (!cellsEqual(record.cells[targetField.id], computedVal)) {
      record.cells[targetField.id] = computedVal;
      changedFieldIds.push(targetField.id);
    }
  }

  if (changedFieldIds.length > 0) {
    record.lastModifiedTime = timestamp;
  }

  return { changedFieldIds, previousCells };
}

function buildWebhookRequestForStep(
  step: IBaseAutomationStep,
  rule: IBaseAutomationRule,
  workingUnit: IBaseUnitData,
  currentTable: IBaseTable,
  currentRecord: IBaseRecord | undefined,
  webhookPayload: unknown
): IBaseWebhookRequest {
  const url = interpolateAutomationString(
    step.webhookUrl || 'https://webhook.local/bases',
    workingUnit,
    currentTable,
    currentRecord,
    webhookPayload
  );
  const method = step.webhookMethod || 'POST';
  let headers: Record<string, string> | undefined;
  if (step.webhookHeaders) {
    headers = {};
    for (const [hk, hv] of Object.entries(step.webhookHeaders)) {
      headers[hk] = interpolateAutomationString(
        hv,
        workingUnit,
        currentTable,
        currentRecord,
        webhookPayload
      );
    }
  }
  const body =
    step.webhookBodyTemplate !== undefined
      ? interpolateStructuredPayload(
          step.webhookBodyTemplate,
          workingUnit,
          currentTable,
          currentRecord,
          webhookPayload
        )
      : {
          ruleId: rule.id,
          ruleName: rule.name,
          tableId: currentTable.id,
          recordId: currentRecord?.id ?? null,
          cells: currentRecord ? Tools.deepClone(currentRecord.cells) : {},
        };

  return { url, method, headers, body };
}

function pushAutomationLog(
  workingUnit: IBaseUnitData,
  log: IBaseAutomationRunLog,
  maxLogs: number = 200
): void {
  if (!workingUnit.automationLogs) {
    workingUnit.automationLogs = [];
  }
  workingUnit.automationLogs.push(log);
  if (workingUnit.automationLogs.length > maxLogs) {
    workingUnit.automationLogs = workingUnit.automationLogs.slice(
      workingUnit.automationLogs.length - maxLogs
    );
  }
}

/**
 * Synchronous in-place runner used inside Univer `ICommand` transitions so all mutations,
 * created linked records, cascaded updates, and `automationLogs` commit atomically with Undo/Redo.
 */
export function runBaseAutomationsInPlaceSync(
  workingUnit: IBaseUnitData,
  initialEvent: IBaseAutomationTriggerEvent,
  options?: IBaseAutomationExecutionOptions
): {
  logs: IBaseAutomationRunLog[];
  queuedWebhooks: IBaseQueuedWebhook[];
  executedRuleIds: string[];
} {
  const logs: IBaseAutomationRunLog[] = [];
  const allQueuedWebhooks: IBaseQueuedWebhook[] = [];
  const executedRuleIds: string[] = [];
  const timestamp = options?.timestamp ?? nowTimestamp();
  const maxLogs = options?.maxLogs ?? 200;

  const queue: IBaseAutomationTriggerEvent[] = [
    { ...initialEvent, depth: initialEvent.depth ?? 1 },
  ];

  while (queue.length > 0) {
    const event = queue.shift()!;
    const depth = event.depth ?? 1;
    const table = workingUnit.tables[event.tableId];
    if (!table) continue;
    const record = event.recordId ? table.records[event.recordId] : undefined;

    const rules = workingUnit.automations ?? [];
    for (const rule of rules) {
      const match = doesAutomationTriggerMatch(rule, event, workingUnit, table, record);
      if (!match.triggerMatched) continue;

      if (depth > MAX_AUTOMATION_RECURSION_DEPTH) {
        const skipLog: IBaseAutomationRunLog = {
          id: `alog_${generateRandomId(6)}`,
          ruleId: rule.id,
          ruleName: rule.name,
          tableId: table.id,
          recordId: record?.id,
          trigger: event.trigger,
          status: 'skipped',
          executedSteps: 0,
          timestamp,
          summary: `递归深度超过上限 (${MAX_AUTOMATION_RECURSION_DEPTH})，已自动拦截防止死循环`,
        };
        logs.push(skipLog);
        pushAutomationLog(workingUnit, skipLog, maxLogs);
        continue;
      }

      if (!match.conditionsMatched) {
        const skipLog: IBaseAutomationRunLog = {
          id: `alog_${generateRandomId(6)}`,
          ruleId: rule.id,
          ruleName: rule.name,
          tableId: table.id,
          recordId: record?.id,
          trigger: event.trigger,
          status: 'skipped',
          executedSteps: 0,
          timestamp,
          summary: '触发器已命中，但未满足前置过滤条件，跳过执行',
        };
        logs.push(skipLog);
        pushAutomationLog(workingUnit, skipLog, maxLogs);
        continue;
      }

      const steps = normalizeAutomationSteps(rule);
      let executedSteps = 0;
      const summaries: string[] = [];
      const ruleQueuedWebhooks: IBaseQueuedWebhook[] = [];
      const cascades: ICascadeEventItem[] = [];
      let errorSummary: string | null = null;

      const execStepList = (
        stepList: IBaseAutomationStep[],
        ctxTable: IBaseTable,
        ctxRecord: IBaseRecord | undefined
      ): void => {
        for (const step of stepList) {
          if (errorSummary) return;

          switch (step.type) {
            case 'updateRecord': {
              if (!ctxRecord || !step.fieldUpdates) break;
              executedSteps += 1;
              const { changedFieldIds, previousCells } = applyCellsUpdateToRecord(
                workingUnit,
                ctxTable,
                ctxRecord,
                step.fieldUpdates,
                ctxTable,
                ctxRecord,
                event.webhookPayload,
                timestamp
              );
              summaries.push(`修改记录 (${changedFieldIds.length} 个字段)`);
              if (changedFieldIds.length > 0) {
                cascades.push({
                  event: {
                    trigger: 'recordUpdated',
                    tableId: ctxTable.id,
                    recordId: ctxRecord.id,
                    changedFieldIds,
                    previousCells,
                    depth: depth + 1,
                  },
                });
              }
              break;
            }

            case 'createLinkedRecord': {
              const targetTableId = step.targetTableId;
              const targetTable = targetTableId ? workingUnit.tables[targetTableId] : undefined;
              if (!targetTable) {
                errorSummary = `目标关联表不存在: ${targetTableId ?? '未指定'}`;
                return;
              }
              executedSteps += 1;
              const newRecId = `rec_auto_${generateRandomId(6)}`;
              const autoNum = targetTable.nextAutoNumber ?? targetTable.recordOrder.length + 1;
              targetTable.nextAutoNumber = autoNum + 1;

              const newRec: IBaseRecord = {
                id: newRecId,
                autoNumber: autoNum,
                createdTime: timestamp,
                lastModifiedTime: timestamp,
                createdBy: '自动化引擎',
                lastModifiedBy: '自动化引擎',
                cells: {},
              };

              targetTable.records[newRecId] = newRec;
              targetTable.recordOrder.push(newRecId);

              if (step.recordCells) {
                applyCellsUpdateToRecord(
                  workingUnit,
                  targetTable,
                  newRec,
                  step.recordCells,
                  ctxTable,
                  ctxRecord,
                  event.webhookPayload,
                  timestamp
                );
              }

              // Link back between ctxRecord and newRec
              if (ctxRecord) {
                const explicitFieldId = step.linkBackFieldId;
                const srcLinkField = explicitFieldId
                  ? ctxTable.fields[explicitFieldId]
                  : Object.values(ctxTable.fields).find(
                      (f) => f.type === 'link' && f.config?.linkedTableId === targetTable.id
                    );
                const tgtLinkField =
                  explicitFieldId && targetTable.fields[explicitFieldId]
                    ? targetTable.fields[explicitFieldId]
                    : Object.values(targetTable.fields).find(
                        (f) => f.type === 'link' && f.config?.linkedTableId === ctxTable.id
                      );

                if (
                  srcLinkField &&
                  srcLinkField.type === 'link' &&
                  srcLinkField.config?.linkedTableId === targetTable.id
                ) {
                  const prevIds = normalizeLinkIds(ctxRecord.cells[srcLinkField.id]);
                  const nextIds =
                    srcLinkField.config?.allowMultiple === false
                      ? [newRecId]
                      : Array.from(new Set([...prevIds, newRecId]));
                  ctxRecord.cells[srcLinkField.id] = nextIds;
                  ctxRecord.lastModifiedTime = timestamp;
                  syncLinkInTables(
                    workingUnit.tables,
                    ctxTable.id,
                    ctxRecord.id,
                    srcLinkField,
                    prevIds,
                    nextIds,
                    timestamp
                  );
                } else if (
                  tgtLinkField &&
                  tgtLinkField.type === 'link' &&
                  tgtLinkField.config?.linkedTableId === ctxTable.id
                ) {
                  const prevIds = normalizeLinkIds(newRec.cells[tgtLinkField.id]);
                  const nextIds =
                    tgtLinkField.config?.allowMultiple === false
                      ? [ctxRecord.id]
                      : Array.from(new Set([...prevIds, ctxRecord.id]));
                  newRec.cells[tgtLinkField.id] = nextIds;
                  syncLinkInTables(
                    workingUnit.tables,
                    targetTable.id,
                    newRecId,
                    tgtLinkField,
                    prevIds,
                    nextIds,
                    timestamp
                  );
                }
              }

              summaries.push(`新建关联记录 -> ${targetTable.name}(${newRecId})`);
              cascades.push({
                event: {
                  trigger: 'recordCreated',
                  tableId: targetTable.id,
                  recordId: newRecId,
                  changedFieldIds: Object.keys(newRec.cells),
                  depth: depth + 1,
                },
              });
              break;
            }

            case 'ifElse': {
              executedSteps += 1;
              const branchMatch = evaluateAutomationConditions(
                step.conditions,
                step.conditionConjunction,
                workingUnit,
                ctxTable,
                ctxRecord
              );
              summaries.push(branchMatch ? 'If条件成立 -> Then分支' : 'If条件不成立 -> Else分支');
              if (branchMatch) {
                execStepList(step.thenSteps ?? [], ctxTable, ctxRecord);
              } else {
                execStepList(step.elseSteps ?? [], ctxTable, ctxRecord);
              }
              break;
            }

            case 'loopRecords': {
              const loopTbl = workingUnit.tables[step.loopTableId || ctxTable.id];
              if (!loopTbl) break;
              executedSteps += 1;
              const matchedRecords = loopTbl.recordOrder
                .map((rid) => loopTbl.records[rid])
                .filter(
                  (r): r is IBaseRecord =>
                    Boolean(r) &&
                    evaluateAutomationConditions(
                      step.loopConditions,
                      step.loopConditionConjunction,
                      workingUnit,
                      loopTbl,
                      r
                    )
                );
              for (const loopRec of matchedRecords) {
                execStepList(step.loopSteps ?? [], loopTbl, loopRec);
              }
              summaries.push(`循环处理 ${matchedRecords.length} 条记录`);
              break;
            }

            case 'httpWebhook': {
              executedSteps += 1;
              const req = buildWebhookRequestForStep(
                step,
                rule,
                workingUnit,
                ctxTable,
                ctxRecord,
                event.webhookPayload
              );
              if (options?.webhookExecutor) {
                try {
                  const resOrPromise = options.webhookExecutor(req);
                  if (
                    resOrPromise &&
                    typeof (resOrPromise as Promise<IBaseWebhookResponse>).then === 'function'
                  ) {
                    summaries.push(`Webhook ${req.method} ${req.url} (异步已派发)`);
                    void (resOrPromise as Promise<IBaseWebhookResponse>).catch(() => {
                      // Handled asynchronously in fire-and-forget sync command mode
                    });
                  } else {
                    const syncRes = resOrPromise as IBaseWebhookResponse;
                    if (syncRes.status >= 400) {
                      errorSummary = `Webhook 响应异常 HTTP ${syncRes.status}`;
                      return;
                    }
                    summaries.push(`Webhook ${req.method} ${req.url} -> ${syncRes.status}`);
                  }
                } catch (err) {
                  errorSummary = err instanceof Error ? err.message : 'Webhook 执行异常';
                  return;
                }
              } else {
                const queued: IBaseQueuedWebhook = {
                  id: `whq_${generateRandomId(6)}`,
                  ruleId: rule.id,
                  ruleName: rule.name,
                  url: req.url,
                  method: req.method,
                  headers: req.headers,
                  body: req.body,
                  timestamp,
                };
                ruleQueuedWebhooks.push(queued);
                allQueuedWebhooks.push(queued);
                if (!workingUnit.queuedWebhooks) workingUnit.queuedWebhooks = [];
                workingUnit.queuedWebhooks.push(queued);
                summaries.push(`Webhook 已入本地离线队列 (${req.url})`);
              }
              break;
            }

            case 'notify': {
              executedSteps += 1;
              const msg = interpolateAutomationString(
                step.notifyMessage || rule.name,
                workingUnit,
                ctxTable,
                ctxRecord,
                event.webhookPayload
              );
              summaries.push(`发送通知 [${step.notifyChannel || '系统'}]: ${msg}`);
              break;
            }
          }
        }
      };

      execStepList(steps, table, record);
      executedRuleIds.push(rule.id);

      const runLog: IBaseAutomationRunLog = {
        id: `alog_${generateRandomId(6)}`,
        ruleId: rule.id,
        ruleName: rule.name,
        tableId: table.id,
        recordId: record?.id,
        trigger: event.trigger,
        status: errorSummary ? 'error' : 'success',
        executedSteps,
        timestamp,
        summary: errorSummary ?? (summaries.join(' -> ') || '规则已执行'),
        ...(ruleQueuedWebhooks.length > 0 ? { queuedWebhooks: ruleQueuedWebhooks } : {}),
      };
      logs.push(runLog);
      pushAutomationLog(workingUnit, runLog, maxLogs);

      if (!errorSummary && cascades.length > 0) {
        for (const c of cascades) {
          queue.push(c.event);
        }
      }
    }
  }

  return {
    logs,
    queuedWebhooks: allQueuedWebhooks,
    executedRuleIds,
  };
}

/**
 * Pure async-capable automation execution engine returning a new `IBaseUnitData` snapshot
 * and awaiting any async `webhookExecutor` responses.
 */
export async function executeBaseAutomations(
  unitData: IBaseUnitData,
  initialEvent: IBaseAutomationTriggerEvent,
  options?: IBaseAutomationExecutionOptions
): Promise<IBaseAutomationExecutionResult> {
  const workingUnit = Tools.deepClone(unitData);
  const logs: IBaseAutomationRunLog[] = [];
  const allQueuedWebhooks: IBaseQueuedWebhook[] = [];
  const executedRuleIds: string[] = [];
  const timestamp = options?.timestamp ?? nowTimestamp();
  const maxLogs = options?.maxLogs ?? 200;

  const queue: IBaseAutomationTriggerEvent[] = [
    { ...initialEvent, depth: initialEvent.depth ?? 1 },
  ];

  while (queue.length > 0) {
    const event = queue.shift()!;
    const depth = event.depth ?? 1;
    const table = workingUnit.tables[event.tableId];
    if (!table) continue;
    const record = event.recordId ? table.records[event.recordId] : undefined;

    const rules = workingUnit.automations ?? [];
    for (const rule of rules) {
      const match = doesAutomationTriggerMatch(rule, event, workingUnit, table, record);
      if (!match.triggerMatched) continue;

      if (depth > MAX_AUTOMATION_RECURSION_DEPTH) {
        const skipLog: IBaseAutomationRunLog = {
          id: `alog_${generateRandomId(6)}`,
          ruleId: rule.id,
          ruleName: rule.name,
          tableId: table.id,
          recordId: record?.id,
          trigger: event.trigger,
          status: 'skipped',
          executedSteps: 0,
          timestamp,
          summary: `递归深度超过上限 (${MAX_AUTOMATION_RECURSION_DEPTH})，已自动拦截防止死循环`,
        };
        logs.push(skipLog);
        pushAutomationLog(workingUnit, skipLog, maxLogs);
        continue;
      }

      if (!match.conditionsMatched) {
        const skipLog: IBaseAutomationRunLog = {
          id: `alog_${generateRandomId(6)}`,
          ruleId: rule.id,
          ruleName: rule.name,
          tableId: table.id,
          recordId: record?.id,
          trigger: event.trigger,
          status: 'skipped',
          executedSteps: 0,
          timestamp,
          summary: '触发器已命中，但未满足前置过滤条件，跳过执行',
        };
        logs.push(skipLog);
        pushAutomationLog(workingUnit, skipLog, maxLogs);
        continue;
      }

      const steps = normalizeAutomationSteps(rule);
      let executedSteps = 0;
      const summaries: string[] = [];
      const ruleQueuedWebhooks: IBaseQueuedWebhook[] = [];
      const cascades: ICascadeEventItem[] = [];
      let errorSummary: string | null = null;

      const execStepListAsync = async (
        stepList: IBaseAutomationStep[],
        ctxTable: IBaseTable,
        ctxRecord: IBaseRecord | undefined
      ): Promise<void> => {
        for (const step of stepList) {
          if (errorSummary) return;

          switch (step.type) {
            case 'updateRecord': {
              if (!ctxRecord || !step.fieldUpdates) break;
              executedSteps += 1;
              const { changedFieldIds, previousCells } = applyCellsUpdateToRecord(
                workingUnit,
                ctxTable,
                ctxRecord,
                step.fieldUpdates,
                ctxTable,
                ctxRecord,
                event.webhookPayload,
                timestamp
              );
              summaries.push(`修改记录 (${changedFieldIds.length} 个字段)`);
              if (changedFieldIds.length > 0) {
                cascades.push({
                  event: {
                    trigger: 'recordUpdated',
                    tableId: ctxTable.id,
                    recordId: ctxRecord.id,
                    changedFieldIds,
                    previousCells,
                    depth: depth + 1,
                  },
                });
              }
              break;
            }

            case 'createLinkedRecord': {
              const targetTableId = step.targetTableId;
              const targetTable = targetTableId ? workingUnit.tables[targetTableId] : undefined;
              if (!targetTable) {
                errorSummary = `目标关联表不存在: ${targetTableId ?? '未指定'}`;
                return;
              }
              executedSteps += 1;
              const newRecId = `rec_auto_${generateRandomId(6)}`;
              const autoNum = targetTable.nextAutoNumber ?? targetTable.recordOrder.length + 1;
              targetTable.nextAutoNumber = autoNum + 1;

              const newRec: IBaseRecord = {
                id: newRecId,
                autoNumber: autoNum,
                createdTime: timestamp,
                lastModifiedTime: timestamp,
                createdBy: '自动化引擎',
                lastModifiedBy: '自动化引擎',
                cells: {},
              };

              targetTable.records[newRecId] = newRec;
              targetTable.recordOrder.push(newRecId);

              if (step.recordCells) {
                applyCellsUpdateToRecord(
                  workingUnit,
                  targetTable,
                  newRec,
                  step.recordCells,
                  ctxTable,
                  ctxRecord,
                  event.webhookPayload,
                  timestamp
                );
              }

              if (ctxRecord) {
                const explicitFieldId = step.linkBackFieldId;
                const srcLinkField = explicitFieldId
                  ? ctxTable.fields[explicitFieldId]
                  : Object.values(ctxTable.fields).find(
                      (f) => f.type === 'link' && f.config?.linkedTableId === targetTable.id
                    );
                const tgtLinkField =
                  explicitFieldId && targetTable.fields[explicitFieldId]
                    ? targetTable.fields[explicitFieldId]
                    : Object.values(targetTable.fields).find(
                        (f) => f.type === 'link' && f.config?.linkedTableId === ctxTable.id
                      );

                if (
                  srcLinkField &&
                  srcLinkField.type === 'link' &&
                  srcLinkField.config?.linkedTableId === targetTable.id
                ) {
                  const prevIds = normalizeLinkIds(ctxRecord.cells[srcLinkField.id]);
                  const nextIds =
                    srcLinkField.config?.allowMultiple === false
                      ? [newRecId]
                      : Array.from(new Set([...prevIds, newRecId]));
                  ctxRecord.cells[srcLinkField.id] = nextIds;
                  ctxRecord.lastModifiedTime = timestamp;
                  syncLinkInTables(
                    workingUnit.tables,
                    ctxTable.id,
                    ctxRecord.id,
                    srcLinkField,
                    prevIds,
                    nextIds,
                    timestamp
                  );
                } else if (
                  tgtLinkField &&
                  tgtLinkField.type === 'link' &&
                  tgtLinkField.config?.linkedTableId === ctxTable.id
                ) {
                  const prevIds = normalizeLinkIds(newRec.cells[tgtLinkField.id]);
                  const nextIds =
                    tgtLinkField.config?.allowMultiple === false
                      ? [ctxRecord.id]
                      : Array.from(new Set([...prevIds, ctxRecord.id]));
                  newRec.cells[tgtLinkField.id] = nextIds;
                  syncLinkInTables(
                    workingUnit.tables,
                    targetTable.id,
                    newRecId,
                    tgtLinkField,
                    prevIds,
                    nextIds,
                    timestamp
                  );
                }
              }

              summaries.push(`新建关联记录 -> ${targetTable.name}(${newRecId})`);
              cascades.push({
                event: {
                  trigger: 'recordCreated',
                  tableId: targetTable.id,
                  recordId: newRecId,
                  changedFieldIds: Object.keys(newRec.cells),
                  depth: depth + 1,
                },
              });
              break;
            }

            case 'ifElse': {
              executedSteps += 1;
              const branchMatch = evaluateAutomationConditions(
                step.conditions,
                step.conditionConjunction,
                workingUnit,
                ctxTable,
                ctxRecord
              );
              summaries.push(branchMatch ? 'If条件成立 -> Then分支' : 'If条件不成立 -> Else分支');
              if (branchMatch) {
                await execStepListAsync(step.thenSteps ?? [], ctxTable, ctxRecord);
              } else {
                await execStepListAsync(step.elseSteps ?? [], ctxTable, ctxRecord);
              }
              break;
            }

            case 'loopRecords': {
              const loopTbl = workingUnit.tables[step.loopTableId || ctxTable.id];
              if (!loopTbl) break;
              executedSteps += 1;
              const matchedRecords = loopTbl.recordOrder
                .map((rid) => loopTbl.records[rid])
                .filter(
                  (r): r is IBaseRecord =>
                    Boolean(r) &&
                    evaluateAutomationConditions(
                      step.loopConditions,
                      step.loopConditionConjunction,
                      workingUnit,
                      loopTbl,
                      r
                    )
                );
              for (const loopRec of matchedRecords) {
                await execStepListAsync(step.loopSteps ?? [], loopTbl, loopRec);
              }
              summaries.push(`循环处理 ${matchedRecords.length} 条记录`);
              break;
            }

            case 'httpWebhook': {
              executedSteps += 1;
              const req = buildWebhookRequestForStep(
                step,
                rule,
                workingUnit,
                ctxTable,
                ctxRecord,
                event.webhookPayload
              );
              if (options?.webhookExecutor) {
                try {
                  const res = await options.webhookExecutor(req);
                  if (res.status >= 400) {
                    errorSummary = `Webhook 响应异常 HTTP ${res.status}`;
                    return;
                  }
                  summaries.push(`Webhook ${req.method} ${req.url} -> ${res.status}`);
                } catch (err) {
                  errorSummary = err instanceof Error ? err.message : 'Webhook 执行异常';
                  return;
                }
              } else {
                const queued: IBaseQueuedWebhook = {
                  id: `whq_${generateRandomId(6)}`,
                  ruleId: rule.id,
                  ruleName: rule.name,
                  url: req.url,
                  method: req.method,
                  headers: req.headers,
                  body: req.body,
                  timestamp,
                };
                ruleQueuedWebhooks.push(queued);
                allQueuedWebhooks.push(queued);
                if (!workingUnit.queuedWebhooks) workingUnit.queuedWebhooks = [];
                workingUnit.queuedWebhooks.push(queued);
                summaries.push(`Webhook 已入本地离线队列 (${req.url})`);
              }
              break;
            }

            case 'notify': {
              executedSteps += 1;
              const msg = interpolateAutomationString(
                step.notifyMessage || rule.name,
                workingUnit,
                ctxTable,
                ctxRecord,
                event.webhookPayload
              );
              summaries.push(`发送通知 [${step.notifyChannel || '系统'}]: ${msg}`);
              break;
            }
          }
        }
      };

      await execStepListAsync(steps, table, record);
      executedRuleIds.push(rule.id);

      const runLog: IBaseAutomationRunLog = {
        id: `alog_${generateRandomId(6)}`,
        ruleId: rule.id,
        ruleName: rule.name,
        tableId: table.id,
        recordId: record?.id,
        trigger: event.trigger,
        status: errorSummary ? 'error' : 'success',
        executedSteps,
        timestamp,
        summary: errorSummary ?? (summaries.join(' -> ') || '规则已执行'),
        ...(ruleQueuedWebhooks.length > 0 ? { queuedWebhooks: ruleQueuedWebhooks } : {}),
      };
      logs.push(runLog);
      pushAutomationLog(workingUnit, runLog, maxLogs);

      if (!errorSummary && cascades.length > 0) {
        for (const c of cascades) {
          queue.push(c.event);
        }
      }
    }
  }

  return {
    unitData: workingUnit,
    logs,
    queuedWebhooks: allQueuedWebhooks,
    executedRuleIds,
  };
}
