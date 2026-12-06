import { generateRandomId, Tools } from '@univerjs/core';
import {
  type BaseCellValue,
  type BaseFilterConjunction,
  type BaseViewType,
  type IBaseField,
  type IBaseFilterRule,
  type IBaseRecord,
  type IBaseRecordComment,
  type IBaseRowAccessRule,
  type IBaseSyncMapping,
  type IBaseTable,
  type IBaseUnitData,
  type IBaseView,
  type IBaseViewShareConfig,
  isComputedBaseField,
  UNIVER_BASE_SCHEMA,
  UNIVER_BASE_SCHEMA_VERSION,
} from '../types/base-data';
import {
  formatBaseCellValue,
  isCellValueEmpty,
  normalizeLinkIds,
  resolveBaseCellValue,
} from './base-formula-engine';
import { matchesBaseFilterRule, queryBaseTableView } from './base-query-engine';

// ============================================================================
// 1. Row-Level Read Scope & Field Masking Engine
// ============================================================================

export interface IBaseRowScopeContext {
  userId: string;
  userName?: string;
  roles?: string[];
  rules: IBaseRowAccessRule[];
}

function recordMatchesOwnerAliases(
  unitData: IBaseUnitData,
  table: IBaseTable,
  record: IBaseRecord,
  ownerFieldId: string,
  aliases: Set<string>
): boolean {
  const field =
    table.fields[ownerFieldId] ??
    Object.values(table.fields).find((f) => f.name === ownerFieldId);

  if (!field) {
    return Boolean(record.createdBy && aliases.has(record.createdBy.toLowerCase()));
  }

  if (field.type === 'createdBy') {
    return Boolean(record.createdBy && aliases.has(record.createdBy.toLowerCase()));
  }
  if (field.type === 'lastModifiedBy') {
    const mod = record.lastModifiedBy ?? record.createdBy;
    return Boolean(mod && aliases.has(mod.toLowerCase()));
  }

  const raw = resolveBaseCellValue(unitData, table.id, record, field);
  if (Array.isArray(raw)) {
    return raw.some((item) => {
      if (typeof item === 'string') {
        return aliases.has(item.toLowerCase());
      }
      if (item && typeof item === 'object') {
        const id = 'id' in item && item.id ? String(item.id).toLowerCase() : '';
        const name = 'name' in item && item.name ? String(item.name).toLowerCase() : '';
        const email = 'email' in item && item.email ? String(item.email).toLowerCase() : '';
        return (id && aliases.has(id)) || (name && aliases.has(name)) || (email && aliases.has(email));
      }
      return false;
    });
  }

  if (raw !== null && raw !== undefined) {
    return aliases.has(String(raw).trim().toLowerCase());
  }
  return false;
}

function evaluateRowAccessRuleOnRecord(
  rule: IBaseRowAccessRule,
  unitData: IBaseUnitData,
  table: IBaseTable,
  record: IBaseRecord,
  context: IBaseRowScopeContext,
  userAliases: Set<string>
): boolean {
  if (rule.allowAllRecords) return true;

  const checks: boolean[] = [];

  if (rule.ownerFieldId) {
    checks.push(recordMatchesOwnerAliases(unitData, table, record, rule.ownerFieldId, userAliases));
  }

  if (rule.filters && rule.filters.length > 0) {
    const filterOutcomes = rule.filters.map((fRule) => {
      const field =
        table.fields[fRule.fieldId] ??
        Object.values(table.fields).find((f) => f.name === fRule.fieldId);
      if (!field) return true;

      const rawVal = resolveBaseCellValue(unitData, table.id, record, field);
      const dispVal = formatBaseCellValue(unitData, table.id, field, rawVal);

      const valStr = typeof fRule.value === 'string' ? fRule.value.trim() : '';
      if (
        valStr === '$currentUser' ||
        valStr === '$userId' ||
        valStr === '{userId}' ||
        valStr === '{currentUser}'
      ) {
        if (field.type === 'person' || field.type === 'createdBy' || field.type === 'lastModifiedBy') {
          const hit = recordMatchesOwnerAliases(unitData, table, record, field.id, userAliases);
          return fRule.operator === 'isNot' || fRule.operator === 'notContains' ? !hit : hit;
        }
        return matchesBaseFilterRule(
          { ...fRule, value: context.userId },
          field,
          rawVal,
          dispVal
        );
      }

      return matchesBaseFilterRule(fRule, field, rawVal, dispVal);
    });

    const conj: BaseFilterConjunction = rule.filterConjunction ?? 'and';
    checks.push(conj === 'or' ? filterOutcomes.some(Boolean) : filterOutcomes.every(Boolean));
  }

  if (checks.length === 0) {
    return true;
  }

  const mode: BaseFilterConjunction = rule.filterConjunction ?? 'and';
  return mode === 'or' ? checks.some(Boolean) : checks.every(Boolean);
}

export function applyBaseRowReadScope(
  unitData: IBaseUnitData,
  context: IBaseRowScopeContext
): IBaseUnitData {
  const scoped = Tools.deepClone(unitData);
  const roleSet = new Set((context.roles ?? []).map((r) => r.toLowerCase()));

  const userAliases = new Set<string>();
  if (context.userId) userAliases.add(context.userId.toLowerCase());
  if (context.userName) userAliases.add(context.userName.toLowerCase());

  const matchedCollab = (unitData.collaborators ?? []).find(
    (c) =>
      c.id === context.userId ||
      c.name === context.userId ||
      (context.userName && c.name === context.userName)
  );
  if (matchedCollab) {
    userAliases.add(matchedCollab.id.toLowerCase());
    userAliases.add(matchedCollab.name.toLowerCase());
    if (matchedCollab.email) userAliases.add(matchedCollab.email.toLowerCase());
  }

  for (const tableId of scoped.tableOrder) {
    const sourceTable = unitData.tables[tableId];
    const targetTable = scoped.tables[tableId];
    if (!sourceTable || !targetTable) continue;

    const tableRules = context.rules.filter(
      (r) => r.tableId === tableId || r.tableId === '*'
    );
    if (tableRules.length === 0) continue;

    const applicableRules = tableRules.filter((r) => {
      const hasRoleFilter = Boolean(r.roles && r.roles.length > 0);
      const hasUserFilter = Boolean(r.userIds && r.userIds.length > 0);
      if (!hasRoleFilter && !hasUserFilter) return true;
      const roleHit =
        hasRoleFilter && r.roles!.some((role) => roleSet.has(role.toLowerCase()));
      const userHit =
        hasUserFilter &&
        r.userIds!.some((uid) => userAliases.has(uid.toLowerCase()) || uid === context.userId);
      return Boolean(roleHit || userHit);
    });

    if (applicableRules.length === 0) {
      targetTable.recordOrder = [];
      targetTable.records = {};
      continue;
    }

    const nextRecordOrder: string[] = [];
    const nextRecords: Record<string, IBaseRecord> = {};
    const fieldsHiddenEverywhere = new Set<string>();

    // Determine fields with maskMode === 'hide' across all applicable rules
    if (applicableRules.every((r) => r.maskMode === 'hide' && (r.restrictedFieldIds?.length ?? 0) > 0)) {
      const firstRestricted = applicableRules[0].restrictedFieldIds ?? [];
      for (const fid of firstRestricted) {
        if (applicableRules.every((r) => r.restrictedFieldIds?.includes(fid))) {
          fieldsHiddenEverywhere.add(fid);
        }
      }
    }

    for (const recId of sourceTable.recordOrder) {
      const srcRec = sourceTable.records[recId];
      if (!srcRec) continue;

      const permittingRules = applicableRules.filter((rule) =>
        evaluateRowAccessRuleOnRecord(rule, unitData, sourceTable, srcRec, context, userAliases)
      );

      if (permittingRules.length === 0) continue;

      const clonedRec = Tools.deepClone(srcRec);

      // A field is restricted on this record if EVERY permitting rule restricts it
      const candidateRestricted = new Set<string>();
      for (const pRule of permittingRules) {
        for (const fid of pRule.restrictedFieldIds ?? []) {
          const resolvedField =
            targetTable.fields[fid] ??
            Object.values(targetTable.fields).find((f) => f.name === fid);
          if (resolvedField) candidateRestricted.add(resolvedField.id);
        }
      }

      for (const fid of candidateRestricted) {
        const restrictedByAll = permittingRules.every((pRule) =>
          (pRule.restrictedFieldIds ?? []).some(
            (rf) => rf === fid || targetTable.fields[fid]?.name === rf
          )
        );
        if (!restrictedByAll) continue;

        const governingRule = permittingRules[0];
        if (governingRule.maskMode === 'hide') {
          delete clonedRec.cells[fid];
          fieldsHiddenEverywhere.add(fid);
        } else {
          const maskVal =
            governingRule.maskValue !== undefined
              ? Tools.deepClone(governingRule.maskValue)
              : '***';
          clonedRec.cells[fid] = maskVal;
          const fld = targetTable.fields[fid];
          if (fld && isComputedBaseField(fld.type)) {
            targetTable.fields[fid] = {
              ...fld,
              type: 'text',
              config: undefined,
            };
          }
        }
      }

      nextRecordOrder.push(recId);
      nextRecords[recId] = clonedRec;
    }

    for (const hiddenFid of fieldsHiddenEverywhere) {
      if (targetTable.fields[hiddenFid] && !targetTable.fields[hiddenFid].isPrimary) {
        targetTable.fields[hiddenFid].hidden = true;
      }
    }

    targetTable.recordOrder = nextRecordOrder;
    targetTable.records = nextRecords;
  }

  // Prune cross-table link references pointing to records filtered out by row read scope
  for (const tbl of Object.values(scoped.tables)) {
    const linkFields = Object.values(tbl.fields).filter(
      (f) => f.type === 'link' && f.config?.linkedTableId && scoped.tables[f.config.linkedTableId]
    );
    if (linkFields.length === 0) continue;
    for (const rec of Object.values(tbl.records)) {
      for (const lf of linkFields) {
        const targetTbl = scoped.tables[lf.config!.linkedTableId!];
        const curIds = normalizeLinkIds(rec.cells[lf.id]);
        const validIds = curIds.filter((id) => Boolean(targetTbl.records[id]));
        if (validIds.length !== curIds.length) {
          rec.cells[lf.id] = validIds;
        }
      }
    }
  }

  return scoped;
}

// ============================================================================
// 2. Cross-Base Table Sync Engine (1-Way, 2-Way & Multi-Source Consolidation)
// ============================================================================

export interface IBaseSyncResult {
  targetUnit: IBaseUnitData;
  insertedCount: number;
  updatedCount: number;
  unchangedCount: number;
  totalTargetRecords: number;
}

export interface IBaseTwoWaySyncResult {
  unitA: IBaseUnitData;
  unitB: IBaseUnitData;
  insertedInA: number;
  updatedInA: number;
  insertedInB: number;
  updatedInB: number;
  conflictsResolved: number;
}

export interface IBaseMultiSourceMergeResult extends IBaseSyncResult {
  deduplicatedCount: number;
}

function nowTimestamp(): string {
  return new Date().toISOString().replace('T', ' ').slice(0, 19);
}

function resolveField(table: IBaseTable, idOrName?: string): IBaseField | undefined {
  if (!idOrName) return undefined;
  return (
    table.fields[idOrName] ??
    Object.values(table.fields).find((f) => f.name === idOrName)
  );
}

function buildFieldMappingPairs(
  sourceTable: IBaseTable,
  targetTable: IBaseTable,
  explicitMap?: Record<string, string>
): Array<{ sourceField: IBaseField; targetField: IBaseField }> {
  const pairs: Array<{ sourceField: IBaseField; targetField: IBaseField }> = [];

  if (explicitMap && Object.keys(explicitMap).length > 0) {
    for (const [srcKey, tgtKey] of Object.entries(explicitMap)) {
      const sField = resolveField(sourceTable, srcKey);
      const tField = resolveField(targetTable, tgtKey);
      if (sField && tField && !isComputedBaseField(tField.type)) {
        pairs.push({ sourceField: sField, targetField: tField });
      }
    }
    return pairs;
  }

  for (const sFieldId of sourceTable.fieldOrder) {
    const sField = sourceTable.fields[sFieldId];
    if (!sField) continue;
    const tField =
      Object.values(targetTable.fields).find((tf) => tf.name === sField.name) ??
      targetTable.fields[sField.id];
    if (tField && !isComputedBaseField(tField.type) && tField.type !== 'link') {
      pairs.push({ sourceField: sField, targetField: tField });
    }
  }
  return pairs;
}

function extractRecordKey(
  unit: IBaseUnitData,
  table: IBaseTable,
  record: IBaseRecord,
  keyField: IBaseField
): string {
  const raw = resolveBaseCellValue(unit, table.id, record, keyField);
  if (isCellValueEmpty(raw)) return '';
  if (typeof raw === 'string' || typeof raw === 'number') {
    return String(raw).trim();
  }
  return formatBaseCellValue(unit, table.id, keyField, raw).trim();
}

function cellsDeepEqual(a: BaseCellValue, b: BaseCellValue): boolean {
  if (a === b) return true;
  if ((a === null || a === undefined || a === '') && (b === null || b === undefined || b === '')) {
    return true;
  }
  return JSON.stringify(a) === JSON.stringify(b);
}

function compareModifiedTimestamps(tsA: string, tsB: string): number {
  const msA = Date.parse(tsA.replace(' ', 'T'));
  const msB = Date.parse(tsB.replace(' ', 'T'));
  if (!Number.isNaN(msA) && !Number.isNaN(msB) && msA !== msB) {
    return msA - msB;
  }
  return tsA.localeCompare(tsB);
}

function passesSourceFilters(
  filters: IBaseFilterRule[] | undefined,
  unit: IBaseUnitData,
  table: IBaseTable,
  record: IBaseRecord
): boolean {
  if (!filters || filters.length === 0) return true;
  return filters.every((rule) => {
    const f = resolveField(table, rule.fieldId);
    if (!f) return true;
    const raw = resolveBaseCellValue(unit, table.id, record, f);
    const disp = formatBaseCellValue(unit, table.id, f, raw);
    return matchesBaseFilterRule(rule, f, raw, disp);
  });
}

export function syncOneWayBaseTable(
  sourceUnit: IBaseUnitData,
  sourceTableId: string,
  targetUnit: IBaseUnitData,
  targetTableId: string,
  mapping?: IBaseSyncMapping
): IBaseSyncResult {
  const sourceTable = sourceUnit.tables[sourceTableId];
  if (!sourceTable) {
    throw new Error(`[UniverBases] Source table "${sourceTableId}" does not exist.`);
  }
  const clonedTargetUnit = Tools.deepClone(targetUnit);
  const targetTable = clonedTargetUnit.tables[targetTableId];
  if (!targetTable) {
    throw new Error(`[UniverBases] Target table "${targetTableId}" does not exist.`);
  }

  const srcKeyField =
    resolveField(sourceTable, mapping?.sourceKeyField) ??
    sourceTable.fields[sourceTable.primaryFieldId] ??
    Object.values(sourceTable.fields)[0];
  const tgtKeyField =
    resolveField(targetTable, mapping?.targetKeyField) ??
    resolveField(targetTable, srcKeyField?.name) ??
    targetTable.fields[targetTable.primaryFieldId] ??
    Object.values(targetTable.fields)[0];

  if (!srcKeyField || !tgtKeyField) {
    throw new Error('[UniverBases] Unable to resolve key fields for one-way table sync.');
  }

  const pairs = buildFieldMappingPairs(sourceTable, targetTable, mapping?.fieldMap);
  if (!pairs.some((p) => p.targetField.id === tgtKeyField.id) && !isComputedBaseField(tgtKeyField.type)) {
    pairs.unshift({ sourceField: srcKeyField, targetField: tgtKeyField });
  }

  const targetByKey = new Map<string, IBaseRecord>();
  for (const rid of targetTable.recordOrder) {
    const rec = targetTable.records[rid];
    if (!rec) continue;
    const k = extractRecordKey(clonedTargetUnit, targetTable, rec, tgtKeyField);
    if (k && !targetByKey.has(k)) {
      targetByKey.set(k, rec);
    }
  }

  const syncTs = mapping?.syncTimestamp ?? nowTimestamp();
  let insertedCount = 0;
  let updatedCount = 0;
  let unchangedCount = 0;
  let nextAuto = targetTable.nextAutoNumber ?? targetTable.recordOrder.length + 1;

  for (const sRecId of sourceTable.recordOrder) {
    const sRec = sourceTable.records[sRecId];
    if (!sRec) continue;
    if (!passesSourceFilters(mapping?.sourceFilters, sourceUnit, sourceTable, sRec)) continue;

    const key = extractRecordKey(sourceUnit, sourceTable, sRec, srcKeyField);
    if (!key) continue;

    const mappedCells: Record<string, BaseCellValue> = {};
    for (const { sourceField, targetField } of pairs) {
      const val = resolveBaseCellValue(sourceUnit, sourceTable.id, sRec, sourceField);
      mappedCells[targetField.id] = Tools.deepClone(val);
    }
    if (!isComputedBaseField(tgtKeyField.type) && mappedCells[tgtKeyField.id] === undefined) {
      mappedCells[tgtKeyField.id] = key;
    }

    const existingTarget = targetByKey.get(key);
    if (!existingTarget) {
      const newId = `rec_sync_${generateRandomId(6)}`;
      const newRec: IBaseRecord = {
        id: newId,
        autoNumber: nextAuto++,
        createdTime: sRec.createdTime || syncTs,
        lastModifiedTime: sRec.lastModifiedTime || syncTs,
        createdBy: sRec.createdBy ?? '跨库同步',
        lastModifiedBy: '跨库同步',
        cells: mappedCells,
      };
      targetTable.records[newId] = newRec;
      targetTable.recordOrder.push(newId);
      targetByKey.set(key, newRec);
      insertedCount += 1;
    } else {
      let changed = false;
      for (const [fid, nextVal] of Object.entries(mappedCells)) {
        if (!cellsDeepEqual(existingTarget.cells[fid], nextVal)) {
          existingTarget.cells[fid] = nextVal;
          changed = true;
        }
      }
      if (changed) {
        existingTarget.lastModifiedTime = syncTs;
        existingTarget.lastModifiedBy = '跨库同步';
        updatedCount += 1;
      } else {
        unchangedCount += 1;
      }
    }
  }

  targetTable.nextAutoNumber = nextAuto;
  clonedTargetUnit.rev = (clonedTargetUnit.rev ?? 1) + 1;

  return {
    targetUnit: clonedTargetUnit,
    insertedCount,
    updatedCount,
    unchangedCount,
    totalTargetRecords: targetTable.recordOrder.length,
  };
}

export function syncTwoWayBaseTables(
  unitA: IBaseUnitData,
  tableIdA: string,
  unitB: IBaseUnitData,
  tableIdB: string,
  mapping?: IBaseSyncMapping
): IBaseTwoWaySyncResult {
  const clonedA = Tools.deepClone(unitA);
  const clonedB = Tools.deepClone(unitB);
  const tableA = clonedA.tables[tableIdA];
  const tableB = clonedB.tables[tableIdB];

  if (!tableA || !tableB) {
    throw new Error('[UniverBases] Both tableA and tableB must exist for two-way sync.');
  }

  const keyFieldA =
    resolveField(tableA, mapping?.sourceKeyField) ??
    tableA.fields[tableA.primaryFieldId] ??
    Object.values(tableA.fields)[0];
  const keyFieldB =
    resolveField(tableB, mapping?.targetKeyField) ??
    resolveField(tableB, keyFieldA?.name) ??
    tableB.fields[tableB.primaryFieldId] ??
    Object.values(tableB.fields)[0];

  if (!keyFieldA || !keyFieldB) {
    throw new Error('[UniverBases] Unable to resolve key fields for two-way table sync.');
  }

  const pairsAtoB = buildFieldMappingPairs(tableA, tableB, mapping?.fieldMap);
  if (!pairsAtoB.some((p) => p.targetField.id === keyFieldB.id) && !isComputedBaseField(keyFieldB.type)) {
    pairsAtoB.unshift({ sourceField: keyFieldA, targetField: keyFieldB });
  }

  const reverseFieldMap: Record<string, string> | undefined = mapping?.fieldMap
    ? Object.fromEntries(Object.entries(mapping.fieldMap).map(([k, v]) => [v, k]))
    : undefined;
  const pairsBtoA = buildFieldMappingPairs(tableB, tableA, reverseFieldMap);
  if (!pairsBtoA.some((p) => p.targetField.id === keyFieldA.id) && !isComputedBaseField(keyFieldA.type)) {
    pairsBtoA.unshift({ sourceField: keyFieldB, targetField: keyFieldA });
  }

  const mapA = new Map<string, IBaseRecord>();
  const orderedKeys: string[] = [];
  for (const rid of tableA.recordOrder) {
    const rec = tableA.records[rid];
    if (!rec) continue;
    const k = extractRecordKey(clonedA, tableA, rec, keyFieldA);
    if (k && !mapA.has(k)) {
      mapA.set(k, rec);
      orderedKeys.push(k);
    }
  }

  const mapB = new Map<string, IBaseRecord>();
  for (const rid of tableB.recordOrder) {
    const rec = tableB.records[rid];
    if (!rec) continue;
    const k = extractRecordKey(clonedB, tableB, rec, keyFieldB);
    if (k && !mapB.has(k)) {
      mapB.set(k, rec);
      if (!mapA.has(k)) orderedKeys.push(k);
    }
  }

  const strategy = mapping?.conflictStrategy ?? 'latestWins';
  const syncTs = mapping?.syncTimestamp ?? nowTimestamp();

  let insertedInA = 0;
  let updatedInA = 0;
  let insertedInB = 0;
  let updatedInB = 0;
  let conflictsResolved = 0;
  let nextAutoA = tableA.nextAutoNumber ?? tableA.recordOrder.length + 1;
  let nextAutoB = tableB.nextAutoNumber ?? tableB.recordOrder.length + 1;

  for (const key of orderedKeys) {
    const recA = mapA.get(key);
    const recB = mapB.get(key);

    if (recA && !recB) {
      const cellsB: Record<string, BaseCellValue> = {};
      for (const { sourceField, targetField } of pairsAtoB) {
        cellsB[targetField.id] = Tools.deepClone(
          resolveBaseCellValue(clonedA, tableA.id, recA, sourceField)
        );
      }
      const newIdB = `rec_sync_${generateRandomId(6)}`;
      tableB.records[newIdB] = {
        id: newIdB,
        autoNumber: nextAutoB++,
        createdTime: recA.createdTime || syncTs,
        lastModifiedTime: recA.lastModifiedTime || syncTs,
        createdBy: recA.createdBy ?? '双向同步',
        lastModifiedBy: '双向同步',
        cells: cellsB,
      };
      tableB.recordOrder.push(newIdB);
      insertedInB += 1;
      continue;
    }

    if (!recA && recB) {
      const cellsA: Record<string, BaseCellValue> = {};
      for (const { sourceField, targetField } of pairsBtoA) {
        cellsA[targetField.id] = Tools.deepClone(
          resolveBaseCellValue(clonedB, tableB.id, recB, sourceField)
        );
      }
      const newIdA = `rec_sync_${generateRandomId(6)}`;
      tableA.records[newIdA] = {
        id: newIdA,
        autoNumber: nextAutoA++,
        createdTime: recB.createdTime || syncTs,
        lastModifiedTime: recB.lastModifiedTime || syncTs,
        createdBy: recB.createdBy ?? '双向同步',
        lastModifiedBy: '双向同步',
        cells: cellsA,
      };
      tableA.recordOrder.push(newIdA);
      insertedInA += 1;
      continue;
    }

    if (recA && recB) {
      // Check if mapped cells differ
      let hasDiff = false;
      for (const { sourceField, targetField } of pairsAtoB) {
        const valA = resolveBaseCellValue(clonedA, tableA.id, recA, sourceField);
        const valB = resolveBaseCellValue(clonedB, tableB.id, recB, targetField);
        if (!cellsDeepEqual(valA, valB)) {
          hasDiff = true;
          break;
        }
      }
      if (!hasDiff) continue;

      conflictsResolved += 1;
      let winner: 'A' | 'B';
      if (strategy === 'sourceWins') {
        winner = 'A';
      } else if (strategy === 'targetWins') {
        winner = 'B';
      } else {
        winner =
          compareModifiedTimestamps(recA.lastModifiedTime, recB.lastModifiedTime) >= 0
            ? 'A'
            : 'B';
      }

      if (winner === 'A') {
        for (const { sourceField, targetField } of pairsAtoB) {
          if (isComputedBaseField(targetField.type)) continue;
          recB.cells[targetField.id] = Tools.deepClone(
            resolveBaseCellValue(clonedA, tableA.id, recA, sourceField)
          );
        }
        recB.lastModifiedTime = recA.lastModifiedTime || syncTs;
        recB.lastModifiedBy = '双向同步';
        updatedInB += 1;
      } else {
        for (const { sourceField, targetField } of pairsBtoA) {
          if (isComputedBaseField(targetField.type)) continue;
          recA.cells[targetField.id] = Tools.deepClone(
            resolveBaseCellValue(clonedB, tableB.id, recB, sourceField)
          );
        }
        recA.lastModifiedTime = recB.lastModifiedTime || syncTs;
        recA.lastModifiedBy = '双向同步';
        updatedInA += 1;
      }
    }
  }

  tableA.nextAutoNumber = nextAutoA;
  tableB.nextAutoNumber = nextAutoB;
  clonedA.rev = (clonedA.rev ?? 1) + 1;
  clonedB.rev = (clonedB.rev ?? 1) + 1;

  return {
    unitA: clonedA,
    unitB: clonedB,
    insertedInA,
    updatedInA,
    insertedInB,
    updatedInB,
    conflictsResolved,
  };
}

export function mergeMultipleSourcesIntoBaseTable(
  sources: Array<{ unit: IBaseUnitData; tableId: string; sourceTag?: string }>,
  targetUnit: IBaseUnitData,
  targetTableId: string,
  keyFieldName: string,
  options?: {
    sourceTagFieldName?: string;
    conflictStrategy?: 'latestWins' | 'firstWins' | 'lastWins';
    syncTimestamp?: string;
  }
): IBaseMultiSourceMergeResult {
  const clonedTargetUnit = Tools.deepClone(targetUnit);
  const targetTable = clonedTargetUnit.tables[targetTableId];
  if (!targetTable) {
    throw new Error(`[UniverBases] Target table "${targetTableId}" does not exist.`);
  }

  const tgtKeyField =
    resolveField(targetTable, keyFieldName) ??
    targetTable.fields[targetTable.primaryFieldId] ??
    Object.values(targetTable.fields)[0];
  if (!tgtKeyField) {
    throw new Error(`[UniverBases] Target key field "${keyFieldName}" not found.`);
  }

  const hasAnySourceTag = sources.some((s) => Boolean(s.sourceTag));
  const tagFieldName = options?.sourceTagFieldName || '数据来源';
  let sourceTagField =
    resolveField(targetTable, tagFieldName) ?? resolveField(targetTable, '来源');

  if (hasAnySourceTag && !sourceTagField) {
    const newTagFieldId = 'fld_sync_source_tag';
    sourceTagField = {
      id: newTagFieldId,
      name: tagFieldName,
      type: 'text',
      width: 140,
    };
    targetTable.fields[newTagFieldId] = sourceTagField;
    targetTable.fieldOrder.push(newTagFieldId);
  }

  const targetByKey = new Map<string, { record: IBaseRecord; wasInsertedInMerge: boolean }>();
  for (const rid of targetTable.recordOrder) {
    const rec = targetTable.records[rid];
    if (!rec) continue;
    const k = extractRecordKey(clonedTargetUnit, targetTable, rec, tgtKeyField);
    if (k && !targetByKey.has(k)) {
      targetByKey.set(k, { record: rec, wasInsertedInMerge: false });
    }
  }

  const strategy = options?.conflictStrategy ?? 'latestWins';
  const syncTs = options?.syncTimestamp ?? nowTimestamp();
  let insertedCount = 0;
  let updatedCount = 0;
  let unchangedCount = 0;
  let deduplicatedCount = 0;
  let nextAuto = targetTable.nextAutoNumber ?? targetTable.recordOrder.length + 1;
  const seenInSources = new Set<string>();

  for (const srcItem of sources) {
    const srcTable = srcItem.unit.tables[srcItem.tableId];
    if (!srcTable) continue;

    const srcKeyField =
      resolveField(srcTable, keyFieldName) ??
      srcTable.fields[srcTable.primaryFieldId] ??
      Object.values(srcTable.fields)[0];
    if (!srcKeyField) continue;

    const pairs = buildFieldMappingPairs(srcTable, targetTable);
    if (!pairs.some((p) => p.targetField.id === tgtKeyField.id) && !isComputedBaseField(tgtKeyField.type)) {
      pairs.unshift({ sourceField: srcKeyField, targetField: tgtKeyField });
    }

    for (const sRecId of srcTable.recordOrder) {
      const sRec = srcTable.records[sRecId];
      if (!sRec) continue;
      const key = extractRecordKey(srcItem.unit, srcTable, sRec, srcKeyField);
      if (!key) continue;

      if (seenInSources.has(key)) {
        deduplicatedCount += 1;
      } else {
        seenInSources.add(key);
      }

      const mappedCells: Record<string, BaseCellValue> = {};
      for (const { sourceField, targetField } of pairs) {
        mappedCells[targetField.id] = Tools.deepClone(
          resolveBaseCellValue(srcItem.unit, srcTable.id, sRec, sourceField)
        );
      }
      if (srcItem.sourceTag && sourceTagField) {
        mappedCells[sourceTagField.id] = srcItem.sourceTag;
      }

      const existing = targetByKey.get(key);
      if (!existing) {
        const newId = `rec_merge_${generateRandomId(6)}`;
        const newRec: IBaseRecord = {
          id: newId,
          autoNumber: nextAuto++,
          createdTime: sRec.createdTime || syncTs,
          lastModifiedTime: sRec.lastModifiedTime || syncTs,
          createdBy: srcItem.sourceTag ?? sRec.createdBy ?? '多源归集',
          lastModifiedBy: srcItem.sourceTag ?? '多源归集',
          cells: mappedCells,
        };
        targetTable.records[newId] = newRec;
        targetTable.recordOrder.push(newId);
        targetByKey.set(key, { record: newRec, wasInsertedInMerge: true });
        insertedCount += 1;
      } else {
        const tgtRec = existing.record;
        const shouldOverwrite =
          strategy === 'lastWins'
            ? true
            : strategy === 'firstWins'
              ? false
              : compareModifiedTimestamps(sRec.lastModifiedTime, tgtRec.lastModifiedTime) >= 0;

        if (!shouldOverwrite) {
          unchangedCount += 1;
          continue;
        }

        let changed = false;
        for (const [fid, val] of Object.entries(mappedCells)) {
          if (!cellsDeepEqual(tgtRec.cells[fid], val)) {
            tgtRec.cells[fid] = val;
            changed = true;
          }
        }
        if (changed) {
          tgtRec.lastModifiedTime = sRec.lastModifiedTime || syncTs;
          if (!existing.wasInsertedInMerge) {
            updatedCount += 1;
          }
        } else {
          unchangedCount += 1;
        }
      }
    }
  }

  targetTable.nextAutoNumber = nextAuto;
  clonedTargetUnit.rev = (clonedTargetUnit.rev ?? 1) + 1;

  return {
    targetUnit: clonedTargetUnit,
    insertedCount,
    updatedCount,
    unchangedCount,
    deduplicatedCount,
    totalTargetRecords: targetTable.recordOrder.length,
  };
}

export const syncBaseTables = {
  oneWay: syncOneWayBaseTable,
  twoWay: syncTwoWayBaseTables,
  mergeMultipleSources: mergeMultipleSourcesIntoBaseTable,
} as const;

// ============================================================================
// 3. Password- & Expiry-Controlled Scoped View / Form Share Bundle Engine
// ============================================================================

const SHA256_K = new Uint32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
]);

function rotr32(x: number, n: number): number {
  return ((x >>> n) | (x << (32 - n))) >>> 0;
}

/**
 * Pure-TS FIPS 180-4 SHA-256 digest (100% browser + Node compatible, zero `node:crypto` dependency).
 */
export function sha256Hex(message: string): string {
  const bytes = new TextEncoder().encode(message);
  const bitLenHi = Math.floor((bytes.length * 8) / 0x100000000);
  const bitLenLo = (bytes.length * 8) >>> 0;

  const paddedLen = Math.ceil((bytes.length + 9) / 64) * 64;
  const padded = new Uint8Array(paddedLen);
  padded.set(bytes, 0);
  padded[bytes.length] = 0x80;

  const view = new DataView(padded.buffer);
  view.setUint32(paddedLen - 8, bitLenHi >>> 0, false);
  view.setUint32(paddedLen - 4, bitLenLo >>> 0, false);

  let h0 = 0x6a09e667;
  let h1 = 0xbb67ae85;
  let h2 = 0x3c6ef372;
  let h3 = 0xa54ff53a;
  let h4 = 0x510e527f;
  let h5 = 0x9b05688c;
  let h6 = 0x1f83d9ab;
  let h7 = 0x5be0cd19;

  const w = new Uint32Array(64);

  for (let offset = 0; offset < paddedLen; offset += 64) {
    for (let i = 0; i < 16; i += 1) {
      w[i] = view.getUint32(offset + i * 4, false);
    }
    for (let i = 16; i < 64; i += 1) {
      const s0 = rotr32(w[i - 15], 7) ^ rotr32(w[i - 15], 18) ^ (w[i - 15] >>> 3);
      const s1 = rotr32(w[i - 2], 17) ^ rotr32(w[i - 2], 19) ^ (w[i - 2] >>> 10);
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) >>> 0;
    }

    let a = h0;
    let b = h1;
    let c = h2;
    let d = h3;
    let e = h4;
    let f = h5;
    let g = h6;
    let h = h7;

    for (let i = 0; i < 64; i += 1) {
      const sum1 = rotr32(e, 6) ^ rotr32(e, 11) ^ rotr32(e, 25);
      const ch = (e & f) ^ (~e & g);
      const temp1 = (h + sum1 + ch + SHA256_K[i] + w[i]) >>> 0;
      const sum0 = rotr32(a, 2) ^ rotr32(a, 13) ^ rotr32(a, 22);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const temp2 = (sum0 + maj) >>> 0;

      h = g;
      g = f;
      f = e;
      e = (d + temp1) >>> 0;
      d = c;
      c = b;
      b = a;
      a = (temp1 + temp2) >>> 0;
    }

    h0 = (h0 + a) >>> 0;
    h1 = (h1 + b) >>> 0;
    h2 = (h2 + c) >>> 0;
    h3 = (h3 + d) >>> 0;
    h4 = (h4 + e) >>> 0;
    h5 = (h5 + f) >>> 0;
    h6 = (h6 + g) >>> 0;
    h7 = (h7 + h) >>> 0;
  }

  return [h0, h1, h2, h3, h4, h5, h6, h7]
    .map((v) => v.toString(16).padStart(8, '0'))
    .join('');
}

export function hashBaseSharePassword(password: string, salt: string): string {
  return sha256Hex(`univer-base-share-v1:${salt}:${password}`);
}

function constantTimeHexEquals(a: string, b: string): boolean {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i += 1) {
    diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return diff === 0;
}

export type IBaseViewShareCreateInput = Omit<IBaseViewShareConfig, 'id' | 'readOnly'> & {
  id?: string;
  readOnly?: true | boolean;
};

export interface IBaseSharedViewBundle {
  id: string;
  shareId: string;
  url: string;
  unitId: string;
  unitName: string;
  tableId: string;
  viewId: string;
  viewType: BaseViewType;
  readOnly: true;
  allowSubmitForm: boolean;
  allowExportCsv: boolean;
  passwordProtected: boolean;
  passwordSalt?: string;
  passwordHash?: string;
  allowedEmailDomains?: string[];
  expiresAt?: string;
  createdAt: string;
  scopedSnapshot: IBaseUnitData;
}

export interface IBaseShareVerifyCredentials {
  password?: string;
  viewerEmail?: string;
  email?: string;
  now?: string | number | Date;
}

export type BaseSharedViewDenyReason =
  | 'EXPIRED'
  | 'PASSWORD_REQUIRED'
  | 'INVALID_PASSWORD'
  | 'EMAIL_REQUIRED'
  | 'DOMAIN_NOT_ALLOWED'
  | 'INVALID_BUNDLE';

export interface IBaseSharedViewAccessResult {
  allowed: boolean;
  reason?: BaseSharedViewDenyReason;
  message?: string;
  unitData?: IBaseUnitData;
  capabilities?: {
    readOnly: true;
    allowSubmitForm: boolean;
    allowExportCsv: boolean;
  };
}

function normalizeEmailDomainList(domains?: string[]): string[] | undefined {
  if (!domains || domains.length === 0) return undefined;
  const cleaned = Array.from(
    new Set(
      domains
        .map((d) => d.trim().replace(/^@+/, '').toLowerCase())
        .filter((d) => d.length > 0)
    )
  );
  return cleaned.length > 0 ? cleaned : undefined;
}

function formulaDependsOnMissingField(
  formula: string | undefined,
  visibleFieldsById: Map<string, IBaseField>,
  visibleFieldsByName: Map<string, IBaseField>
): boolean {
  if (!formula) return false;
  let missing = false;
  formula.replace(/\{([^{}]+)\}/g, (_m, rawRef: string) => {
    const ref = rawRef.trim();
    if (!visibleFieldsById.has(ref) && !visibleFieldsByName.has(ref)) {
      missing = true;
    }
    return _m;
  });
  return missing;
}

function materializeScopedSharedViewUnit(
  unitData: IBaseUnitData,
  tableId: string,
  viewId: string,
  meta: {
    shareId: string;
    allowSubmitForm: boolean;
    allowExportCsv: boolean;
    expiresAt?: string;
  }
): IBaseUnitData {
  const table = unitData.tables[tableId];
  if (!table) {
    throw new Error(`[UniverBases] Shared table "${tableId}" does not exist.`);
  }
  const view = table.views[viewId];
  if (!view) {
    throw new Error(
      `[UniverBases] Shared view "${viewId}" does not exist on table "${tableId}".`
    );
  }

  const queryRes = queryBaseTableView(unitData, tableId, viewId);
  let visibleFields = [...queryRes.visibleFields];

  // For form views with explicit form field items, exclude items configured unconditionally hidden
  if (view.type === 'form' && view.formConfig?.fields?.length) {
    const formMap = new Map(view.formConfig.fields.map((item) => [item.fieldId, item]));
    visibleFields = visibleFields.filter((f) => {
      const cfg = formMap.get(f.id);
      if (!cfg) return true;
      if (cfg.visible === false && (!cfg.visibleWhen || cfg.visibleWhen.length === 0)) {
        return false;
      }
      return true;
    });
  }

  const visibleFieldsById = new Map(visibleFields.map((f) => [f.id, f]));
  const visibleFieldsByName = new Map(visibleFields.map((f) => [f.name, f]));

  const scopedFields: Record<string, IBaseField> = {};
  const fieldsNeedingStaticSnapshot = new Map<string, 'number' | 'text'>();

  for (const field of visibleFields) {
    const clonedField = Tools.deepClone(field);
    delete clonedField.hidden;

    if (clonedField.type === 'link') {
      const linkedTid = clonedField.config?.linkedTableId;
      if (linkedTid && linkedTid !== tableId) {
        fieldsNeedingStaticSnapshot.set(clonedField.id, 'text');
        scopedFields[clonedField.id] = {
          id: clonedField.id,
          name: clonedField.name,
          type: 'text',
          isPrimary: clonedField.isPrimary,
          width: clonedField.width,
          description: clonedField.description,
        };
        continue;
      }
    } else if (
      clonedField.type === 'lookup' ||
      clonedField.type === 'rollup' ||
      clonedField.type === 'count'
    ) {
      const linkFid = clonedField.config?.linkFieldId;
      const linkFld = linkFid ? visibleFieldsById.get(linkFid) : undefined;
      const isSelfLinkVisible =
        Boolean(linkFld && linkFld.type === 'link' && linkFld.config?.linkedTableId === tableId) &&
        (!clonedField.config?.lookupFieldId ||
          visibleFieldsById.has(clonedField.config.lookupFieldId));

      if (!isSelfLinkVisible) {
        const staticKind: 'number' | 'text' =
          clonedField.type === 'count' ||
          (clonedField.type === 'rollup' && clonedField.config?.rollupFunction !== 'values')
            ? 'number'
            : 'text';
        fieldsNeedingStaticSnapshot.set(clonedField.id, staticKind);
        scopedFields[clonedField.id] = {
          id: clonedField.id,
          name: clonedField.name,
          type: staticKind,
          isPrimary: clonedField.isPrimary,
          width: clonedField.width,
          description: clonedField.description,
          config:
            staticKind === 'number' && clonedField.config?.precision !== undefined
              ? { precision: clonedField.config.precision }
              : undefined,
        };
        continue;
      }
    } else if (clonedField.type === 'formula') {
      if (
        formulaDependsOnMissingField(
          clonedField.config?.formula,
          visibleFieldsById,
          visibleFieldsByName
        )
      ) {
        const anyNumeric = queryRes.rows.some(
          (r) => typeof r.values[clonedField.id] === 'number'
        );
        const staticKind: 'number' | 'text' = anyNumeric ? 'number' : 'text';
        fieldsNeedingStaticSnapshot.set(clonedField.id, staticKind);
        scopedFields[clonedField.id] = {
          id: clonedField.id,
          name: clonedField.name,
          type: staticKind,
          isPrimary: clonedField.isPrimary,
          width: clonedField.width,
          description: clonedField.description,
          config:
            staticKind === 'number' && clonedField.config?.precision !== undefined
              ? { precision: clonedField.config.precision }
              : undefined,
        };
        continue;
      }
    }

    scopedFields[clonedField.id] = clonedField;
  }

  const scopedFieldOrder = visibleFields.map((f) => f.id);
  const scopedPrimaryFieldId = visibleFieldsById.has(table.primaryFieldId)
    ? table.primaryFieldId
    : (scopedFieldOrder[0] ?? '');

  const scopedRecordOrder: string[] = [];
  const scopedRecords: Record<string, IBaseRecord> = {};

  for (const row of queryRes.rows) {
    const srcRec = row.record;
    const nextCells: Record<string, BaseCellValue> = {};

    for (const fid of scopedFieldOrder) {
      const staticKind = fieldsNeedingStaticSnapshot.get(fid);
      if (staticKind === 'number') {
        const v = row.values[fid];
        nextCells[fid] = typeof v === 'number' ? v : 0;
      } else if (staticKind === 'text') {
        nextCells[fid] = row.displayValues[fid] ?? '';
      } else if (srcRec.cells[fid] !== undefined) {
        nextCells[fid] = Tools.deepClone(srcRec.cells[fid]);
      }
    }

    scopedRecordOrder.push(srcRec.id);
    scopedRecords[srcRec.id] = {
      id: srcRec.id,
      cells: nextCells,
      createdTime: srcRec.createdTime,
      lastModifiedTime: srcRec.lastModifiedTime,
      ...(srcRec.createdBy ? { createdBy: srcRec.createdBy } : {}),
      ...(srcRec.lastModifiedBy ? { lastModifiedBy: srcRec.lastModifiedBy } : {}),
      ...(srcRec.autoNumber !== undefined ? { autoNumber: srcRec.autoNumber } : {}),
    };
  }

  // Prune any self-link IDs pointing to filtered-out records
  const keptRecSet = new Set(scopedRecordOrder);
  for (const fld of Object.values(scopedFields)) {
    if (fld.type === 'link' && fld.config?.linkedTableId === tableId) {
      for (const rec of Object.values(scopedRecords)) {
        const curIds = normalizeLinkIds(rec.cells[fld.id]);
        rec.cells[fld.id] = curIds.filter((id) => keptRecSet.has(id));
      }
    }
  }

  // Keep ONLY comments belonging to kept filtered records on the shared table
  const scopedComments: Record<string, IBaseRecordComment[]> = {};
  if (table.recordComments) {
    for (const [recId, commentList] of Object.entries(table.recordComments)) {
      if (!keptRecSet.has(recId) || !Array.isArray(commentList)) continue;
      const validComments = commentList
        .filter((c) => c.recordId === recId && (!c.tableId || c.tableId === tableId))
        .map((c) => Tools.deepClone(c));
      if (validComments.length > 0) {
        scopedComments[recId] = validComments;
      }
    }
  }

  // Sanitize view metadata so no stripped hiddenFieldIds or broken filters on converted/hidden fields leak
  const clonedView: IBaseView = Tools.deepClone(view);
  clonedView.hiddenFieldIds = [];
  if (clonedView.filters) {
    clonedView.filters = clonedView.filters.filter(
      (r) => visibleFieldsById.has(r.fieldId) && !fieldsNeedingStaticSnapshot.has(r.fieldId)
    );
  }
  if (clonedView.sorts) {
    clonedView.sorts = clonedView.sorts.filter((s) => visibleFieldsById.has(s.fieldId));
  }
  if (clonedView.groups) {
    clonedView.groups = clonedView.groups.filter((g) => visibleFieldsById.has(g.fieldId));
  }
  if (clonedView.colorRules) {
    clonedView.colorRules = clonedView.colorRules.filter((c) => visibleFieldsById.has(c.fieldId));
  }
  if (clonedView.summaryConfig) {
    clonedView.summaryConfig = Object.fromEntries(
      Object.entries(clonedView.summaryConfig).filter(([fid]) => visibleFieldsById.has(fid))
    );
  }
  if (clonedView.cardVisibleFieldIds) {
    clonedView.cardVisibleFieldIds = clonedView.cardVisibleFieldIds.filter((fid) =>
      visibleFieldsById.has(fid)
    );
  }
  if (clonedView.formConfig) {
    clonedView.formConfig = {
      ...clonedView.formConfig,
      fields: clonedView.formConfig.fields.filter((f) => visibleFieldsById.has(f.fieldId)),
      ...(clonedView.formConfig.fieldRules
        ? {
            fieldRules: Object.fromEntries(
              Object.entries(clonedView.formConfig.fieldRules).filter(([fid]) =>
                visibleFieldsById.has(fid)
              )
            ),
          }
        : {}),
    };
  }

  const scopedTable: IBaseTable = {
    id: table.id,
    name: table.name,
    ...(table.icon ? { icon: table.icon } : {}),
    ...(table.description ? { description: table.description } : {}),
    primaryFieldId: scopedPrimaryFieldId,
    fieldOrder: scopedFieldOrder,
    fields: scopedFields,
    recordOrder: scopedRecordOrder,
    records: scopedRecords,
    viewOrder: [clonedView.id],
    views: { [clonedView.id]: clonedView },
    activeViewId: clonedView.id,
    nextAutoNumber: scopedRecordOrder.length + 1,
    ...(Object.keys(scopedComments).length > 0 ? { recordComments: scopedComments } : {}),
  };

  return {
    schema: unitData.schema ?? UNIVER_BASE_SCHEMA,
    schemaVersion: unitData.schemaVersion ?? UNIVER_BASE_SCHEMA_VERSION,
    id: `shared_${meta.shareId}`,
    name: `${unitData.name} · ${clonedView.name}`,
    rev: 1,
    activeTableId: table.id,
    activeViewId: clonedView.id,
    workspaceMode: 'table',
    tableOrder: [table.id],
    tables: { [table.id]: scopedTable },
    dashboards: [],
    automations: [],
    automationLogs: [],
    queuedWebhooks: [],
    collaborators: [],
    accessRules: [],
    metadata: {
      sharedView: {
        id: meta.shareId,
        tableId: table.id,
        viewId: clonedView.id,
        readOnly: true,
        allowSubmitForm: meta.allowSubmitForm,
        allowExportCsv: meta.allowExportCsv,
        ...(meta.expiresAt ? { expiresAt: meta.expiresAt } : {}),
      },
    },
  };
}

/**
 * Creates a password-, domain-, and expiry-controlled read-only Base View / Form Share Bundle.
 * Hashes any password via pure-TS SHA-256 (never storing plaintext) and materializes a scoped
 * read-only `IBaseUnitData` containing ONLY the shared table's visible fields and filtered rows.
 */
export function createBaseSharedViewLink(
  unitData: IBaseUnitData,
  config: IBaseViewShareCreateInput,
  options?: { baseUrl?: string; createdAt?: string }
): IBaseSharedViewBundle {
  const shareId = config.id?.trim() || `shr_${generateRandomId(8)}`;
  const allowSubmitForm = Boolean(config.allowSubmitForm);
  const allowExportCsv = Boolean(config.allowExportCsv);
  const allowedEmailDomains = normalizeEmailDomainList(config.allowedEmailDomains);
  const createdAt = options?.createdAt ?? new Date().toISOString();
  const baseUrl = (options?.baseUrl ?? 'https://bases.univer.local').replace(/\/+$/, '');

  const hasPassword = Boolean(config.password && config.password.length > 0);
  const passwordSalt = hasPassword ? `bsalt_${shareId}` : undefined;
  const passwordHash =
    hasPassword && passwordSalt
      ? hashBaseSharePassword(config.password!, passwordSalt)
      : undefined;

  const scopedSnapshot = materializeScopedSharedViewUnit(unitData, config.tableId, config.viewId, {
    shareId,
    allowSubmitForm,
    allowExportCsv,
    expiresAt: config.expiresAt,
  });

  const sharedTable = scopedSnapshot.tables[config.tableId];
  const sharedView = sharedTable.views[config.viewId];

  return {
    id: shareId,
    shareId,
    url: `${baseUrl}/share/base/${encodeURIComponent(shareId)}?table=${encodeURIComponent(config.tableId)}&view=${encodeURIComponent(config.viewId)}`,
    unitId: unitData.id,
    unitName: unitData.name,
    tableId: config.tableId,
    viewId: config.viewId,
    viewType: sharedView.type,
    readOnly: true,
    allowSubmitForm,
    allowExportCsv,
    passwordProtected: hasPassword,
    ...(passwordSalt ? { passwordSalt } : {}),
    ...(passwordHash ? { passwordHash } : {}),
    ...(allowedEmailDomains ? { allowedEmailDomains } : {}),
    ...(config.expiresAt ? { expiresAt: config.expiresAt } : {}),
    createdAt,
    scopedSnapshot,
  };
}

/**
 * Verifies expiration, SHA-256 password hash, and viewer email domain allowlist on a
 * `IBaseSharedViewBundle`, and extracts a sanitized read-only `IBaseUnitData`.
 */
export function verifyAndExtractSharedBaseView(
  bundle: IBaseSharedViewBundle,
  credentials?: IBaseShareVerifyCredentials
): IBaseSharedViewAccessResult {
  if (
    !bundle ||
    !bundle.scopedSnapshot ||
    !bundle.tableId ||
    !bundle.viewId ||
    !bundle.scopedSnapshot.tables?.[bundle.tableId]
  ) {
    return {
      allowed: false,
      reason: 'INVALID_BUNDLE',
      message: '无效的分享视图数据包',
    };
  }

  // 1. Expiration check
  if (bundle.expiresAt) {
    const expiresMs = Date.parse(bundle.expiresAt);
    const nowRaw = credentials?.now;
    const nowMs =
      nowRaw instanceof Date
        ? nowRaw.getTime()
        : typeof nowRaw === 'number'
          ? nowRaw
          : typeof nowRaw === 'string'
            ? Date.parse(nowRaw)
            : Date.now();
    if (Number.isNaN(expiresMs) || Number.isNaN(nowMs) || nowMs > expiresMs) {
      return {
        allowed: false,
        reason: 'EXPIRED',
        message: '该分享视图链接已过期',
      };
    }
  }

  // 2. Password SHA-256 check
  if (bundle.passwordProtected || bundle.passwordHash) {
    const candidatePwd = credentials?.password;
    if (!candidatePwd) {
      return {
        allowed: false,
        reason: 'PASSWORD_REQUIRED',
        message: '访问该分享视图需要输入访问密码',
      };
    }
    if (!bundle.passwordHash) {
      return {
        allowed: false,
        reason: 'INVALID_BUNDLE',
        message: '分享视图密码摘要缺失',
      };
    }
    const salt = bundle.passwordSalt ?? `bsalt_${bundle.shareId || bundle.id}`;
    const candidateHash = hashBaseSharePassword(candidatePwd, salt);
    if (!constantTimeHexEquals(candidateHash, bundle.passwordHash)) {
      return {
        allowed: false,
        reason: 'INVALID_PASSWORD',
        message: '访问密码不正确',
      };
    }
  }

  // 3. Allowed email domains check
  const allowedDomains = normalizeEmailDomainList(bundle.allowedEmailDomains);
  if (allowedDomains && allowedDomains.length > 0) {
    const email = (credentials?.viewerEmail ?? credentials?.email ?? '').trim();
    const atIdx = email.lastIndexOf('@');
    if (!email || atIdx <= 0 || atIdx === email.length - 1) {
      return {
        allowed: false,
        reason: 'EMAIL_REQUIRED',
        message: '访问该分享视图需要提供企业邮箱身份',
      };
    }
    const viewerDomain = email.slice(atIdx + 1).trim().toLowerCase();
    if (!allowedDomains.includes(viewerDomain)) {
      return {
        allowed: false,
        reason: 'DOMAIN_NOT_ALLOWED',
        message: `邮箱域名 @${viewerDomain} 不在受信任的分享白名单内`,
      };
    }
  }

  // 4. Sanitize scoped read-only unit to guarantee zero leakage even if tampered
  const shareId = bundle.shareId || bundle.id;
  const allowSubmitForm = Boolean(bundle.allowSubmitForm);
  const allowExportCsv = Boolean(bundle.allowExportCsv);
  const rawTable = Tools.deepClone(bundle.scopedSnapshot.tables[bundle.tableId]);
  const rawView = rawTable.views[bundle.viewId];
  if (!rawView) {
    return {
      allowed: false,
      reason: 'INVALID_BUNDLE',
      message: '分享视图定义不存在',
    };
  }

  const hiddenIds = new Set<string>(rawView.hiddenFieldIds ?? []);
  for (const [fid, fld] of Object.entries(rawTable.fields)) {
    if (fld.hidden) hiddenIds.add(fid);
  }
  rawTable.fieldOrder = rawTable.fieldOrder.filter(
    (fid) => Boolean(rawTable.fields[fid]) && !hiddenIds.has(fid)
  );
  for (const hid of hiddenIds) {
    delete rawTable.fields[hid];
  }
  const allowedFieldSet = new Set(rawTable.fieldOrder);
  if (!allowedFieldSet.has(rawTable.primaryFieldId)) {
    rawTable.primaryFieldId = rawTable.fieldOrder[0] ?? '';
  }

  rawTable.recordOrder = rawTable.recordOrder.filter((rid) => Boolean(rawTable.records[rid]));
  const allowedRecordSet = new Set(rawTable.recordOrder);
  for (const rid of Object.keys(rawTable.records)) {
    if (!allowedRecordSet.has(rid)) {
      delete rawTable.records[rid];
      continue;
    }
    const rec = rawTable.records[rid];
    for (const cellFid of Object.keys(rec.cells)) {
      if (!allowedFieldSet.has(cellFid)) {
        delete rec.cells[cellFid];
      }
    }
  }

  if (rawTable.recordComments) {
    const cleanComments: Record<string, IBaseRecordComment[]> = {};
    for (const [rid, list] of Object.entries(rawTable.recordComments)) {
      if (!allowedRecordSet.has(rid) || !Array.isArray(list)) continue;
      const valid = list.filter(
        (c) => c.recordId === rid && (!c.tableId || c.tableId === bundle.tableId)
      );
      if (valid.length > 0) {
        cleanComments[rid] = valid;
      }
    }
    if (Object.keys(cleanComments).length > 0) {
      rawTable.recordComments = cleanComments;
    } else {
      delete rawTable.recordComments;
    }
  }

  rawView.hiddenFieldIds = [];
  rawTable.viewOrder = [bundle.viewId];
  rawTable.views = { [bundle.viewId]: rawView };
  rawTable.activeViewId = bundle.viewId;

  const extracted: IBaseUnitData = {
    schema: bundle.scopedSnapshot.schema ?? UNIVER_BASE_SCHEMA,
    schemaVersion: bundle.scopedSnapshot.schemaVersion ?? UNIVER_BASE_SCHEMA_VERSION,
    id: bundle.scopedSnapshot.id || `shared_${shareId}`,
    name: bundle.scopedSnapshot.name,
    rev: 1,
    activeTableId: bundle.tableId,
    activeViewId: bundle.viewId,
    workspaceMode: 'table',
    tableOrder: [bundle.tableId],
    tables: { [bundle.tableId]: rawTable },
    dashboards: [],
    automations: [],
    automationLogs: [],
    queuedWebhooks: [],
    collaborators: [],
    accessRules: [],
    metadata: {
      sharedView: {
        id: shareId,
        tableId: bundle.tableId,
        viewId: bundle.viewId,
        readOnly: true,
        allowSubmitForm,
        allowExportCsv,
        ...(bundle.expiresAt ? { expiresAt: bundle.expiresAt } : {}),
      },
    },
  };

  return {
    allowed: true,
    unitData: extracted,
    capabilities: {
      readOnly: true,
      allowSubmitForm,
      allowExportCsv,
    },
  };
}
