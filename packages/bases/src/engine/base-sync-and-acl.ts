import { generateRandomId, Tools } from '@univerjs/core';
import {
  type BaseCellValue,
  type BaseFilterConjunction,
  type IBaseField,
  type IBaseFilterRule,
  type IBaseRecord,
  type IBaseRowAccessRule,
  type IBaseSyncMapping,
  type IBaseTable,
  type IBaseUnitData,
  isComputedBaseField,
} from '../types/base-data';
import {
  formatBaseCellValue,
  isCellValueEmpty,
  normalizeLinkIds,
  resolveBaseCellValue,
} from './base-formula-engine';
import { matchesBaseFilterRule } from './base-query-engine';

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
