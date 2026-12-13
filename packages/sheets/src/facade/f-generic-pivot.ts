import { generateRandomId, Tools } from '@univerjs/core';
import {
  colIndexToLetter,
  evaluatePivotCalculatedFormula,
  type ISheetPivotCalculatedField,
  parseFlexibleSheetDate,
  PivotDataFieldDataTypeEnum,
  PivotFilterOperatorEnum,
  PivotFilterTypeEnum,
  PivotLayoutTypeEnum,
  type PivotShowAsTypeEnum,
  PivotSubtotalTypeEnum,
  PivotTableFiledAreaEnum,
} from '@yudaocode/univer-sheets';

export interface ICustomDataFieldInput {
  id?: string;
  name: string;
  formula: string;
  numberFormat?: string;
  description?: string;
}

export interface ICustomDataFieldConfig extends ICustomDataFieldInput {
  id: string;
}

export class CustomDataFieldManager {
  private _fields: ICustomDataFieldConfig[] = [];
  private readonly _onChange?: (fields: ICustomDataFieldConfig[]) => void;

  constructor(
    initialFields?: ReadonlyArray<ICustomDataFieldInput | ISheetPivotCalculatedField>,
    onChange?: (fields: ICustomDataFieldConfig[]) => void
  ) {
    this._onChange = onChange;
    if (Array.isArray(initialFields)) {
      for (const item of initialFields) {
        if (item?.name && item?.formula !== undefined) {
          const inp = item as ICustomDataFieldInput;
          this._fields.push({
            id: inp.id?.trim() || `custom_field_${generateRandomId(6)}`,
            name: String(inp.name).trim(),
            formula: String(inp.formula).trim(),
            ...(inp.numberFormat ? { numberFormat: inp.numberFormat } : {}),
            ...(inp.description ? { description: inp.description } : {}),
          });
        }
      }
    }
  }

  private _notify(): void {
    this._onChange?.(this.getCustomDataFields());
  }

  addCustomDataField(
    fieldOrName: string | ICustomDataFieldInput,
    maybeFormula?: string,
    maybeOptions?: Omit<ICustomDataFieldInput, 'name' | 'formula'>
  ): ICustomDataFieldConfig {
    const rawInput: ICustomDataFieldInput =
      typeof fieldOrName === 'string'
        ? {
            name: fieldOrName,
            formula: String(maybeFormula ?? ''),
            ...(maybeOptions ?? {}),
          }
        : fieldOrName;
    const cleanName = String(rawInput?.name ?? '').trim();
    const cleanFormula = String(rawInput?.formula ?? '').trim();
    if (!cleanName) {
      throw new Error('Custom data field name is required.');
    }
    const existingIdx = this._fields.findIndex(
      (f) =>
        (rawInput.id && f.id === rawInput.id) ||
        f.name.toLowerCase() === cleanName.toLowerCase()
    );
    const entry: ICustomDataFieldConfig = {
      id:
        rawInput.id?.trim() ||
        (existingIdx >= 0 ? this._fields[existingIdx].id : `custom_field_${generateRandomId(6)}`),
      name: cleanName,
      formula: cleanFormula,
      ...(rawInput.numberFormat ? { numberFormat: rawInput.numberFormat } : {}),
      ...(rawInput.description ? { description: rawInput.description } : {}),
    };
    if (existingIdx >= 0) {
      this._fields[existingIdx] = entry;
    } else {
      this._fields.push(entry);
    }
    this._notify();
    return Tools.deepClone(entry);
  }

  updateCustomDataField(
    idOrName: string,
    patch: Partial<ICustomDataFieldInput> | string
  ): boolean {
    const key = String(idOrName ?? '').trim().toLowerCase();
    const idx = this._fields.findIndex(
      (f) => f.id.toLowerCase() === key || f.name.toLowerCase() === key
    );
    if (idx < 0) return false;
    const prev = this._fields[idx];
    const patchObj: Partial<ICustomDataFieldInput> =
      typeof patch === 'string' ? { formula: patch } : patch;
    this._fields[idx] = {
      ...prev,
      ...(patchObj.name !== undefined ? { name: String(patchObj.name).trim() } : {}),
      ...(patchObj.formula !== undefined ? { formula: String(patchObj.formula).trim() } : {}),
      ...(patchObj.numberFormat !== undefined ? { numberFormat: patchObj.numberFormat } : {}),
      ...(patchObj.description !== undefined ? { description: patchObj.description } : {}),
    };
    this._notify();
    return true;
  }

  removeCustomDataField(idOrName: string): boolean {
    const key = String(idOrName ?? '').trim().toLowerCase();
    const before = this._fields.length;
    this._fields = this._fields.filter(
      (f) => f.id.toLowerCase() !== key && f.name.toLowerCase() !== key
    );
    if (this._fields.length !== before) {
      this._notify();
      return true;
    }
    return false;
  }

  getCustomDataField(idOrName: string): ICustomDataFieldConfig | undefined {
    const key = String(idOrName ?? '').trim().toLowerCase();
    const hit = this._fields.find(
      (f) => f.id.toLowerCase() === key || f.name.toLowerCase() === key
    );
    return hit ? Tools.deepClone(hit) : undefined;
  }

  getCustomDataFields(): ICustomDataFieldConfig[] {
    return Tools.deepClone(this._fields);
  }

  toCalculatedFields(): ISheetPivotCalculatedField[] {
    return this._fields.map((f) => ({
      name: f.name,
      formula: f.formula,
      ...(f.numberFormat ? { numberFormat: f.numberFormat } : {}),
    }));
  }

  clear(): void {
    if (this._fields.length === 0) return;
    this._fields = [];
    this._notify();
  }
}

export function resolveCustomDataFieldManager(
  input?: CustomDataFieldManager | ReadonlyArray<ICustomDataFieldInput | ISheetPivotCalculatedField> | unknown
): CustomDataFieldManager {
  if (input instanceof CustomDataFieldManager) {
    return input;
  }
  if (Array.isArray(input)) {
    return new CustomDataFieldManager(input as ReadonlyArray<ICustomDataFieldInput>);
  }
  if (input && typeof input === 'object') {
    const anyMgr = input as {
      getCustomDataFields?: () => ICustomDataFieldInput[];
      toCalculatedFields?: () => ISheetPivotCalculatedField[];
    };
    if (typeof anyMgr.getCustomDataFields === 'function') {
      return new CustomDataFieldManager(anyMgr.getCustomDataFields());
    }
    if (typeof anyMgr.toCalculatedFields === 'function') {
      return new CustomDataFieldManager(anyMgr.toCalculatedFields());
    }
  }
  return new CustomDataFieldManager();
}

export type IDataFieldDataArray = Array<Array<unknown>>;

export interface IFGenericPivotFilterOptions {
  type?: PivotFilterTypeEnum | string;
  operator?: PivotFilterOperatorEnum | string;
  expected?: unknown;
  expectedEnd?: unknown;
  items?: unknown[];
}

export interface IPivotTableValueOptions {
  subtotal?: PivotSubtotalTypeEnum | string;
  name?: string;
  showDataAs?: {
    type: PivotShowAsTypeEnum | string;
    baseField?: string;
    baseItem?: string;
  };
}

export interface IPivotTableCubeConfig {
  showRowGrandTotal?: boolean;
  showColumnGrandTotal?: boolean;
  showRowSubTotal?: boolean;
  showColumnSubTotal?: boolean;
}

export interface IPivotGenericFieldInstance {
  id: string;
  sourceFieldIndex: number;
  name: string;
  displayName: string;
  area: PivotTableFiledAreaEnum;
  subtotal?: PivotSubtotalTypeEnum | string;
  filter?: IFGenericPivotFilterOptions;
  showDataAs?: IPivotTableValueOptions['showDataAs'];
  rename: (nextName: string) => void;
  setSubtotalType: (subtotal: PivotSubtotalTypeEnum | string) => void;
}

export interface IDimensionInfo {
  row: string[];
  column: string[];
  value: string[];
  filter: string[];
}

function normalizePivotArea(area: PivotTableFiledAreaEnum | string | number): PivotTableFiledAreaEnum {
  if (area === PivotTableFiledAreaEnum.Column || area === 'column' || area === 'Column' || area === 1) {
    return PivotTableFiledAreaEnum.Column;
  }
  if (area === PivotTableFiledAreaEnum.Row || area === 'row' || area === 'Row' || area === 2) {
    return PivotTableFiledAreaEnum.Row;
  }
  if (area === PivotTableFiledAreaEnum.Value || area === 'value' || area === 'Value' || area === 3) {
    return PivotTableFiledAreaEnum.Value;
  }
  if (area === PivotTableFiledAreaEnum.Filter || area === 'filter' || area === 'Filter' || area === 4) {
    return PivotTableFiledAreaEnum.Filter;
  }
  return PivotTableFiledAreaEnum.Hidden;
}

function evaluateGenericFilterPredicate(cellVal: unknown, filter: IFGenericPivotFilterOptions): boolean {
  if (filter.type === PivotFilterTypeEnum.ManualFilter || Array.isArray(filter.items)) {
    const allowed = new Set((filter.items ?? []).map((x) => String(x ?? '')));
    return allowed.has(String(cellVal ?? ''));
  }
  const op = filter.operator;
  if (!op) return true;

  const numVal = typeof cellVal === 'number' ? cellVal : Number(cellVal);
  const expNum = typeof filter.expected === 'number' ? filter.expected : Number(filter.expected);
  const expEndNum =
    typeof filter.expectedEnd === 'number' ? filter.expectedEnd : Number(filter.expectedEnd);
  const strVal = String(cellVal ?? '');
  const expStr = String(filter.expected ?? '');

  switch (op) {
    case PivotFilterOperatorEnum.valueEqual:
      return !Number.isNaN(numVal) && !Number.isNaN(expNum) ? numVal === expNum : strVal === expStr;
    case PivotFilterOperatorEnum.valueNotEqual:
      return !Number.isNaN(numVal) && !Number.isNaN(expNum) ? numVal !== expNum : strVal !== expStr;
    case PivotFilterOperatorEnum.valueGreaterThan:
      return !Number.isNaN(numVal) && !Number.isNaN(expNum) && numVal > expNum;
    case PivotFilterOperatorEnum.valueGreaterThanOrEqual:
      return !Number.isNaN(numVal) && !Number.isNaN(expNum) && numVal >= expNum;
    case PivotFilterOperatorEnum.valueLessThan:
      return !Number.isNaN(numVal) && !Number.isNaN(expNum) && numVal < expNum;
    case PivotFilterOperatorEnum.valueLessThanOrEqual:
      return !Number.isNaN(numVal) && !Number.isNaN(expNum) && numVal <= expNum;
    case PivotFilterOperatorEnum.valueBetween:
      return (
        !Number.isNaN(numVal) &&
        !Number.isNaN(expNum) &&
        !Number.isNaN(expEndNum) &&
        numVal >= expNum &&
        numVal <= expEndNum
      );
    case PivotFilterOperatorEnum.valueNotBetween:
      return (
        !Number.isNaN(numVal) &&
        !Number.isNaN(expNum) &&
        !Number.isNaN(expEndNum) &&
        (numVal < expNum || numVal > expEndNum)
      );
    case PivotFilterOperatorEnum.captionEqual:
      return strVal === expStr;
    case PivotFilterOperatorEnum.captionNotEqual:
      return strVal !== expStr;
    case PivotFilterOperatorEnum.captionContains:
      return strVal.includes(expStr);
    case PivotFilterOperatorEnum.captionNotContains:
      return !strVal.includes(expStr);
    case PivotFilterOperatorEnum.captionBeginsWith:
      return strVal.startsWith(expStr);
    case PivotFilterOperatorEnum.captionEndsWith:
      return strVal.endsWith(expStr);
    default:
      return true;
  }
}

export function computePivotSubtotal(
  values: unknown[],
  subtotal: PivotSubtotalTypeEnum | string = PivotSubtotalTypeEnum.sum
): number {
  const nonEmpty = values.filter((v) => v !== undefined && v !== null && v !== '');
  const nums = nonEmpty
    .map((v) => (typeof v === 'number' ? v : Number(v)))
    .filter((n) => Number.isFinite(n));

  const mode = String(subtotal).toLowerCase();
  if (mode === 'count') return nonEmpty.length;
  if (mode === 'countnums' || mode === 'counta') return nums.length;
  if (nums.length === 0) return 0;

  if (mode === 'average' || mode === 'avg') {
    return nums.reduce((a, b) => a + b, 0) / nums.length;
  }
  if (mode === 'max') return Math.max(...nums);
  if (mode === 'min') return Math.min(...nums);
  if (mode === 'product') return nums.reduce((a, b) => a * b, 1);
  if (mode === 'varp' || mode === 'stdevp' || mode === 'var' || mode === 'stdev') {
    const isPop = mode === 'varp' || mode === 'stdevp';
    if (!isPop && nums.length <= 1) return 0;
    const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
    const sqSum = nums.reduce((acc, v) => acc + (v - mean) ** 2, 0);
    const variance = sqSum / (isPop ? nums.length : nums.length - 1);
    return mode.startsWith('stdev') ? Math.sqrt(variance) : variance;
  }
  return nums.reduce((a, b) => a + b, 0);
}

export class FGenericPivotTable {
  private readonly _sourceData: IDataFieldDataArray;
  private readonly _customDataFieldManager: CustomDataFieldManager;
  private _layout: PivotLayoutTypeEnum = PivotLayoutTypeEnum.tabular;
  private _options: Record<string, unknown> = {};
  private _rowFields: IPivotGenericFieldInstance[] = [];
  private _colFields: IPivotGenericFieldInstance[] = [];
  private _valFields: IPivotGenericFieldInstance[] = [];
  private _filterFields: IPivotGenericFieldInstance[] = [];
  private _disposed = false;

  constructor(
    sourceData: IDataFieldDataArray,
    customDataFieldManager?:
      | CustomDataFieldManager
      | ReadonlyArray<ICustomDataFieldInput | ISheetPivotCalculatedField>
      | unknown
  ) {
    this._sourceData = sourceData;
    this._customDataFieldManager = resolveCustomDataFieldManager(customDataFieldManager);
  }

  getCustomDataFieldManager(): CustomDataFieldManager {
    return this._customDataFieldManager;
  }

  private _findColumnIndexByName(name: string): number {
    const header = this._sourceData[0] ?? [];
    const exact = header.findIndex((h) => String(h ?? '') === name);
    if (exact >= 0) return exact;
    const lower = name.trim().toLowerCase();
    return header.findIndex((h) => String(h ?? '').trim().toLowerCase() === lower);
  }

  private _createFieldHandle(
    name: string,
    colIndex: number,
    area: PivotTableFiledAreaEnum,
    extra?: Partial<IPivotGenericFieldInstance>
  ): IPivotGenericFieldInstance {
    const field: IPivotGenericFieldInstance = {
      id: `gf_${area}_${colIndex}_${this._rowFields.length + this._colFields.length + this._valFields.length + this._filterFields.length + 1}`,
      sourceFieldIndex: colIndex,
      name,
      displayName: extra?.displayName ?? name,
      area,
      ...(extra?.subtotal ? { subtotal: extra.subtotal } : {}),
      ...(extra?.filter ? { filter: Tools.deepClone(extra.filter) } : {}),
      ...(extra?.showDataAs ? { showDataAs: Tools.deepClone(extra.showDataAs) } : {}),
      rename: (nextName: string) => {
        field.displayName = nextName;
      },
      setSubtotalType: (subtotal: PivotSubtotalTypeEnum | string) => {
        field.subtotal = subtotal;
      },
    };
    return field;
  }

  addFieldWithName(
    name: string,
    area: PivotTableFiledAreaEnum | number | string
  ): IPivotGenericFieldInstance {
    const colIdx = Math.max(0, this._findColumnIndexByName(name));
    const normArea = normalizePivotArea(area);
    const handle = this._createFieldHandle(
      name,
      colIdx,
      normArea,
      normArea === PivotTableFiledAreaEnum.Value
        ? { subtotal: PivotSubtotalTypeEnum.sum }
        : undefined
    );
    if (normArea === PivotTableFiledAreaEnum.Row) {
      this._rowFields.push(handle);
    } else if (normArea === PivotTableFiledAreaEnum.Column) {
      this._colFields.push(handle);
    } else if (normArea === PivotTableFiledAreaEnum.Value) {
      this._valFields.push(handle);
    } else if (normArea === PivotTableFiledAreaEnum.Filter) {
      this._filterFields.push(handle);
    }
    return handle;
  }

  addFilterFieldWithName(
    name: string,
    options: IFGenericPivotFilterOptions
  ): IPivotGenericFieldInstance {
    const colIdx = Math.max(0, this._findColumnIndexByName(name));
    const handle = this._createFieldHandle(name, colIdx, PivotTableFiledAreaEnum.Filter, {
      filter: options,
    });
    this._filterFields.push(handle);
    return handle;
  }

  addValueFieldWithName(
    name: string,
    options?: IPivotTableValueOptions
  ): IPivotGenericFieldInstance {
    const colIdx = Math.max(0, this._findColumnIndexByName(name));
    const handle = this._createFieldHandle(name, colIdx, PivotTableFiledAreaEnum.Value, {
      subtotal: options?.subtotal ?? PivotSubtotalTypeEnum.sum,
      displayName: options?.name ?? name,
      showDataAs: options?.showDataAs,
    });
    this._valFields.push(handle);
    return handle;
  }

  getDimensionInfo(): IDimensionInfo | undefined {
    if (
      this._disposed ||
      (this._rowFields.length === 0 &&
        this._colFields.length === 0 &&
        this._valFields.length === 0 &&
        this._filterFields.length === 0)
    ) {
      return undefined;
    }
    return {
      row: this._rowFields.map((f) => f.displayName),
      column: this._colFields.map((f) => f.displayName),
      value: this._valFields.map((f) => f.displayName),
      filter: this._filterFields.map((f) => f.displayName),
    };
  }

  getFieldDataTypeByColumnIndex(index: number): PivotDataFieldDataTypeEnum | undefined {
    const header = this._sourceData[0];
    if (!header || index < 0 || index >= header.length) return undefined;
    let hasNum = false;
    let hasBool = false;
    let hasDate = false;
    let hasText = false;
    let nonBlank = 0;

    for (let r = 1; r < this._sourceData.length; r++) {
      const v = this._sourceData[r]?.[index];
      if (v === undefined || v === null || v === '') continue;
      nonBlank++;
      if (typeof v === 'number' && Number.isFinite(v)) {
        hasNum = true;
      } else if (typeof v === 'boolean') {
        hasBool = true;
      } else if (typeof v === 'string') {
        if (parseFlexibleSheetDate(v)) {
          hasDate = true;
        } else {
          hasText = true;
        }
      } else {
        hasText = true;
      }
    }

    if (nonBlank === 0) return PivotDataFieldDataTypeEnum.blank;
    const distinctKinds = [hasNum, hasBool, hasDate, hasText].filter(Boolean).length;
    if (distinctKinds > 1) return PivotDataFieldDataTypeEnum.text;
    if (hasNum) return PivotDataFieldDataTypeEnum.number;
    if (hasBool) return PivotDataFieldDataTypeEnum.boolean;
    if (hasDate) return PivotDataFieldDataTypeEnum.date;
    return PivotDataFieldDataTypeEnum.text;
  }

  getFieldDataTypeByFieldName(name: string): PivotDataFieldDataTypeEnum | undefined {
    const idx = this._findColumnIndexByName(name);
    if (idx < 0) return undefined;
    return this.getFieldDataTypeByColumnIndex(idx);
  }

  getLayout(): PivotLayoutTypeEnum {
    return this._layout;
  }

  setLayout(layout: PivotLayoutTypeEnum): void {
    this._layout = layout;
  }

  setOptions(options: Record<string, unknown>): void {
    this._options = { ...this._options, ...Tools.deepClone(options) };
  }

  getNameWithColumnIndex(index: number): string {
    return String(this._sourceData[0]?.[index] ?? '');
  }

  getPivotSourceData(): IDataFieldDataArray {
    return this._sourceData;
  }

  removeFieldWithName(name: string): void {
    const match = (f: IPivotGenericFieldInstance) => f.name !== name && f.displayName !== name;
    this._rowFields = this._rowFields.filter(match);
    this._colFields = this._colFields.filter(match);
    this._valFields = this._valFields.filter(match);
    this._filterFields = this._filterFields.filter(match);
  }

  resetDimension(area: PivotTableFiledAreaEnum): void {
    const norm = normalizePivotArea(area);
    if (norm === PivotTableFiledAreaEnum.Row) this._rowFields = [];
    else if (norm === PivotTableFiledAreaEnum.Column) this._colFields = [];
    else if (norm === PivotTableFiledAreaEnum.Value) this._valFields = [];
    else if (norm === PivotTableFiledAreaEnum.Filter) this._filterFields = [];
  }

  reset(): void {
    this._rowFields = [];
    this._colFields = [];
    this._valFields = [];
    this._filterFields = [];
  }

  remove(): void {
    this.reset();
    this._disposed = true;
  }

  getResultByCalculate(config: IPivotTableCubeConfig = {}): {
    dataArr: unknown[][];
    dataArrWithSplit: unknown[][][];
  } {
    if (this._disposed || this._sourceData.length <= 1) {
      return { dataArr: [], dataArrWithSplit: [] };
    }

    const filteredRows = this._sourceData.slice(1).filter((row) =>
      this._filterFields.every((ff) =>
        ff.filter ? evaluateGenericFilterPredicate(row[ff.sourceFieldIndex], ff.filter) : true
      )
    );

    const customFields = this._customDataFieldManager.getCustomDataFields();
    const findCustomField = (fieldOrName: string): ICustomDataFieldConfig | undefined => {
      const key = fieldOrName.trim().toLowerCase();
      return customFields.find(
        (cf) => cf.id.toLowerCase() === key || cf.name.toLowerCase() === key
      );
    };

    const explicitCustomIds = new Set<string>();
    for (const vf of this._valFields) {
      const matched = findCustomField(vf.name) ?? findCustomField(vf.displayName);
      if (matched) explicitCustomIds.add(matched.id);
    }

    const autoCustomHandles: IPivotGenericFieldInstance[] = customFields
      .filter((cf) => !explicitCustomIds.has(cf.id))
      .map((cf, idx) => ({
        id: cf.id,
        sourceFieldIndex: -1 - idx,
        name: cf.name,
        displayName: cf.name,
        area: PivotTableFiledAreaEnum.Value,
        subtotal: PivotSubtotalTypeEnum.sum,
        rename: () => {},
        setSubtotalType: () => {},
      }));

    const valFields: IPivotGenericFieldInstance[] = [...this._valFields, ...autoCustomHandles];

    const headerNames = this._sourceData[0] ?? [];
    const buildGroupFieldSums = (subsetRows: unknown[][]): Map<string, number> => {
      const sums = new Map<string, number>();
      for (let c = 0; c < headerNames.length; c++) {
        const sum = computePivotSubtotal(
          subsetRows.map((r) => r[c]),
          PivotSubtotalTypeEnum.sum
        );
        const hKey = String(headerNames[c] ?? '').trim().toLowerCase();
        if (hKey) sums.set(hKey, sum);
        sums.set(`col_${c}`, sum);
        sums.set(colIndexToLetter(c).toLowerCase(), sum);
      }
      for (const cf of customFields) {
        const val = evaluatePivotCalculatedFormula(cf.formula, sums);
        sums.set(cf.name.trim().toLowerCase(), val);
        sums.set(cf.id.toLowerCase(), val);
      }
      return sums;
    };

    const evaluateValueFieldForRows = (
      vf: IPivotGenericFieldInstance,
      subsetRows: unknown[][],
      cachedSums?: Map<string, number>
    ): number => {
      const cf = findCustomField(vf.name) ?? findCustomField(vf.displayName);
      if (cf) {
        const sums = cachedSums ?? buildGroupFieldSums(subsetRows);
        return sums.get(cf.id.toLowerCase()) ?? evaluatePivotCalculatedFormula(cf.formula, sums);
      }
      const vals = subsetRows.map((r) => r[vf.sourceFieldIndex]);
      return computePivotSubtotal(vals, vf.subtotal);
    };

    // Collect ordered unique row keys and column keys
    const rowKeys: string[][] = [];
    const seenRowKeys = new Set<string>();
    const colKeys: string[][] = [];
    const seenColKeys = new Set<string>();

    for (const row of filteredRows) {
      if (this._rowFields.length > 0) {
        const rkParts = this._rowFields.map((rf) => String(row[rf.sourceFieldIndex] ?? ''));
        const rkToken = rkParts.join('\u0000');
        if (!seenRowKeys.has(rkToken)) {
          seenRowKeys.add(rkToken);
          rowKeys.push(rkParts);
        }
      }
      if (this._colFields.length > 0) {
        const ckParts = this._colFields.map((cf) => String(row[cf.sourceFieldIndex] ?? ''));
        const ckToken = ckParts.join('\u0000');
        if (!seenColKeys.has(ckToken)) {
          seenColKeys.add(ckToken);
          colKeys.push(ckParts);
        }
      }
    }

    if (this._rowFields.length === 0) {
      rowKeys.push([]);
    }
    if (this._colFields.length === 0) {
      colKeys.push([]);
    }

    const headerRow: unknown[] = [
      ...this._rowFields.map((rf) => rf.displayName),
    ];
    for (const ck of colKeys) {
      const colPrefix = ck.join(' / ');
      if (valFields.length === 0) {
        if (colPrefix) headerRow.push(colPrefix);
      } else {
        for (const vf of valFields) {
          headerRow.push(colPrefix ? `${colPrefix} - ${vf.displayName}` : vf.displayName);
        }
      }
    }
    if (config.showColumnGrandTotal && this._colFields.length > 0 && valFields.length > 0) {
      for (const vf of valFields) {
        headerRow.push(`Grand Total - ${vf.displayName}`);
      }
    }

    const bodyRows: unknown[][] = [];
    for (const rk of rowKeys) {
      const matchingRowSubset = filteredRows.filter((row) =>
        this._rowFields.every((rf, idx) => String(row[rf.sourceFieldIndex] ?? '') === rk[idx])
      );
      const outRow: unknown[] = [...rk];

      for (const ck of colKeys) {
        const cellRows = matchingRowSubset.filter((row) =>
          this._colFields.every((cf, idx) => String(row[cf.sourceFieldIndex] ?? '') === ck[idx])
        );
        const cellSums = customFields.length > 0 ? buildGroupFieldSums(cellRows) : undefined;
        for (const vf of valFields) {
          outRow.push(evaluateValueFieldForRows(vf, cellRows, cellSums));
        }
      }

      if (config.showColumnGrandTotal && this._colFields.length > 0 && valFields.length > 0) {
        const rowSums =
          customFields.length > 0 ? buildGroupFieldSums(matchingRowSubset) : undefined;
        for (const vf of valFields) {
          outRow.push(evaluateValueFieldForRows(vf, matchingRowSubset, rowSums));
        }
      }
      bodyRows.push(outRow);
    }

    if (config.showRowGrandTotal && this._rowFields.length > 0 && valFields.length > 0) {
      const grandRow: unknown[] = this._rowFields.map((_, idx) => (idx === 0 ? 'Grand Total' : ''));
      for (const ck of colKeys) {
        const colRows = filteredRows.filter((row) =>
          this._colFields.every((cf, idx) => String(row[cf.sourceFieldIndex] ?? '') === ck[idx])
        );
        const colSums = customFields.length > 0 ? buildGroupFieldSums(colRows) : undefined;
        for (const vf of valFields) {
          grandRow.push(evaluateValueFieldForRows(vf, colRows, colSums));
        }
      }
      if (config.showColumnGrandTotal && this._colFields.length > 0) {
        const totalSums = customFields.length > 0 ? buildGroupFieldSums(filteredRows) : undefined;
        for (const vf of valFields) {
          grandRow.push(evaluateValueFieldForRows(vf, filteredRows, totalSums));
        }
      }
      bodyRows.push(grandRow);
    }

    const dataArr: unknown[][] = headerRow.length > 0 ? [headerRow, ...bodyRows] : bodyRows;
    return {
      dataArr,
      dataArrWithSplit: [headerRow.length > 0 ? [headerRow] : [], bodyRows],
    };
  }
}
