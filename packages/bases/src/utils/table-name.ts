export const BASE_TABLE_NAME_MAX_LENGTH = 31;
export const BASE_TABLE_NAME_FORBIDDEN_CHARS_REGEX = /[:\\/?*[\]]/;

export const BASE_TABLE_NAME_REQUIREMENTS =
  "Base table display names must contain 1-31 characters, must not start or end with an apostrophe ('), must not contain : \\ / ? * [ ], and must be unique within the Base (case-insensitive).";

export type BaseTableNameErrorCode =
  | 'empty'
  | 'tooLong'
  | 'leadingOrTrailingApostrophe'
  | 'forbiddenCharacters'
  | 'duplicate';

export interface IBaseTableNameValidationResult {
  valid: boolean;
  code?: BaseTableNameErrorCode;
  reason?: string;
  requirements: string;
}

export function validateBaseTableName(
  name: string,
  existingNames?: Iterable<string>,
  options?: { currentName?: string }
): IBaseTableNameValidationResult {
  if (typeof name !== 'string' || name.length === 0 || name.trim().length === 0) {
    return {
      valid: false,
      code: 'empty',
      reason: 'Table name must not be empty.',
      requirements: BASE_TABLE_NAME_REQUIREMENTS,
    };
  }

  if (name.length > BASE_TABLE_NAME_MAX_LENGTH) {
    return {
      valid: false,
      code: 'tooLong',
      reason: `Table name "${name}" has ${name.length} characters, exceeding the 31-character limit.`,
      requirements: BASE_TABLE_NAME_REQUIREMENTS,
    };
  }

  if (name.startsWith("'") || name.endsWith("'")) {
    return {
      valid: false,
      code: 'leadingOrTrailingApostrophe',
      reason: `Table name "${name}" must not start or end with an apostrophe (').`,
      requirements: BASE_TABLE_NAME_REQUIREMENTS,
    };
  }

  if (BASE_TABLE_NAME_FORBIDDEN_CHARS_REGEX.test(name)) {
    return {
      valid: false,
      code: 'forbiddenCharacters',
      reason: `Table name "${name}" contains one or more forbidden worksheet characters (: \\ / ? * [ ]).`,
      requirements: BASE_TABLE_NAME_REQUIREMENTS,
    };
  }

  if (existingNames) {
    const candidateLower = name.toLowerCase();
    const currentLower = options?.currentName?.toLowerCase();
    for (const existing of existingNames) {
      const existingLower = existing.toLowerCase();
      if (currentLower !== undefined && existingLower === currentLower) {
        continue;
      }
      if (existingLower === candidateLower) {
        return {
          valid: false,
          code: 'duplicate',
          reason: `A table named "${existing}" already exists in this Base (case-insensitive).`,
          requirements: BASE_TABLE_NAME_REQUIREMENTS,
        };
      }
    }
  }

  return {
    valid: true,
    requirements: BASE_TABLE_NAME_REQUIREMENTS,
  };
}

export function assertValidBaseTableName(
  name: string,
  existingNames?: Iterable<string>,
  options?: { currentName?: string }
): string {
  const check = validateBaseTableName(name, existingNames, options);
  if (!check.valid) {
    throw new Error(`[UniverBases] Invalid table name: ${check.reason} ${check.requirements}`);
  }
  return name;
}

export function createUniqueBaseTableName(
  baseName: string,
  existingNames: Iterable<string> = []
): string {
  const existingSet = new Set<string>();
  for (const existing of existingNames) {
    existingSet.add(existing.toLowerCase());
  }

  let sanitized = (baseName || 'Table')
    .replace(/[:\\/?*[\]]/g, '_')
    .replace(/^'+|'+$/g, '')
    .trim();
  if (!sanitized) {
    sanitized = 'Table';
  }
  if (sanitized.length > BASE_TABLE_NAME_MAX_LENGTH) {
    sanitized = sanitized.slice(0, BASE_TABLE_NAME_MAX_LENGTH).replace(/'+$/g, '').trim() || 'Table';
  }

  if (!existingSet.has(sanitized.toLowerCase())) {
    return sanitized;
  }

  let suffixNum = 2;
  while (suffixNum < 10000) {
    const suffix = ` ${suffixNum}`;
    const maxStem = BASE_TABLE_NAME_MAX_LENGTH - suffix.length;
    const stem = sanitized.slice(0, Math.max(1, maxStem)).replace(/'+$/g, '');
    const candidate = `${stem}${suffix}`;
    if (!existingSet.has(candidate.toLowerCase())) {
      return candidate;
    }
    suffixNum++;
  }

  return `${sanitized.slice(0, 24)}_${Date.now() % 100000}`;
}
