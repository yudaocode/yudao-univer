export const UnitActionEnum = {
  View: 'view',
  Edit: 'edit',
  Copy: 'copy',
  Comment: 'comment',
  Print: 'print',
  Export: 'export',
} as const;

export type UnitAction = (typeof UnitActionEnum)[keyof typeof UnitActionEnum];

export type ShareFallbackRoleOnExpire = 'none' | 'viewer';

export type UnitCollaboratorRole = 'owner' | 'editor' | 'commenter' | 'viewer' | 'none';

export type UnitActionPolicyRule =
  | boolean
  | string[]
  | {
      allowed?: boolean;
      allowedRoles?: string[];
      allowedUserIds?: string[];
      deniedUserIds?: string[];
    };

export interface IUnitWatermarkPolicy {
  enforceOnView?: boolean;
  enforceOnExport?: boolean;
  enforceOnPrint?: boolean;
  template?: string;
}

export interface IUnitShareGrant {
  id?: string;
  /** Specific collaborator `userId`, or `'*'` / `undefined` for link-level share grants */
  userId?: string;
  role: Exclude<UnitCollaboratorRole, 'none'> | string;
  expiresAt?: string | number;
  fallbackRoleOnExpire?: ShareFallbackRoleOnExpire;
  canView?: boolean;
  canEdit?: boolean;
  canComment?: boolean;
  canCopy?: boolean;
  canPrint?: boolean;
  canExport?: boolean;
  requirePassword?: boolean;
  password?: string;
  passwordVerifier?: (password: string, context: { unitId: string; userId: string }) => boolean;
}

export interface IUnitPermissionPolicy {
  ownerId?: string;
  readOnly?: boolean;
  expiresAt?: string | number;
  fallbackRoleOnExpire?: ShareFallbackRoleOnExpire;
  requirePassword?: boolean;
  password?: string;
  passwordVerifier?: (password: string, context: { unitId: string; userId: string }) => boolean;
  watermarkPolicy?: IUnitWatermarkPolicy;
  grants?: IUnitShareGrant[];
  collaborators?: Record<string, IUnitShareGrant | UnitCollaboratorRole>;
  actions?: Partial<Record<UnitAction, UnitActionPolicyRule>>;
  view?: UnitActionPolicyRule;
  edit?: UnitActionPolicyRule;
  copy?: UnitActionPolicyRule;
  comment?: UnitActionPolicyRule;
  print?: UnitActionPolicyRule;
  export?: UnitActionPolicyRule;
  canView?: boolean;
  canEdit?: boolean;
  canComment?: boolean;
  canCopy?: boolean;
  canPrint?: boolean;
  canExport?: boolean;
}

export type IUnitPermissionRules = IUnitPermissionPolicy;

export interface IUnitPermissionContext {
  now?: number | string | Date;
  password?: string;
}

export interface IWatermarkUserContext {
  userId?: string;
  userName?: string;
  email?: string;
  department?: string;
  role?: string;
  ip?: string;
  now?: number | string | Date;
  variables?: Record<string, string | number>;
}

export interface IResolvedWatermark {
  enforced: boolean;
  action: UnitAction;
  text: string | null;
  template?: string;
}

export type ObjectPermissionPolicy = 'all' | 'owner' | 'members' | null;

export interface IObjectPermissionItem {
  objectId: string;
  parentObjectId?: string;
  policy: ObjectPermissionPolicy;
  ownerId?: string;
  memberIds?: string[];
}

export interface IObjectPermissionFailure {
  objectId: string;
  reason: string;
}

export interface ISetObjectPermissionsResult {
  failed: IObjectPermissionFailure[];
  refreshError: string | null;
}

export interface IChangesetOperationItem {
  kind: string;
  targetAuthorId?: string;
  objectType?: string;
  objectId?: string;
}

export interface IStructuredChangesetInput {
  operations: IChangesetOperationItem[];
}

export interface IChangesetAuthorizationResult {
  allowed: boolean;
  classification: 'empty' | 'comment-only' | 'content' | 'mixed';
  reason?: string;
  deniedOperationIndex?: number;
  deniedOperation?: IChangesetOperationItem;
}

export interface IChangesetPermissionDescriptor {
  isCommentOnly?: boolean;
  kind?: 'comment' | 'content';
  operations?: IChangesetOperationItem[];
}

export interface IPermissionEngineOptions {
  userRoles?: Record<string, string[]>;
}

export interface IPermissionEngine {
  setUserRoles(userId: string, roles: string[]): void;
  getUserRoles(userId: string): string[];
  setReadOnly(unitId: string, readOnly?: boolean): void;
  setUnitPermissions(unitId: string, rules: IUnitPermissionPolicy): void;
  getUnitPermissions(unitId: string): IUnitPermissionPolicy;
  setUnitPolicy(unitId: string, policy: IUnitPermissionPolicy): void;
  getUnitPolicy(unitId: string): IUnitPermissionPolicy;
  grantShareAccess(unitId: string, grant: IUnitShareGrant): IUnitShareGrant;
  revokeShareAccess(unitId: string, grantIdOrUserId: string): boolean;
  listShareGrants(unitId: string): IUnitShareGrant[];
  unlockUnitWithPassword(unitId: string, userId: string, password: string): boolean;
  lockUnit(unitId: string, userId?: string): void;
  isUnitUnlocked(unitId: string, userId: string): boolean;
  resolveEffectiveWatermark(
    unitId: string,
    action: UnitAction,
    userContext?: IWatermarkUserContext
  ): IResolvedWatermark;
  setObjectPermissions(
    unitId: string,
    items: IObjectPermissionItem[],
    options?: { onRefresh?: () => void }
  ): ISetObjectPermissionsResult;
  setPoint(unitId: string, action: UnitAction, allowed: boolean): void;
  getEntityPermission(
    unitId: string,
    objectId: string,
    userId?: string,
    context?: IUnitPermissionContext
  ): { objectId: string; policy: ObjectPermissionPolicy; editable: boolean; ownerId?: string; memberIds?: string[] };
  getElementPermission(
    unitId: string,
    elementId: string,
    userId?: string,
    context?: IUnitPermissionContext
  ): { objectId: string; policy: ObjectPermissionPolicy; editable: boolean; ownerId?: string; memberIds?: string[] };
  getObjectPermission(unitId: string, objectId: string): IObjectPermissionItem | undefined;
  canPerformUnitAction(
    unitId: string,
    action: UnitAction,
    userId: string,
    context?: IUnitPermissionContext
  ): boolean;
  canApplyChangeset(
    unitId: string,
    changeset: IChangesetPermissionDescriptor,
    userId: string,
    context?: IUnitPermissionContext
  ): boolean;
  authorizeChangesetSubmission(
    unitId: string,
    changeset: IStructuredChangesetInput,
    userId: string,
    context?: IUnitPermissionContext
  ): IChangesetAuthorizationResult;
  canEditObject(
    unitId: string,
    objectId: string,
    userId: string,
    context?: IUnitPermissionContext
  ): boolean;
}

interface IStoredObjectNode {
  objectId: string;
  parentObjectId?: string;
  policy: ObjectPermissionPolicy;
  ownerId?: string;
  memberIds?: string[];
}

interface IRoleCapabilityFlags {
  view: boolean;
  edit: boolean;
  comment: boolean;
  copy: boolean;
  print: boolean;
  export: boolean;
}

const ROLE_CAPABILITIES: Record<UnitCollaboratorRole, IRoleCapabilityFlags> = {
  owner: { view: true, edit: true, comment: true, copy: true, print: true, export: true },
  editor: { view: true, edit: true, comment: true, copy: true, print: true, export: true },
  commenter: { view: true, edit: false, comment: true, copy: true, print: true, export: true },
  viewer: { view: true, edit: false, comment: false, copy: true, print: true, export: true },
  none: { view: false, edit: false, comment: false, copy: false, print: false, export: false },
};

function parseTimestampMs(raw?: string | number | Date): number | undefined {
  if (raw === undefined || raw === null) return undefined;
  if (raw instanceof Date) {
    const t = raw.getTime();
    return Number.isFinite(t) ? t : undefined;
  }
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : undefined;
  }
  if (typeof raw === 'string') {
    const trimmed = raw.trim();
    if (!trimmed) return undefined;
    if (/^-?\d+(?:\.\d+)?$/.test(trimmed)) {
      const n = Number(trimmed);
      return Number.isFinite(n) ? n : undefined;
    }
    const parsed = Date.parse(trimmed);
    return Number.isFinite(parsed) ? parsed : undefined;
  }
  return undefined;
}

function resolveRoleBaseCapabilities(role: string): IRoleCapabilityFlags {
  const normalized = role.trim().toLowerCase();
  if (normalized === 'owner' || normalized === 'admin') return { ...ROLE_CAPABILITIES.owner };
  if (normalized === 'editor' || normalized === 'write') return { ...ROLE_CAPABILITIES.editor };
  if (normalized === 'commenter' || normalized === 'reviewer') {
    return { ...ROLE_CAPABILITIES.commenter };
  }
  if (normalized === 'viewer' || normalized === 'reader' || normalized === 'read') {
    return { ...ROLE_CAPABILITIES.viewer };
  }
  if (normalized === 'none') return { ...ROLE_CAPABILITIES.none };
  return { ...ROLE_CAPABILITIES.viewer };
}

type CommentSubAction = 'add' | 'reply' | 'resolve' | 'update' | 'delete';

function classifyChangesetOperation(op: IChangesetOperationItem): {
  category: 'comment' | 'content';
  subAction?: CommentSubAction;
} {
  const rawKind = (op.kind ?? '').trim().toLowerCase();
  const rawObjType = (op.objectType ?? '').trim().toLowerCase();

  const mapCommentVerb = (verb: string): CommentSubAction | null => {
    if (verb === 'add' || verb === 'create') return 'add';
    if (verb === 'reply') return 'reply';
    if (verb === 'resolve' || verb === 'reopen') return 'resolve';
    if (verb === 'update' || verb === 'edit') return 'update';
    if (verb === 'delete' || verb === 'remove') return 'delete';
    return null;
  };

  if (rawKind.startsWith('comment:') || rawKind.startsWith('annotation:')) {
    const suffix = rawKind.slice(rawKind.indexOf(':') + 1);
    const mapped = mapCommentVerb(suffix);
    if (mapped) {
      return { category: 'comment', subAction: mapped };
    }
    return { category: 'content' };
  }

  if (rawObjType === 'comment' || rawObjType === 'annotation') {
    const mapped = mapCommentVerb(rawKind);
    if (mapped) {
      return { category: 'comment', subAction: mapped };
    }
  }

  return { category: 'content' };
}

export function createPermissionEngine(
  options: IPermissionEngineOptions = {}
): IPermissionEngine {
  const userRolesMap = new Map<string, Set<string>>();
  for (const [uid, roles] of Object.entries(options.userRoles ?? {})) {
    userRolesMap.set(uid, new Set(roles));
  }

  const unitRulesMap = new Map<string, IUnitPermissionPolicy>();
  const objectNodesByUnit = new Map<string, Map<string, IStoredObjectNode>>();
  const unlockedUsersByUnit = new Map<string, Set<string>>();
  let nextGrantSeq = 1;

  function collectNormalizedGrants(rules: IUnitPermissionPolicy | undefined): IUnitShareGrant[] {
    if (!rules) return [];
    const list: IUnitShareGrant[] = [];
    if (Array.isArray(rules.grants)) {
      for (const g of rules.grants) {
        list.push({ ...g });
      }
    }
    if (rules.collaborators) {
      for (const [uid, val] of Object.entries(rules.collaborators)) {
        if (typeof val === 'string') {
          list.push({ userId: uid, role: val });
        } else if (val && typeof val === 'object') {
          list.push({ ...val, userId: val.userId ?? uid });
        }
      }
    }
    return list;
  }

  function findMatchingUserGrants(
    rules: IUnitPermissionPolicy | undefined,
    userId: string
  ): IUnitShareGrant[] {
    const all = collectNormalizedGrants(rules);
    return all.filter(
      (g) => g.userId === undefined || g.userId === '*' || g.userId === userId
    );
  }

  function doesUnitRequirePasswordForUser(
    rules: IUnitPermissionPolicy | undefined,
    userId: string
  ): boolean {
    if (!rules) return false;
    if (rules.ownerId && rules.ownerId === userId) return false;
    const unitRequires =
      rules.requirePassword !== undefined
        ? rules.requirePassword
        : rules.password !== undefined || rules.passwordVerifier !== undefined;
    if (unitRequires) return true;

    const matchingGrants = findMatchingUserGrants(rules, userId);
    if (matchingGrants.length > 0) {
      return matchingGrants.every((g) =>
        g.requirePassword !== undefined
          ? g.requirePassword
          : g.password !== undefined || g.passwordVerifier !== undefined
      );
    }
    return false;
  }

  function verifyUnitPasswordForUser(
    unitId: string,
    rules: IUnitPermissionPolicy | undefined,
    userId: string,
    password: string
  ): boolean {
    if (!rules) return true;
    if (typeof password !== 'string') return false;

    if (rules.passwordVerifier) {
      return Boolean(rules.passwordVerifier(password, { unitId, userId }));
    }
    if (rules.password !== undefined) {
      return password.length > 0 && password === rules.password;
    }

    const matchingGrants = findMatchingUserGrants(rules, userId);
    for (const g of matchingGrants) {
      if (g.passwordVerifier && g.passwordVerifier(password, { unitId, userId })) {
        return true;
      }
      if (g.password !== undefined && password.length > 0 && password === g.password) {
        return true;
      }
    }

    if (rules.requirePassword) {
      return false;
    }
    return true;
  }

  function isPasswordGateSatisfied(
    unitId: string,
    rules: IUnitPermissionPolicy | undefined,
    userId: string,
    context?: IUnitPermissionContext
  ): boolean {
    if (!doesUnitRequirePasswordForUser(rules, userId)) {
      return true;
    }
    if (unlockedUsersByUnit.get(unitId)?.has(userId)) {
      return true;
    }
    if (context?.password !== undefined) {
      return verifyUnitPasswordForUser(unitId, rules, userId, context.password);
    }
    return false;
  }

  function evaluateActionRule(
    rule: UnitActionPolicyRule | undefined,
    userId: string,
    defaultAllowed: boolean
  ): boolean {
    if (rule === undefined) {
      return defaultAllowed;
    }
    if (typeof rule === 'boolean') {
      return rule;
    }
    const userRoles = userRolesMap.get(userId) ?? new Set<string>();
    if (Array.isArray(rule)) {
      return rule.includes(userId) || rule.some((role) => userRoles.has(role));
    }
    if (rule.deniedUserIds?.includes(userId)) {
      return false;
    }
    if (rule.allowed === false) {
      return false;
    }
    const hasAllowlist =
      (rule.allowedUserIds && rule.allowedUserIds.length > 0) ||
      (rule.allowedRoles && rule.allowedRoles.length > 0);
    if (hasAllowlist) {
      const matchedUser = Boolean(rule.allowedUserIds?.includes(userId));
      const matchedRole = Boolean(rule.allowedRoles?.some((r) => userRoles.has(r)));
      return matchedUser || matchedRole;
    }
    return rule.allowed ?? defaultAllowed;
  }

  function resolveUnitRuleForAction(
    rules: IUnitPermissionPolicy | undefined,
    action: UnitAction
  ): UnitActionPolicyRule | undefined {
    if (!rules) return undefined;
    if (rules.actions && action in rules.actions) {
      return rules.actions[action];
    }
    if (action in rules && rules[action] !== undefined) {
      return rules[action];
    }
    if (action === UnitActionEnum.View && rules.canView !== undefined) return rules.canView;
    if (action === UnitActionEnum.Edit && rules.canEdit !== undefined) return rules.canEdit;
    if (action === UnitActionEnum.Comment && rules.canComment !== undefined) return rules.canComment;
    if (action === UnitActionEnum.Copy && rules.canCopy !== undefined) return rules.canCopy;
    if (action === UnitActionEnum.Print && rules.canPrint !== undefined) return rules.canPrint;
    if (action === UnitActionEnum.Export && rules.canExport !== undefined) return rules.canExport;
    return undefined;
  }

  function evaluateGrantCapabilitiesAt(
    grant: IUnitShareGrant,
    unitFallback: ShareFallbackRoleOnExpire | undefined,
    nowMs: number
  ): IRoleCapabilityFlags {
    const expMs = parseTimestampMs(grant.expiresAt);
    if (expMs !== undefined && nowMs >= expMs) {
      const fallback = grant.fallbackRoleOnExpire ?? unitFallback ?? 'none';
      return fallback === 'viewer'
        ? { ...ROLE_CAPABILITIES.viewer }
        : { ...ROLE_CAPABILITIES.none };
    }

    const base = resolveRoleBaseCapabilities(grant.role);
    return {
      view: grant.canView ?? base.view,
      edit: grant.canEdit ?? base.edit,
      comment: grant.canComment ?? base.comment,
      copy: grant.canCopy ?? base.copy,
      print: grant.canPrint ?? base.print,
      export: grant.canExport ?? base.export,
    };
  }

  function evaluateObjectNodePolicy(node: IStoredObjectNode, userId: string): boolean {
    if (node.policy === null || node.policy === 'all') {
      return true;
    }
    if (node.policy === 'owner') {
      return Boolean(node.ownerId && node.ownerId === userId);
    }
    if (node.policy === 'members') {
      const userRoles = userRolesMap.get(userId) ?? new Set<string>();
      const inMembers = Boolean(
        node.memberIds?.includes(userId) || node.memberIds?.some((m) => userRoles.has(m))
      );
      const isOwner = Boolean(node.ownerId && node.ownerId === userId);
      return inMembers || isOwner;
    }
    return false;
  }

  function isUserUnitOrObjectOwner(
    unitId: string,
    userId: string,
    objectId: string | undefined,
    nowMs: number
  ): boolean {
    const rules = unitRulesMap.get(unitId);
    if (rules?.ownerId && rules.ownerId === userId) {
      return true;
    }
    const roles = userRolesMap.get(userId);
    if (roles?.has('owner') || roles?.has('admin')) {
      return true;
    }
    const matchingGrants = findMatchingUserGrants(rules, userId);
    for (const g of matchingGrants) {
      const expMs = parseTimestampMs(g.expiresAt);
      const active = expMs === undefined || nowMs < expMs;
      if (active && g.role.trim().toLowerCase() === 'owner') {
        return true;
      }
    }
    if (objectId) {
      const objNode = objectNodesByUnit.get(unitId)?.get(objectId);
      if (objNode?.ownerId && objNode.ownerId === userId) {
        return true;
      }
    }
    return false;
  }

  function performUnitActionCheck(
    unitId: string,
    action: UnitAction,
    userId: string,
    context?: IUnitPermissionContext,
    skipViewPrecheck = false
  ): boolean {
    const rules = unitRulesMap.get(unitId);
    if (!rules) {
      return true;
    }

    // Password access gate check
    if (!isPasswordGateSatisfied(unitId, rules, userId, context)) {
      return false;
    }

    const nowMs = parseTimestampMs(context?.now) ?? Date.now();
    const isUnitOwner = Boolean(rules.ownerId && rules.ownerId === userId);

    // Every non-view action requires passing View first
    if (!skipViewPrecheck && action !== UnitActionEnum.View) {
      if (!performUnitActionCheck(unitId, UnitActionEnum.View, userId, context, true)) {
        return false;
      }
    }

    // Strict unit readOnly lock blocks Edit regardless of sub-rules
    if (action === UnitActionEnum.Edit && rules.readOnly === true) {
      return false;
    }

    // Unit-level expiration policy (applies to non-owners)
    if (!isUnitOwner) {
      const unitExpiresMs = parseTimestampMs(rules.expiresAt);
      if (unitExpiresMs !== undefined && nowMs >= unitExpiresMs) {
        const fallback = rules.fallbackRoleOnExpire ?? 'none';
        if (fallback === 'none') {
          return false;
        }
        // fallback === 'viewer': block edit & comment; allow view/copy/print/export subject to action rules
        if (action === UnitActionEnum.Edit || action === UnitActionEnum.Comment) {
          return false;
        }
      }
    }

    const allGrants = collectNormalizedGrants(rules);
    const actionRule = resolveUnitRuleForAction(rules, action);

    if (allGrants.length > 0 && !isUnitOwner) {
      const matchingGrants = findMatchingUserGrants(rules, userId);
      let grantPermitsAction = false;
      for (const g of matchingGrants) {
        const caps = evaluateGrantCapabilitiesAt(g, rules.fallbackRoleOnExpire, nowMs);
        if (caps[action]) {
          grantPermitsAction = true;
          break;
        }
      }

      if (!grantPermitsAction) {
        // Allow explicit actionRule user/role allowlist only if View is permitted and actionRule explicitly grants
        if (actionRule !== undefined && typeof actionRule !== 'boolean') {
          return evaluateActionRule(actionRule, userId, false);
        }
        return false;
      }

      return evaluateActionRule(actionRule, userId, true);
    }

    return evaluateActionRule(actionRule, userId, true);
  }

  function clonePolicySnapshot(rules: IUnitPermissionPolicy | undefined): IUnitPermissionPolicy {
    if (!rules) return {};
    return {
      ...rules,
      watermarkPolicy: rules.watermarkPolicy ? { ...rules.watermarkPolicy } : undefined,
      grants: rules.grants ? rules.grants.map((g) => ({ ...g })) : undefined,
      collaborators: rules.collaborators ? { ...rules.collaborators } : undefined,
      actions: rules.actions ? { ...rules.actions } : undefined,
    };
  }

  function setUnitPermissionsInternal(unitId: string, rules: IUnitPermissionPolicy): void {
    const prev = unitRulesMap.get(unitId) ?? {};
    const passwordRotated =
      (rules.password !== undefined && rules.password !== prev.password) ||
      (rules.passwordVerifier !== undefined && rules.passwordVerifier !== prev.passwordVerifier);
    if (passwordRotated) {
      unlockedUsersByUnit.delete(unitId);
    }

    unitRulesMap.set(unitId, {
      ...prev,
      ...rules,
      watermarkPolicy:
        rules.watermarkPolicy !== undefined
          ? { ...(prev.watermarkPolicy ?? {}), ...rules.watermarkPolicy }
          : prev.watermarkPolicy,
      grants: rules.grants !== undefined ? rules.grants.map((g) => ({ ...g })) : prev.grants,
      collaborators:
        rules.collaborators !== undefined
          ? { ...(prev.collaborators ?? {}), ...rules.collaborators }
          : prev.collaborators,
      actions:
        prev.actions || rules.actions
          ? { ...(prev.actions ?? {}), ...(rules.actions ?? {}) }
          : undefined,
    });
  }

  return {
    setUserRoles(userId, roles) {
      userRolesMap.set(userId, new Set(roles));
    },

    getUserRoles(userId) {
      return Array.from(userRolesMap.get(userId) ?? []);
    },

    setReadOnly(unitId, readOnly = true) {
      const prev = unitRulesMap.get(unitId) ?? {};
      unitRulesMap.set(unitId, {
        ...prev,
        readOnly,
      });
    },

    setUnitPermissions: setUnitPermissionsInternal,
    setUnitPolicy: setUnitPermissionsInternal,

    getUnitPermissions(unitId) {
      return clonePolicySnapshot(unitRulesMap.get(unitId));
    },

    getUnitPolicy(unitId) {
      return clonePolicySnapshot(unitRulesMap.get(unitId));
    },

    grantShareAccess(unitId, grant) {
      const prev = unitRulesMap.get(unitId) ?? {};
      const existingGrants = [...(prev.grants ?? [])];
      const normalizedGrant: IUnitShareGrant = {
        ...grant,
        id: grant.id ?? `grant-${unitId}-${nextGrantSeq++}`,
      };
      const replaceIdx = existingGrants.findIndex(
        (g) =>
          (normalizedGrant.id && g.id === normalizedGrant.id) ||
          (normalizedGrant.userId !== undefined &&
            normalizedGrant.userId !== '*' &&
            g.userId === normalizedGrant.userId)
      );
      if (replaceIdx >= 0) {
        existingGrants[replaceIdx] = normalizedGrant;
      } else {
        existingGrants.push(normalizedGrant);
      }
      unitRulesMap.set(unitId, {
        ...prev,
        grants: existingGrants,
      });
      return { ...normalizedGrant };
    },

    revokeShareAccess(unitId, grantIdOrUserId) {
      const prev = unitRulesMap.get(unitId);
      if (!prev) return false;
      let removed = false;
      const nextGrants = (prev.grants ?? []).filter((g) => {
        if (g.id === grantIdOrUserId || g.userId === grantIdOrUserId) {
          removed = true;
          return false;
        }
        return true;
      });
      const nextCollabs = prev.collaborators ? { ...prev.collaborators } : undefined;
      if (nextCollabs && grantIdOrUserId in nextCollabs) {
        delete nextCollabs[grantIdOrUserId];
        removed = true;
      }
      if (removed) {
        unitRulesMap.set(unitId, {
          ...prev,
          grants: nextGrants,
          collaborators: nextCollabs,
        });
      }
      return removed;
    },

    listShareGrants(unitId) {
      return collectNormalizedGrants(unitRulesMap.get(unitId));
    },

    unlockUnitWithPassword(unitId, userId, password) {
      const rules = unitRulesMap.get(unitId);
      const valid = verifyUnitPasswordForUser(unitId, rules, userId, password);
      if (!valid) {
        return false;
      }
      const unlockedSet = unlockedUsersByUnit.get(unitId) ?? new Set<string>();
      unlockedSet.add(userId);
      unlockedUsersByUnit.set(unitId, unlockedSet);
      return true;
    },

    lockUnit(unitId, userId) {
      if (userId === undefined) {
        unlockedUsersByUnit.delete(unitId);
      } else {
        unlockedUsersByUnit.get(unitId)?.delete(userId);
      }
    },

    isUnitUnlocked(unitId, userId) {
      const rules = unitRulesMap.get(unitId);
      if (!doesUnitRequirePasswordForUser(rules, userId)) {
        return true;
      }
      return Boolean(unlockedUsersByUnit.get(unitId)?.has(userId));
    },

    resolveEffectiveWatermark(unitId, action, userContext) {
      const rules = unitRulesMap.get(unitId);
      const wm = rules?.watermarkPolicy;
      if (!wm) {
        return {
          enforced: false,
          action,
          text: null,
        };
      }

      const enforced =
        action === UnitActionEnum.View
          ? Boolean(wm.enforceOnView)
          : action === UnitActionEnum.Export
            ? Boolean(wm.enforceOnExport)
            : action === UnitActionEnum.Print
              ? Boolean(wm.enforceOnPrint)
              : false;

      if (!enforced) {
        return {
          enforced: false,
          action,
          text: null,
          template: wm.template,
        };
      }

      const rawTemplate = wm.template?.trim() || '{{userName}} {{date}}';
      const nowMs = parseTimestampMs(userContext?.now) ?? Date.now();
      const isoFull = new Date(nowMs).toISOString();
      const isoDate = isoFull.slice(0, 10);
      const userId = userContext?.userId ?? 'anonymous';
      const userName = userContext?.userName ?? userContext?.userId ?? 'anonymous';
      const inferredRole =
        userContext?.role ??
        (userContext?.userId ? Array.from(userRolesMap.get(userContext.userId) ?? [])[0] ?? '' : '');

      const lookup: Record<string, string> = {
        userId,
        userName,
        name: userName,
        email: userContext?.email ?? '',
        department: userContext?.department ?? '',
        dept: userContext?.department ?? '',
        role: inferredRole,
        ip: userContext?.ip ?? '',
        unitId,
        action,
        date: isoDate,
        timestamp: isoFull,
        datetime: isoFull,
      };
      if (userContext?.variables) {
        for (const [k, v] of Object.entries(userContext.variables)) {
          lookup[k] = String(v);
        }
      }

      const rendered = rawTemplate
        .replace(/\{\{\s*([a-zA-Z0-9_.-]+)\s*\}\}|\$\{\s*([a-zA-Z0-9_.-]+)\s*\}/g, (_m, k1, k2) => {
          const key = String(k1 ?? k2);
          return key in lookup ? lookup[key] : '';
        })
        .replace(/\s{2,}/g, ' ')
        .trim();

      return {
        enforced: true,
        action,
        text: rendered,
        template: rawTemplate,
      };
    },

    setObjectPermissions(unitId, items, setOptions) {
      const unitObjects = objectNodesByUnit.get(unitId) ?? new Map<string, IStoredObjectNode>();
      const failed: IObjectPermissionFailure[] = [];

      if (!Array.isArray(items)) {
        return {
          failed: [{ objectId: '', reason: 'items must be an array.' }],
          refreshError: null,
        };
      }

      for (const item of items) {
        const rawObjectId = typeof item?.objectId === 'string' ? item.objectId.trim() : '';
        if (!rawObjectId) {
          failed.push({
            objectId: String(item?.objectId ?? ''),
            reason: 'objectId must be a non-empty string.',
          });
          continue;
        }

        const policy = item.policy;
        if (
          policy !== null &&
          policy !== 'all' &&
          policy !== 'owner' &&
          policy !== 'members'
        ) {
          failed.push({
            objectId: rawObjectId,
            reason: `Invalid collaborator policy "${String(policy)}"; expected "all", "owner", "members", or null.`,
          });
          continue;
        }

        if (policy === 'members' && item.memberIds !== undefined && !Array.isArray(item.memberIds)) {
          failed.push({
            objectId: rawObjectId,
            reason: 'memberIds must be an array of collaborator userIds when policy is "members".',
          });
          continue;
        }

        const existing = unitObjects.get(rawObjectId);
        const parentObjectId =
          item.parentObjectId !== undefined ? item.parentObjectId : existing?.parentObjectId;

        if (policy === null) {
          if (parentObjectId) {
            unitObjects.set(rawObjectId, {
              objectId: rawObjectId,
              parentObjectId,
              policy: null,
            });
          } else {
            unitObjects.delete(rawObjectId);
          }
        } else {
          unitObjects.set(rawObjectId, {
            objectId: rawObjectId,
            parentObjectId,
            policy,
            ownerId: item.ownerId ?? existing?.ownerId,
            memberIds: item.memberIds ? [...item.memberIds] : undefined,
          });
        }
      }
      objectNodesByUnit.set(unitId, unitObjects);

      let refreshError: string | null = null;
      if (setOptions?.onRefresh) {
        try {
          setOptions.onRefresh();
        } catch (err) {
          refreshError = err instanceof Error ? err.message : String(err);
        }
      }

      return {
        failed,
        refreshError,
      };
    },

    setPoint(unitId, action, allowed) {
      const prev = unitRulesMap.get(unitId) ?? {};
      setUnitPermissionsInternal(unitId, {
        ...prev,
        actions: {
          ...(prev.actions ?? {}),
          [action]: Boolean(allowed),
        },
      });
    },

    getEntityPermission(unitId, objectId, userId = 'anonymous', context) {
      const node = objectNodesByUnit.get(unitId)?.get(objectId);
      return {
        objectId,
        policy: node?.policy ?? null,
        editable: this.canEditObject(unitId, objectId, userId, context),
        ...(node?.ownerId !== undefined ? { ownerId: node.ownerId } : {}),
        ...(node?.memberIds !== undefined ? { memberIds: [...node.memberIds] } : {}),
      };
    },

    getElementPermission(unitId, elementId, userId = 'anonymous', context) {
      return this.getEntityPermission(unitId, elementId, userId, context);
    },

    getObjectPermission(unitId, objectId) {
      const node = objectNodesByUnit.get(unitId)?.get(objectId);
      if (!node) return undefined;
      return {
        objectId: node.objectId,
        parentObjectId: node.parentObjectId,
        policy: node.policy,
        ownerId: node.ownerId,
        memberIds: node.memberIds ? [...node.memberIds] : undefined,
      };
    },

    canPerformUnitAction(unitId, action, userId, context) {
      return performUnitActionCheck(unitId, action, userId, context);
    },

    canApplyChangeset(unitId, changeset, userId, context) {
      if (Array.isArray(changeset.operations)) {
        return this.authorizeChangesetSubmission(
          unitId,
          { operations: changeset.operations },
          userId,
          context
        ).allowed;
      }
      const isComment = changeset.isCommentOnly === true || changeset.kind === 'comment';
      const requiredAction = isComment ? UnitActionEnum.Comment : UnitActionEnum.Edit;
      return this.canPerformUnitAction(unitId, requiredAction, userId, context);
    },

    authorizeChangesetSubmission(unitId, changeset, userId, context) {
      const ops = changeset?.operations ?? [];
      if (ops.length === 0) {
        return {
          allowed: false,
          classification: 'empty',
          reason: 'Changeset must contain at least one operation.',
        };
      }

      const classified = ops.map((op) => ({
        op,
        info: classifyChangesetOperation(op),
      }));
      const hasCommentOps = classified.some((c) => c.info.category === 'comment');
      const hasContentOps = classified.some((c) => c.info.category === 'content');
      const classification: IChangesetAuthorizationResult['classification'] =
        hasCommentOps && hasContentOps
          ? 'mixed'
          : hasCommentOps
            ? 'comment-only'
            : 'content';

      if (!this.canPerformUnitAction(unitId, UnitActionEnum.View, userId, context)) {
        return {
          allowed: false,
          classification,
          reason: 'User does not have view permission on this unit.',
          deniedOperationIndex: 0,
          deniedOperation: ops[0],
        };
      }

      const nowMs = parseTimestampMs(context?.now) ?? Date.now();

      for (let i = 0; i < classified.length; i++) {
        const { op, info } = classified[i];
        if (info.category === 'comment') {
          if (!this.canPerformUnitAction(unitId, UnitActionEnum.Comment, userId, context)) {
            return {
              allowed: false,
              classification,
              reason: `User "${userId}" lacks comment permission on unit "${unitId}".`,
              deniedOperationIndex: i,
              deniedOperation: op,
            };
          }
          if (info.subAction === 'update' || info.subAction === 'delete') {
            const isOwnComment = Boolean(op.targetAuthorId && op.targetAuthorId === userId);
            const isOwner = isUserUnitOrObjectOwner(unitId, userId, op.objectId, nowMs);
            if (!isOwnComment && !isOwner) {
              return {
                allowed: false,
                classification,
                reason: `User "${userId}" cannot ${info.subAction} comment authored by "${op.targetAuthorId ?? 'unknown'}" without author or unit owner privilege.`,
                deniedOperationIndex: i,
                deniedOperation: op,
              };
            }
          }
        } else {
          if (!this.canPerformUnitAction(unitId, UnitActionEnum.Edit, userId, context)) {
            return {
              allowed: false,
              classification,
              reason: `User "${userId}" lacks unit edit permission for content operation "${op.kind}".`,
              deniedOperationIndex: i,
              deniedOperation: op,
            };
          }
          if (op.objectId && !this.canEditObject(unitId, op.objectId, userId, context)) {
            return {
              allowed: false,
              classification,
              reason: `User "${userId}" lacks object-level edit permission on "${op.objectId}".`,
              deniedOperationIndex: i,
              deniedOperation: op,
            };
          }
        }
      }

      return {
        allowed: true,
        classification,
      };
    },

    canEditObject(unitId, objectId, userId, context) {
      // Layer 1: Unit-level Edit permission MUST pass first (parent-first inheritance)
      if (!this.canPerformUnitAction(unitId, UnitActionEnum.Edit, userId, context)) {
        return false;
      }

      const unitObjects = objectNodesByUnit.get(unitId);
      if (!unitObjects) {
        return true;
      }

      // Layer 2: Collect ancestor chain from root parent down to target objectId
      const chain: IStoredObjectNode[] = [];
      const visited = new Set<string>();
      let cursorId: string | undefined = objectId;

      while (cursorId && !visited.has(cursorId)) {
        visited.add(cursorId);
        const node = unitObjects.get(cursorId);
        if (!node) break;
        chain.unshift(node);
        cursorId = node.parentObjectId;
      }

      // Parent-first evaluation: if ANY ancestor denies edit, child policy:'all' NEVER overrides it
      for (const node of chain) {
        if (!evaluateObjectNodePolicy(node, userId)) {
          return false;
        }
      }

      return true;
    },
  };
}
