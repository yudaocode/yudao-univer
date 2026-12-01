export const UnitActionEnum = {
  Edit: 'edit',
  Copy: 'copy',
  Comment: 'comment',
  Print: 'print',
  Export: 'export',
} as const;

export type UnitAction = (typeof UnitActionEnum)[keyof typeof UnitActionEnum];

export type UnitActionPolicyRule =
  | boolean
  | string[]
  | {
      allowed?: boolean;
      allowedRoles?: string[];
      allowedUserIds?: string[];
      deniedUserIds?: string[];
    };

export interface IUnitPermissionRules {
  readOnly?: boolean;
  actions?: Partial<Record<UnitAction, UnitActionPolicyRule>>;
  edit?: UnitActionPolicyRule;
  copy?: UnitActionPolicyRule;
  comment?: UnitActionPolicyRule;
  print?: UnitActionPolicyRule;
  export?: UnitActionPolicyRule;
}

export type ObjectPermissionPolicy = 'all' | 'owner' | 'members' | null;

export interface IObjectPermissionItem {
  objectId: string;
  parentObjectId?: string;
  policy: ObjectPermissionPolicy;
  ownerId?: string;
  memberIds?: string[];
}

export interface IChangesetPermissionDescriptor {
  isCommentOnly?: boolean;
  kind?: 'comment' | 'content';
}

export interface IPermissionEngineOptions {
  userRoles?: Record<string, string[]>;
}

export interface IPermissionEngine {
  setUserRoles(userId: string, roles: string[]): void;
  getUserRoles(userId: string): string[];
  setReadOnly(unitId: string, readOnly?: boolean): void;
  setUnitPermissions(unitId: string, rules: IUnitPermissionRules): void;
  getUnitPermissions(unitId: string): IUnitPermissionRules;
  setObjectPermissions(unitId: string, items: IObjectPermissionItem[]): void;
  getObjectPermission(unitId: string, objectId: string): IObjectPermissionItem | undefined;
  canPerformUnitAction(unitId: string, action: UnitAction, userId: string): boolean;
  canApplyChangeset(
    unitId: string,
    changeset: IChangesetPermissionDescriptor,
    userId: string
  ): boolean;
  canEditObject(unitId: string, objectId: string, userId: string): boolean;
}

interface IStoredObjectNode {
  objectId: string;
  parentObjectId?: string;
  policy: ObjectPermissionPolicy;
  ownerId?: string;
  memberIds?: string[];
}

export function createPermissionEngine(
  options: IPermissionEngineOptions = {}
): IPermissionEngine {
  const userRolesMap = new Map<string, Set<string>>();
  for (const [uid, roles] of Object.entries(options.userRoles ?? {})) {
    userRolesMap.set(uid, new Set(roles));
  }

  const unitRulesMap = new Map<string, IUnitPermissionRules>();
  const objectNodesByUnit = new Map<string, Map<string, IStoredObjectNode>>();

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
    rules: IUnitPermissionRules | undefined,
    action: UnitAction
  ): UnitActionPolicyRule | undefined {
    if (!rules) return undefined;
    if (rules.actions && action in rules.actions) {
      return rules.actions[action];
    }
    return rules[action];
  }

  function evaluateObjectNodePolicy(node: IStoredObjectNode, userId: string): boolean {
    if (node.policy === null) {
      return true;
    }
    if (node.policy === 'all') {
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

    setUnitPermissions(unitId, rules) {
      const prev = unitRulesMap.get(unitId) ?? {};
      unitRulesMap.set(unitId, {
        ...prev,
        ...rules,
        actions:
          prev.actions || rules.actions
            ? { ...(prev.actions ?? {}), ...(rules.actions ?? {}) }
            : undefined,
      });
    },

    getUnitPermissions(unitId) {
      const rules = unitRulesMap.get(unitId);
      return rules ? { ...rules, actions: rules.actions ? { ...rules.actions } : undefined } : {};
    },

    setObjectPermissions(unitId, items) {
      const unitObjects = objectNodesByUnit.get(unitId) ?? new Map<string, IStoredObjectNode>();
      for (const item of items) {
        const existing = unitObjects.get(item.objectId);
        const parentObjectId =
          item.parentObjectId !== undefined ? item.parentObjectId : existing?.parentObjectId;

        if (item.policy === null) {
          // Clear override on this object while preserving structural parent pointer for inheritance
          if (parentObjectId) {
            unitObjects.set(item.objectId, {
              objectId: item.objectId,
              parentObjectId,
              policy: null,
            });
          } else {
            unitObjects.delete(item.objectId);
          }
        } else {
          unitObjects.set(item.objectId, {
            objectId: item.objectId,
            parentObjectId,
            policy: item.policy,
            ownerId: item.ownerId,
            memberIds: item.memberIds ? [...item.memberIds] : undefined,
          });
        }
      }
      objectNodesByUnit.set(unitId, unitObjects);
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

    canPerformUnitAction(unitId, action, userId) {
      const rules = unitRulesMap.get(unitId);
      if (!rules) {
        return true;
      }
      // Strict unit readOnly lock blocks Edit regardless of sub-rules, while allowing Comment/Copy/Print/Export unless restricted
      if (action === UnitActionEnum.Edit && rules.readOnly === true) {
        return false;
      }
      const actionRule = resolveUnitRuleForAction(rules, action);
      return evaluateActionRule(actionRule, userId, true);
    },

    canApplyChangeset(unitId, changeset, userId) {
      const isComment = changeset.isCommentOnly === true || changeset.kind === 'comment';
      const requiredAction = isComment ? UnitActionEnum.Comment : UnitActionEnum.Edit;
      return this.canPerformUnitAction(unitId, requiredAction, userId);
    },

    canEditObject(unitId, objectId, userId) {
      // Layer 1: Unit-level Edit permission MUST pass first (parent-first inheritance)
      if (!this.canPerformUnitAction(unitId, UnitActionEnum.Edit, userId)) {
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
