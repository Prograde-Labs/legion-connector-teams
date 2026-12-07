import type { ToolPolicy, ToolScope } from '@legion-collective/types';

export interface ProvisionedUserDefaults {
  groups?: string[];
  contacts?: string[];
  contactGroups?: string[];
  workspaceRoot?: string;
  tools?: Record<string, ToolPolicy>;
}

const teamsUserTools: Record<string, ToolPolicy> = {
  communicate: 'auto',
  approval_response: 'auto',
  list_conversations: 'auto',
  get_conversation: 'auto',
  query_usage: 'auto',
  compact_conversation: 'auto',
};

function isRecord(value: unknown): value is Record<string, unknown> {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return false;
  const prototype = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
}

function resolveToolPolicy(value: unknown, field: string): ToolPolicy {
  if (value === 'auto' || value === 'requires_approval') return value;
  if (!isRecord(value)) throw new Error(`${field} must be a tool policy`);

  const { policy, scope } = { ...value };
  if (policy !== 'auto' && policy !== 'requires_approval') {
    throw new Error(`${field}.policy must be auto or requires_approval`);
  }
  if (scope === undefined) return { policy };
  if (!isRecord(scope)) throw new Error(`${field}.scope must be an object`);

  // create_user validates tool names and argument constraints.
  return { policy, scope: { ...scope } as ToolScope };
}

export function resolveProvisionedUserDefaults(input: unknown): ProvisionedUserDefaults | undefined {
  if (input === undefined) return undefined;
  if (!isRecord(input)) throw new Error('provisionedUserDefaults must be an object');

  const defaults: ProvisionedUserDefaults = {};
  for (const [key, value] of Object.entries(input)) {
    const field = `provisionedUserDefaults.${key}`;
    switch (key) {
      case 'groups':
      case 'contacts':
      case 'contactGroups': {
        const entries = Array.isArray(value) ? [...value] : undefined;
        if (!entries || !entries.every((entry) => typeof entry === 'string' && entry.trim())) {
          throw new Error(`${field} must be an array of non-empty strings`);
        }
        defaults[key] = entries;
        break;
      }
      case 'workspaceRoot':
        if (typeof value !== 'string' || !value.trim()) throw new Error(`${field} must be a non-empty string`);
        defaults.workspaceRoot = value;
        break;
      case 'tools':
        if (!isRecord(value)) throw new Error(`${field} must be an object`);
        defaults.tools = Object.fromEntries(Object.entries(value).map(
          ([name, policy]) => [name, resolveToolPolicy(policy, `${field}.${name}`)],
        ));
        break;
      default:
        throw new Error(`${field} is not supported`);
    }
  }
  return defaults;
}

export function provisionedUserSettings(
  defaults?: ProvisionedUserDefaults,
): ProvisionedUserDefaults & { tools: Record<string, ToolPolicy> } {
  return { ...defaults, tools: { ...teamsUserTools, ...defaults?.tools } };
}
