// src/provision.ts
import type { ConnectorContext, ToolResult } from '@legion-collective/core';
import { isAwaitingApproval } from './approvals.js';
import type { CollectiveLike } from './directory.js';
import { hash6, provisionedChannelId, provisionedGroupId, provisionedUserId } from './identity.js';
import type { ResolvedOptions } from './options.js';
import { provisionedUserSettings } from './provision-defaults.js';
import type { PendingPair } from './state.js';

export interface PendingParticipant {
  id: string;
  name: string;
}

/**
 * Derive the participant a pending identity should be paired to when the user
 * omits the participant ID in `/pair <code>`.
 */
export function pendingParticipant(pending: PendingPair): PendingParticipant {
  const displayName = pending.displayName?.trim();
  const slugName = pending.name?.trim();

  if (pending.connector === 'teams-group') {
    return {
      id: provisionedGroupId(slugName, pending.externalId),
      name: displayName || slugName || `Teams group ${hash6(pending.externalId)}`,
    };
  }

  if (pending.connector === 'teams-channel') {
    return {
      id: provisionedChannelId(slugName, pending.externalId),
      name: displayName || slugName || `Teams channel ${hash6(pending.externalId)}`,
    };
  }

  return {
    id: provisionedUserId(displayName || slugName || 'Teams user', pending.externalId),
    name: displayName || slugName || 'Teams user',
  };
}

export interface EnsureParticipantResult {
  ok: boolean;
  participantId: string;
  name: string;
  created: boolean;
  awaitingApproval?: boolean;
  error?: string;
}

/**
 * Prepare the participant for a pending identity so `/pair <code>`
 * can succeed without an explicit participant ID. Uses the connector's
 * provisioner, matching auto-provisioning.
 */
export async function ensurePendingParticipant(args: {
  ctx: ConnectorContext;
  collective: CollectiveLike;
  options: ResolvedOptions;
  pending: PendingPair;
}): Promise<EnsureParticipantResult> {
  const { id, name } = pendingParticipant(args.pending);
  const existing = args.collective.get(id);

  if (existing && (existing.type !== 'user' || existing.status === 'retired' || existing.identities?.some(
    (identity) => identity.connector === args.pending.connector &&
      identity.externalId !== args.pending.externalId,
  ))) {
    return {
      ok: false,
      participantId: id,
      name,
      created: false,
      error: `Participant ${id} is already in use; ask an administrator to pair it.`,
    };
  }

  const defaults = args.options.provisionedUserDefaults;
  let provisioned: { result: ToolResult } | undefined;
  try {
    if (!existing) {
      provisioned = await args.ctx.callTool(args.options.provisionerId, 'create_user', {
        id, name, ...provisionedUserSettings(defaults),
      });
    } else if (defaults === undefined) {
      provisioned = await args.ctx.callTool(args.options.provisionerId, 'modify_user', {
        id, tools: { ...existing.tools, ...provisionedUserSettings().tools },
      });
    }
  } catch (error) {
    return {
      ok: false,
      participantId: id,
      name,
      created: false,
      error: `Provisioning failed: ${error instanceof Error ? error.message : String(error)}`,
    };
  }

  if (provisioned && isAwaitingApproval(provisioned.result)) {
    return { ok: false, participantId: id, name, created: !existing, awaitingApproval: true };
  }
  if (provisioned && provisioned.result.status !== 'success') {
    return {
      ok: false,
      participantId: id,
      name,
      created: !existing,
      error: `Provisioning failed: ${provisioned.result.error ?? provisioned.result.status}`,
    };
  }

  return { ok: true, participantId: id, name, created: !existing };
}
