// src/provision.ts
import type { ConnectorContext, ToolResult } from '@legion-collective/core';
import { isAwaitingApproval } from './approvals.js';
import type { CollectiveLike, DirectoryParticipant } from './directory.js';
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

/** Apply provisioning after the caller has checked for participant ID collisions. */
export async function provisionUser(
  ctx: ConnectorContext,
  options: ResolvedOptions,
  { id, name }: PendingParticipant,
  existing: DirectoryParticipant | undefined,
): Promise<{ result: ToolResult } | undefined> {
  const defaults = options.provisionedUserDefaults;
  if (!existing) {
    return ctx.callTool(options.provisionerId, 'create_user', {
      id, name, ...provisionedUserSettings(defaults),
    });
  }
  if (defaults === undefined) {
    return ctx.callTool(options.provisionerId, 'modify_user', {
      id, tools: { ...existing.tools, ...provisionedUserSettings().tools },
    });
  }
  return undefined;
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

  let provisioned;
  try {
    provisioned = await provisionUser(args.ctx, args.options, { id, name }, existing);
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
