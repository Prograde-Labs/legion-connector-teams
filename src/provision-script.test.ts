import { execFileSync } from 'node:child_process';
import { mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';

describe('provision-teams-bot manifest', () => {
  it('includes the team scope and version 1.2.0', async () => {
    const workspace = await mkdtemp(join(tmpdir(), 'teams-provision-'));
    const participants = join(workspace, '.legion/collective/participants');
    await mkdir(participants, { recursive: true });
    await writeFile(
      join(participants, 'assistant.json'),
      JSON.stringify({ id: 'assistant', name: 'Assistant' }),
    );

    execFileSync(process.execPath, [
      join(process.cwd(), 'scripts/provision-teams-bot.mjs'),
      '--participant', 'assistant',
      '--base-url', 'https://example.test',
      '--workspace', workspace,
      '--dry-run',
    ], { stdio: 'ignore' });

    const manifest = JSON.parse(await readFile(
      join(workspace, '.legion/teams-apps/assistant/manifest.json'),
      'utf8',
    ));
    expect(manifest.manifestVersion).toBe('1.25');
    expect(manifest.version).toBe('1.2.0');
    expect(manifest.supportsChannelFeatures).toBe('tier1');
    expect(manifest.bots[0].scopes).toEqual(['personal', 'groupChat', 'team']);
    expect(manifest.commandLists).toBeUndefined();
    expect(manifest.bots[0].commandLists[0].scopes).toEqual(['personal', 'groupChat', 'team']);
    expect(manifest.permissions).toEqual(['identity', 'messageTeamMembers']);
  });
});
