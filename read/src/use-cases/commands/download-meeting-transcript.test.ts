import { describe, expect, it } from 'bun:test';
import { runRegistryCommand } from '@ask-marcel/office-core/composition/run-registry-command.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { CONVERTERS } from '../../infra/converters.ts';
import { fakeTranscriptConsent } from '../../test-helpers/transcript-consent-fake.ts';
import { createReadCommands } from './index.ts';

// The command as the CLI and the MCP server run it: from the registry, with --output-path.

const commands = createReadCommands(CONVERTERS, fakeTranscriptConsent('account-1'));
const NAME = 'download-meeting-transcript';
const FILE = 'https://contoso-my.sharepoint.com/personal/alex_contoso_com/Documents/Recordings/x.mp4';
const VTT = 'WEBVTT\n\n00:00:03.000 --> 00:00:05.000\nWe ship on Friday.\n';
const IDS = { siteUrl: 'https://contoso-my.sharepoint.com/personal/alex_contoso_com', listId: '0a1b2c3d-0000-4000-8000-00000000000a', listItemId: '12' };
const LISTED = {
  value: [
    { id: 't-en', languageTag: 'en-US' },
    { id: 't-fr', languageTag: 'fr-FR' },
  ],
};

const graph = fakeReadGraph({
  get: async (path) =>
    ok(path.startsWith('/me') ? { id: 'account-1' } : { id: '01AAAA', webUrl: FILE, file: { mimeType: 'video/mp4' }, parentReference: { driveId: 'b!AAAA' }, sharepointIds: IDS }),
  getBinary: async () => ok({ '@microsoft.graph.downloadUrl': 'https://contoso-my.sharepoint.com/download' }),
  fetchUrl: async () => ok({ firstByte: true }),
  getSharePoint: async (_host, path, body) => {
    if (path.endsWith('/effectiveBasePermissions')) return ok({ High: '0', Low: '36' });
    if (path.endsWith('/transcripts')) return ok(LISTED);
    return ok(body === 'text' ? VTT : { entries: [{ speakerDisplayName: 'Alex Martin', startOffset: '00:00:03', text: 'We ship on Friday.' }] });
  },
});

describe('download-meeting-transcript in the read registry', () => {
  it('is a read that produces a body to save, and is marked experimental', () => {
    expect(commands[NAME]?.meta).toMatchObject({
      effect: 'read',
      category: 'drive',
      producesBytes: true,
      stability: 'experimental',
      scopesRequired: ['Files.Read.All', 'User.Read'],
    });
  });

  it('says in its help that an AI agent asks the person first, and does not confirm by itself', () => {
    const { summary, options } = commands[NAME]?.meta ?? {};
    expect(summary).toContain('an AI agent asks the person first, and never confirms it by itself');
    expect(options?.find(({ name }) => name === 'company-allows-apps')?.description).toContain('An AI agent asks the person first');
  });

  it('saves the markdown or the vtt with --output-path, and answers the path and the note in the place of the text', async () => {
    const command = commands[NAME];
    if (command === undefined) throw new Error('the command is not registered');
    for (const [format, outputPath, contentType, saved] of [
      ['markdown', '/out/meeting.md', 'text/markdown', '**Alex Martin** (00:00:03): We ship on Friday.\n'],
      ['vtt', '/out/meeting.vtt', 'text/vtt', VTT],
    ] as const) {
      const fs = createFileSystemFake();
      const result = await runRegistryCommand(
        { graph, fs, commandPackage: { registry: commands, binName: 'ask-marcel-office-read' } },
        { name: NAME, command, params: { url: FILE, format }, outputPath, surface: 'cli' }
      );
      const note = '2 transcripts: en-US (used, the first of the list), fr-FR. Pass --language to choose.';
      expect(result).toEqual(ok({ contentType, size: saved.length, note, savedTo: outputPath }));
      expect(fs.snapshot(outputPath)).toBe(saved);
    }
  });
});
