import { describe, expect, it } from 'bun:test';
import { fakeGraphClient } from '@ask-marcel/office-core/test-helpers/graph-client-fake.ts';
import { commands } from './read-commands.ts';

// Each read command with no option refuses a param, with one code for all of
// them (MCP audit 2026-12-23, G5).

const withoutOptions = Object.entries(commands).filter(([, command]) => command.meta.options.length === 0 && command.executeLocal === undefined);

describe('the read commands with no option', () => {
  it('are more than one, so the next test holds something', () => {
    expect(withoutOptions.map(([name]) => name)).toContain('get-mailbox-settings');
    expect(withoutOptions.length).toBeGreaterThan(5);
  });

  it('refuse a param with the code unknown_parameter, and call nothing', async () => {
    const answers = await Promise.all(withoutOptions.map(async ([name, command]) => [name, await command.execute(fakeGraphClient(), { select: 'id' })] as const));
    const wrong = answers.filter(([, result]) => result.ok || result.error.type !== 'validation_error' || result.error.code !== 'unknown_parameter').map(([name]) => name);
    expect(wrong).toEqual([]);
  });
});
