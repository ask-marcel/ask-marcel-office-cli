import { describe, expect, it } from 'bun:test';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { err, ok } from '../domain/result.ts';
import { fakeCommand, fakeCommandPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import type { Command } from '../use-cases/commands/command-types.ts';
import { buildMcpShell } from './mcp-shell.ts';
import { mcpUndoPage } from './mcp-wording.ts';

// The page of a write said "`--dry-run` shows each change". An agent copied the
// name, and some clients drop an unknown argument before they send it, so the
// write ran (review of the MCP servers, 2026-12-23).

const registryOf = (result: Awaited<ReturnType<Command['execute']>>, ran: Array<string>): Record<string, Command> => {
  const execute: Command['execute'] = async () => {
    ran.push('ran');
    return result;
  };
  const example = 'widget-cli save-widget --name \'The "big" one\' --note "it\'s new" --count 3 --dry-run';
  const image = "widget-cli get-widget-images --id 'b!1' --output-dir ./images";
  return {
    'save-widget': { ...fakeCommand({ graphMethod: 'POST', effect: 'draft', undo: 'deletes the widget', example, responseShape: 'With --dry-run: `{ dryRun: true }`.' }), execute },
    'get-widget-images': { ...fakeCommand({ producesMedia: true, example: image, responseShape: 'Pair with the global `--output-dir <dir>` flag to write each image.' }), execute },
    'get-widget': { ...fakeCommand({ summary: 'Read `--output-path` in the summary.' }), execute },
  };
};

type Answer = { readonly text: string; readonly ran: ReadonlyArray<string> };

const call = async (tool: string, args: Record<string, unknown>, result: Awaited<ReturnType<Command['execute']>> = ok({ done: true })): Promise<Answer> => {
  const ran: Array<string> = [];
  const server = buildMcpShell({ commandPackage: fakeCommandPackage({ registry: registryOf(result, ran) }), graph: fakeGraphClient(), fs: createFileSystemFake() });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  const answer = (await client.callTool({ name: tool, arguments: args })) as { content: ReadonlyArray<{ text?: string }> };
  return { text: answer.content.map((part) => part.text ?? '').join(''), ran };
};

const FLAGS = /--(?:dry-run|output-path|output-dir|apply)\b/;

describe('the docs page of a command over MCP', () => {
  it('names dryRun beside params, the undo tools, and the example as a call', async () => {
    const { text } = await call('get-command-docs', { command: 'save-widget' });
    expect(text).toContain('**Dry-run and undo:** `dryRun: true`, beside `params` and not in it, shows each change (the target and the ids before it) and makes none.');
    expect(text).toContain('The tool `undo` shows the undo of a `runId`, and the tool `undo-apply` does it: the undo deletes the widget.');
    expect(text).toContain('With `dryRun: true`: `{ dryRun: true }`.');
    const json = /Call the tool `run-write-command` with:\n\n```json\n(.*)\n```/.exec(text)?.[1] ?? '{}';
    expect(JSON.parse(json)).toEqual({ command: 'save-widget', params: { name: 'The "big" one', note: "it's new", count: '3' }, dryRun: true });
    expect(text).not.toMatch(FLAGS);
  });

  it('names outputDir and outputPath, and keeps an example with no such flag', async () => {
    const images = (await call('get-command-docs', { command: 'get-widget-images' })).text;
    expect(images).toContain('Pair with `outputDir` to write each image.');
    expect(images).toContain('{"command":"get-widget-images","params":{"id":"b!1"},"outputDir":"./images"}');
    const plain = (await call('get-command-docs', { command: 'get-widget' })).text;
    expect(plain).toContain('Read `outputPath` in the summary.');
    expect(plain).toContain('```bash\nwidget-cli list-widgets --top 3\n```');
  });
});

describe('the docs page of undo over MCP', () => {
  it('shows two tools and a runId, and no option', () => {
    const page = 'Show the undo, or do it with --apply.\n\n## Options\n\n| `--apply` | Do the undo. |\n\n## Example\n\n```bash\nundo 2026-1a --apply\n```';
    expect(mcpUndoPage(page)).toBe(
      'Show the undo, or do it with the tool `undo-apply`.\n\n## Example\n\nCall the tool `undo` with this, then the tool `undo-apply` with the same:\n\n```json\n{"runId":"2026-1a"}\n```'
    );
  });
});

describe('an answer and an error over MCP', () => {
  it('name the argument in an error, for a text that names a command too', async () => {
    const message = 'pdf has no text. Use `get-widget --output-path /tmp/file.pdf` to save it.';
    const { text } = await call('run-command', { command: 'get-widget' }, err({ type: 'api_error', status: 415, message }));
    expect(text).toContain('Use `get-widget` with `outputPath: "/tmp/file.pdf"` to save it.');
    expect((await call('run-command', { command: 'get-widget', outputPath: 'a.md' })).text).toContain('error: `outputPath`: get-widget did not return inlined bytes');
  });

  it('name the argument in a note and in the line of a file or an image, and change no data', async () => {
    const zip = ok({ note: '--output-dir wrote no image.', body: 'use --output-dir', files: [{ path: 'a', note: 'see `--output-path`' }, 'other'] });
    const { text } = await call('run-command', { command: 'get-widget' }, zip);
    expect(text).toContain('`outputDir` wrote no image.');
    expect(text).toContain('see `outputPath`');
    expect(text).toContain('use --output-dir');
    const binary = await call('run-command', { command: 'get-widget' }, ok({ contentType: 'image/png', size: 3, base64: 'QUJD' }));
    expect(binary.text).toBe('binary: image/png, 3 bytes — use `outputPath` to save\n');
    const media = await call('run-command', { command: 'get-widget-images' }, ok({ count: 1, media: [{ path: 'a.png', sizeBytes: 3, base64: 'QUJD' }] }));
    expect(media.text).toContain('1 image(s), 0 KB total — use `outputDir` to extract them to disk (the images are not in this answer)');
  });
});

describe('an argument of the tool that is inside params', () => {
  it.each([
    [{ 'dry-run': true }, 'dryRun'],
    [{ outputPath: 'a.md' }, 'outputPath'],
    [{ '--output-dir': 'images' }, 'outputDir'],
  ])('is refused for %j before the command runs, and the error says where it goes', async (params, name) => {
    const { text, ran } = await call('run-write-command', { command: 'save-widget', params });
    expect(text).toContain(`\`${name}\` is an argument of the tool: give it beside \`params\`, not in it. Nothing ran.`);
    expect(text).toContain('code: unknown_parameter');
    expect(ran).toEqual([]);
  });
});
