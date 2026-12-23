import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { ok } from '../domain/result.ts';
import { fakeCommand, fakeCommandPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import { createLoggerFake } from '../test-helpers/logger-fake.ts';
import type { CommandPackage } from '../use-cases/commands/command-package.ts';
import { buildCliShell } from './cli-shell.ts';
import { buildMcpShell } from './mcp-shell.ts';

/*
 * QA 2026-11-26, P2-1: an image command printed 6 MB of base64 on stdout. The
 * two shells (CLI in each output mode, MCP tool) refuse a media answer whose
 * images total more than 1 MB of base64, unless --output-dir takes the images.
 */

const REFUSAL =
  '--output-dir: get-widget-images returned 3 images with 1.5 MB of inline base64 in total, more than the limit of 1 MB for one answer. Run the command again with `--output-dir <dir>` to write the images to disk: each image then has `savedTo` in the place of `base64`.';

const imagesOf = (base64Length: number): CommandPackage => {
  const media = ['image1', 'image2', 'image3'].map((name) => ({ path: `ppt/media/${name}.png`, contentType: 'image/png', sizeBytes: 3, base64: 'A'.repeat(base64Length) }));
  const images = { ...fakeCommand({ summary: 'Extract the widget images.', producesMedia: true, options: [] }), execute: async () => ok({ count: media.length, media }) };
  return fakeCommandPackage({ registry: { 'get-widget-images': images } });
};

const captureStdout = async (run: () => Promise<unknown>): Promise<string> => {
  const original = process.stdout.write.bind(process.stdout);
  let out = '';
  process.stdout.write = (chunk: string | Uint8Array): boolean => {
    out += typeof chunk === 'string' ? chunk : new TextDecoder().decode(chunk);
    return true;
  };
  try {
    await run().catch(() => undefined);
  } finally {
    process.stdout.write = original;
  }
  return out;
};

const runCli = (commandPackage: CommandPackage, args: ReadonlyArray<string>, fs = createFileSystemFake()): Promise<string> => {
  const cli = buildCliShell({ commandPackage, graph: fakeGraphClient(), logger: createLoggerFake(), fs, version: '1.2.3' });
  return captureStdout(() => cli.parseAsync(['node', 'widget-cli', ...args]));
};

const callMcp = async (
  commandPackage: CommandPackage,
  args: Record<string, unknown>,
  fs = createFileSystemFake()
): Promise<{ readonly text: string; readonly isError: boolean }> => {
  const server = buildMcpShell({ commandPackage, graph: fakeGraphClient(), fs, version: '1.2.3' });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  const result = (await client.callTool({ name: 'run-command', arguments: { command: 'get-widget-images', ...args } })) as {
    readonly content: ReadonlyArray<{ readonly text?: string }>;
    readonly isError?: boolean;
  };
  return { text: result.content.map((part) => part.text ?? '').join(''), isError: result.isError === true };
};

describe('an image command that answers 1.5 MB of base64 with no --output-dir', () => {
  const large = imagesOf(500_000);

  it('is refused in JSON mode with the code inline_too_large, the total size and the number of images', async () => {
    const out = await runCli(large, ['--output', 'json', 'get-widget-images']);
    expect(JSON.parse(out)).toEqual({ ok: false, error: REFUSAL, errorCode: 'inline_too_large' });
  });

  it('names one image as one image, with its size (the 6 MB attachment of the QA run)', async () => {
    const media = [{ path: 'ppt/media/image1.png', contentType: 'image/png', sizeBytes: 3, base64: 'A'.repeat(6_139_000) }];
    const one = fakeCommandPackage({ registry: { 'get-widget-images': { ...fakeCommand({ producesMedia: true, options: [] }), execute: async () => ok({ count: 1, media }) } } });
    const answer = JSON.parse(await runCli(one, ['--output', 'json', 'get-widget-images'])) as { readonly error: string };
    expect(answer.error).toStartWith('--output-dir: get-widget-images returned 1 image with 6.1 MB of inline base64 in total, more than the limit of 1 MB for one answer.');
  });

  it('is refused in raw JSON mode, and no base64 goes to stdout', async () => {
    const out = await runCli(large, ['--output', 'raw-json', 'get-widget-images']);
    expect(out.length).toBeLessThan(2_000);
    expect(out).toContain('inline_too_large');
    expect(out).not.toContain('AAAA');
  });

  it('is refused in text mode with the same words', async () => {
    const out = await runCli(large, ['get-widget-images']);
    expect(out).toStartWith(`error: ${REFUSAL}\ncode: inline_too_large\n`);
  });

  it('is refused on the MCP tool in the words of MCP, and no base64 goes to the client', async () => {
    const answer = await callMcp(large, {});
    expect(answer.isError).toBe(true);
    expect(answer.text).toContain('`outputDir`: get-widget-images returned 3 images with 1.5 MB of inline base64 in total, more than the limit of 1 MB for one answer.');
    expect(answer.text).toContain('inline_too_large');
    expect(answer.text.length).toBeLessThan(2_000);
  });
});

describe('an image command that answers 1.5 MB of base64 with --output-dir', () => {
  const large = imagesOf(500_000);

  it('writes the three images from the CLI and prints savedTo for each one', async () => {
    const fs = createFileSystemFake();
    const out = await runCli(large, ['--output', 'json', '--output-dir', '/work/media', 'get-widget-images'], fs);
    const answer = JSON.parse(out) as { readonly ok: boolean; readonly data: { readonly media: ReadonlyArray<{ readonly savedTo?: string; readonly base64?: string }> } };
    expect(answer.ok).toBe(true);
    expect(answer.data.media.map((item) => item.savedTo)).toEqual(['/work/media/ppt_media_image1.png', '/work/media/ppt_media_image2.png', '/work/media/ppt_media_image3.png']);
    expect(answer.data.media.every((item) => item.base64 === undefined)).toBe(true);
    expect(fs.has('/work/media/ppt_media_image3.png')).toBe(true);
  });

  it('writes the three images from the MCP tool with its outputDir input', async () => {
    const fs = createFileSystemFake();
    const answer = await callMcp(large, { outputDir: '/work/media' }, fs);
    expect(answer.isError).toBe(false);
    expect(answer.text).not.toContain('AAAA');
    expect(fs.has('/work/media/ppt_media_image1.png')).toBe(true);
  });
});

describe('an image command that answers less than 1 MB of base64 with no --output-dir', () => {
  it('prints its images inline in JSON mode, as before', async () => {
    const out = await runCli(imagesOf(300_000), ['--output', 'json', 'get-widget-images']);
    const answer = JSON.parse(out) as { readonly ok: boolean; readonly data: { readonly count: number; readonly media: ReadonlyArray<{ readonly base64: string }> } };
    expect(answer.ok).toBe(true);
    expect(answer.data.count).toBe(3);
    expect(answer.data.media.map((item) => item.base64.length)).toEqual([300_000, 300_000, 300_000]);
  });
});
