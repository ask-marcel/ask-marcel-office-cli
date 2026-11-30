import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { fakeWriteGraph } from '@ask-marcel/office-core/test-helpers/write-graph-fake.ts';
import { switchesAllOn } from '../test-helpers/switch-store-fake.ts';
import { buildWriteCli } from './write-program.ts';

/*
 * `config` in the docs of the write CLI (ADR 0006): the top-level help, the
 * manifest of help-json and the page of `docs config`.
 */

const run = async (...args: string[]): Promise<string> => {
  const original = process.stdout.write.bind(process.stdout);
  let captured = '';
  process.stdout.write = (chunk: string | Uint8Array): boolean => {
    captured += typeof chunk === 'string' ? chunk : new TextDecoder().decode(chunk);
    return true;
  };
  try {
    const program = buildWriteCli({ graph: fakeWriteGraph(), logger: createLoggerFake(), fs: createFileSystemFake(), switches: switchesAllOn(), version: '1.0.0' });
    await program.parseAsync(['node', 'ask-marcel-office-write', ...args]).catch(() => undefined);
  } finally {
    process.stdout.write = original;
  }
  return captured;
};

describe('the docs of config', () => {
  it('lists config in the top-level help, in help-json and in docs', async () => {
    expect((await run('help')).split('\n').some((line) => line.startsWith('  config '))).toBe(true);
    const manifest = JSON.parse(await run('help-json')) as { readonly commands: ReadonlyArray<{ readonly name: string; readonly category: string }> };
    expect(manifest.commands.find((entry) => entry.name === 'config')?.category).toBe('lifecycle');
    expect(await run('docs', 'config')).toStartWith('# `config`');
  });
});
