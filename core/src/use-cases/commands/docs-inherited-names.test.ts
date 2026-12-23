import { describe, expect, it } from 'bun:test';
import { fakeCommandPackage } from '../../test-helpers/command-package-fake.ts';
import { renderSingleCommand } from './docs-builders.ts';

// The docs of `constructor` crashed: each object has that name from its
// prototype, and the lookup took it for a command (MCP audit 2026-12-23, G6).

describe('the docs of a name that each object inherits', () => {
  it.each(['constructor', 'toString', '__proto__', 'hasOwnProperty'])('are refused for %s as for any unknown command', (name) => {
    const page = renderSingleCommand(fakeCommandPackage(), name);
    expect(page).toMatchObject({ ok: false, error: { type: 'unknown_command', name } });
  });
});
