import { describe, expect, it } from 'bun:test';
import { z } from 'zod';
import { toolInput } from './mcp-tool-input.ts';

// The error gave each wrong name back whole, so a name of 2 MB made an answer
// of 2 MB (review of the strict arguments, 2026-12-23).

const refusal = (args: Record<string, unknown>): string => {
  const parsed = toolInput({ dryRun: z.boolean().optional() }).safeParse(args);
  return parsed.success ? 'accepted' : parsed.error.issues.map((issue) => issue.message).join('\n');
};

describe('the error on a wrong argument', () => {
  it('cuts a name after 60 characters', () => {
    expect(refusal({ ['x'.repeat(2_000_000)]: 1 })).toBe(`\`${'x'.repeat(60)}…\` is not an argument of this tool, so nothing ran. The arguments are \`dryRun\`.`);
    expect(refusal({ ['x'.repeat(60)]: 1 })).toStartWith(`\`${'x'.repeat(60)}\` is not`);
  });

  it('names ten arguments at most, and counts the others', () => {
    const many = Object.fromEntries(Array.from({ length: 5_000 }, (_, i) => [`zz${i}`, 1]));
    expect(refusal(many)).toStartWith('`zz0`, `zz1`, `zz2`, `zz3`, `zz4`, `zz5`, `zz6`, `zz7`, `zz8`, `zz9` and 4990 more are not arguments of this tool, so nothing ran.');
    const ten = Object.fromEntries(Array.from({ length: 10 }, (_, i) => [`zz${i}`, 1]));
    expect(refusal(ten)).toContain('`zz9` are not arguments of this tool');
  });
});
