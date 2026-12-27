import { describe, expect, it } from 'bun:test';
import { ok } from '../../domain/result.ts';
import { fakeCommand } from '../../test-helpers/command-package-fake.ts';
import { fakeWriteGraph } from '../../test-helpers/write-graph-fake.ts';
import { writeCommandOf } from './command-graph.ts';
import type { WriteCommand } from './command-types.ts';
import type { WorkNotes } from './work-notes.ts';
import type { WritePlan } from './write-plan.ts';

/* The plan of a write command, bound to the graph of its run. */

const bound = async (plan: Partial<WritePlan>): Promise<object> => {
  const full: WritePlan = { changes: [], apply: async () => ok({ value: {}, changes: [] }), ...plan };
  const command = writeCommandOf({ ...(fakeCommand({ effect: 'draft' }) as WriteCommand), plan: async () => ok(full) });
  const planned = await command.plan?.(fakeWriteGraph(), {});
  return planned?.ok === true ? planned.value : {};
};

describe('the plan of a write command', () => {
  it('has the items that it passes over only when there are some', async () => {
    const skipped = [{ target: '/x', before: {}, reason: 'gone' }];
    expect(Object.keys(await bound({}))).toEqual(['changes', 'apply']);
    expect(await bound({ skipped })).toMatchObject({ skipped });
  });

  it('gives the notes of the run to its writes', async () => {
    const seen: unknown[] = [];
    const notes: WorkNotes = async () => ok(undefined as never);
    const plan = (await bound({
      apply: async (_graph, given) => {
        seen.push(given);
        return ok({ value: {}, changes: [] });
      },
    })) as { readonly apply: (notes: WorkNotes) => Promise<unknown> };
    await plan.apply(notes);
    expect(seen).toEqual([notes]);
  });
});
