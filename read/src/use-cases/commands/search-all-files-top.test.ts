import { describe, expect, it } from 'bun:test';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphClient, GraphError } from '../../infra/graph-client.ts';
import { fakeGraphClient } from '@ask-marcel/office-core/test-helpers/graph-client-fake.ts';
import { execute, meta } from './search-all-files.ts';

/*
 * QA 2026-11-26, R-2: a common word gave 4,880 files and 6 MB in 37 seconds,
 * because the command had no limit below its 25 pages. `--top` (1 to 5000,
 * default 100) stops the paging, and the answer says when the index has more.
 */

const NOTE = 'The index has more files than this answer. Give a larger `--top` (the maximum is 5000) or a narrower `--query`.';

type Page = { readonly from: number; readonly size: number };

// An index of `total` files, served 200 a page. `asked` records each page request.
const indexOf = (total: number, asked: Array<Page> = []): GraphClient =>
  fakeGraphClient({
    post: async (_path, body): Promise<Result<unknown, GraphError>> => {
      const { from, size } = (body as { requests: ReadonlyArray<Page> }).requests[0] ?? { from: 0, size: 200 };
      asked.push({ from, size });
      const end = Math.min(from + size, total);
      const hits = Array.from({ length: Math.max(end - from, 0) }, (_, index) => ({
        hitId: `hit-${from + index + 1}`,
        resource: { id: `f${from + index + 1}`, name: `file-${from + index + 1}.docx`, webUrl: `https://example.test/${from + index + 1}`, parentReference: { driveId: 'd1' } },
      }));
      return ok({ value: [{ hitsContainers: [{ moreResultsAvailable: end < total, hits }] }] });
    },
  });

type Answer = { readonly value: ReadonlyArray<{ readonly id: string }>; readonly count: number; readonly truncated?: boolean; readonly note?: string };

const search = async (graph: GraphClient, params: Record<string, string>): Promise<Answer> => {
  const result = await execute(graph, params);
  if (!result.ok) throw new Error(`search-all-files failed: ${result.error.message}`);
  return result.value as Answer;
};

describe('search-all-files with no --top', () => {
  it('answers the first 100 files of a large index after one page, and says that the index has more', async () => {
    const asked: Array<Page> = [];
    const answer = await search(indexOf(4_880, asked), { query: 'report' });
    expect(answer.count).toBe(100);
    expect(answer.value).toHaveLength(100);
    expect(answer.value[0]?.id).toBe('f1');
    expect(answer.value[99]?.id).toBe('f100');
    expect(answer.truncated).toBe(true);
    expect(answer.note).toBe(NOTE);
    expect(asked).toEqual([{ from: 0, size: 200 }]);
  });

  it('answers all the files of a small index, with no truncated flag and no note', async () => {
    const answer = await search(indexOf(40), { query: 'report' });
    expect(answer).toEqual({ value: answer.value, count: 40 });
    expect(answer.value).toHaveLength(40);
  });

  it('is not truncated when the index has exactly 100 files', async () => {
    const answer = await search(indexOf(100), { query: 'report' });
    expect(answer.count).toBe(100);
    expect(answer.truncated).toBeUndefined();
    expect(answer.note).toBeUndefined();
  });

  it('is truncated when the index has 101 files', async () => {
    const answer = await search(indexOf(101), { query: 'report' });
    expect(answer.count).toBe(100);
    expect(answer.truncated).toBe(true);
  });
});

describe('search-all-files --top', () => {
  it('reads pages until it has --top files, then stops', async () => {
    const asked: Array<Page> = [];
    const answer = await search(indexOf(4_880, asked), { query: 'report', top: '250' });
    expect(answer.count).toBe(250);
    expect(answer.value[249]?.id).toBe('f250');
    expect(answer.truncated).toBe(true);
    expect(answer.note).toBe(NOTE);
    expect(asked.map((page) => page.from)).toEqual([0, 200]);
  });

  it('says that the index has more when a full page gives exactly --top files', async () => {
    const asked: Array<Page> = [];
    const answer = await search(indexOf(4_880, asked), { query: 'report', top: '200' });
    expect(answer.count).toBe(200);
    expect(answer.truncated).toBe(true);
    expect(asked).toHaveLength(1);
  });

  it('is not truncated when the last page of the index gives exactly --top files', async () => {
    const answer = await search(indexOf(400), { query: 'report', top: '400' });
    expect(answer.count).toBe(400);
    expect(answer.truncated).toBeUndefined();
    expect(answer.note).toBeUndefined();
  });

  it('keeps one file with --top 1, with each field of the file as the index gave it', async () => {
    const answer = await search(indexOf(3), { query: 'report', top: '1' });
    expect(answer).toEqual({
      value: [{ id: 'f1', name: 'file-1.docx', webUrl: 'https://example.test/1', parentReference: { driveId: 'd1' } }],
      count: 1,
      truncated: true,
      note: NOTE,
    } as unknown as Answer);
  });

  it('takes 5000, its maximum, and reads the 25 pages of a larger index', async () => {
    const asked: Array<Page> = [];
    const answer = await search(indexOf(6_000, asked), { query: 'report', top: '5000' });
    expect(answer.count).toBe(5_000);
    expect(answer.truncated).toBe(true);
    expect(asked).toHaveLength(25);
  });

  it.each(['0', '5001', '-1', '1.5', 'ten', '', '05'])('refuses --top %p: it is a whole number from 1 to 5000', async (top) => {
    const result = await execute(indexOf(10), { query: 'report', top });
    expect(result).toEqual(err({ type: 'validation_error', message: '--top must be a whole number from 1 to 5000' }));
  });
});

describe('search-all-files when the sweep stops before --top', () => {
  it('gives the note with the truncated flag when a later page fails', async () => {
    const graph = fakeGraphClient({
      post: async (_path, body): Promise<Result<unknown, GraphError>> => {
        const { from } = (body as { requests: ReadonlyArray<Page> }).requests[0] ?? { from: 0 };
        if (from > 0) return err({ type: 'api_error', status: 500, message: 'boom' });
        return ok({ value: [{ hitsContainers: [{ moreResultsAvailable: true, hits: [{ hitId: 'h1', resource: { id: 'f1' } }] }] }] });
      },
    });
    expect(await search(graph, { query: 'report' })).toEqual({ value: [{ id: 'f1' }], count: 1, truncated: true, note: NOTE });
  });
});

describe('the docs of search-all-files', () => {
  it('give --top as an option, in the summary, in the answer shape and in the example', () => {
    const top = meta.options.find((option) => option.name === 'top');
    expect(top).toEqual({
      name: 'top',
      key: 'top',
      required: false,
      description:
        'The maximum number of files in the answer: a whole number from 1 to 5000 (default 100). The command stops paging when it has this many files. When the index has more, the answer has `truncated: true` and a `note`.',
    });
    expect(meta.summary).toContain('`--top` (1 to 5000, default 100)');
    expect(meta.summary).not.toContain('until exhausted');
    expect(meta.responseShape).toContain('note?: string');
    expect(meta.example).toBe("{read-bin} search-all-files --query 'q1 budget filetype:xlsx' --top 50");
  });
});
