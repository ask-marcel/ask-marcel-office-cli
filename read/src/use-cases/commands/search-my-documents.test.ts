import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { paginationHintFor } from '@ask-marcel/office-core/use-cases/commands/docs-render.ts';
import { execute, meta } from './search-my-documents.ts';

describe('a search in the own OneDrive', () => {
  it('sends the words as one text, also with a quote or a sign of the address', async () => {
    const paths: string[] = [];
    const graph = fakeReadGraph({
      get: async (path) => {
        paths.push(path);
        return ok({ value: [] });
      },
    });

    await execute(graph, { query: "Anna's Q1 & Q2" });

    expect(paths).toEqual(["/me/drive/search(q='Anna''s%20Q1%20%26%20Q2')"]);
  });

  it('sends no $skip, which Graph refuses here, and its help says so', async () => {
    const paths: string[] = [];
    const graph = fakeReadGraph({
      get: async (path) => {
        paths.push(path);
        return ok({ value: [] });
      },
    });

    await execute(graph, { query: 'offer', skip: '10', top: '5' });

    expect(paths).toEqual(["/me/drive/search(q='offer')?$top=5"]);
    expect(paginationHintFor(meta.paginationStrategy)).toContain('$skip is not supported');
  });
});
