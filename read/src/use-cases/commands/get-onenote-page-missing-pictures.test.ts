import { describe, expect, it } from 'bun:test';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { CONVERTERS } from '../../infra/converters.ts';
import { createExecute } from './get-onenote-page-as-markdown.ts';

const resource = (id: string): string => `https://graph.microsoft.com/v1.0/me/onenote/resources/${id}/$value`;
const image = (id: string, more = ''): string => `<p>before ${id}</p><img width="10" src="${resource(id)}" ${more}/>`;
const PICTURE = { contentType: 'image/png', size: 3, base64: 'AQID' };
const REFUSED: GraphError = { type: 'api_error', status: 403, message: 'accessDenied: no', code: 'accessDenied' };
const BUSY: GraphError = { type: 'api_error', status: 429, message: 'TooManyRequests: slow down', retryAfterSeconds: 7 };

// The page as Graph gives it, and what Graph answers for each of its resources.
const read = async (html: string, answers: Readonly<Record<string, Result<unknown, GraphError>>>, params: Record<string, string> = {}): Promise<Record<string, unknown>> => {
  const graph = fakeReadGraph({
    get: async () => ok({ title: 'Plan' }),
    getBinary: async (path) => {
      const id = /resources\/(\w+)\//.exec(path)?.[1];
      return id === undefined ? ok({ contentType: 'text/html', size: html.length, text: html }) : (answers[id] ?? ok(PICTURE));
    },
  });
  const done = await createExecute(CONVERTERS)(graph, { onenotePageId: 'p1', ...params });
  if (!done.ok) throw new Error(done.error.message);
  return done.value as Record<string, unknown>;
};

describe('the pictures that a OneNote page is read without', () => {
  it('have no field when each picture came, so the answer is the one of before', async () => {
    expect(Object.keys(await read(image('a'), {}))).toEqual(['contentType', 'size', 'text']);
  });

  it('are named one by one, each with its reason and a refusal with its error, and the text keeps their addresses', async () => {
    const page = await read(image('a') + image('b') + image('c') + image('d') + image('e'), {
      a: err(REFUSED),
      b: ok({ ...PICTURE, size: 2_000_001 }),
      c: ok({ contentType: 'application/pdf', size: 3, base64: 'AQID' }),
      d: err(BUSY),
    });

    expect(page['missing']).toEqual([
      { part: 'picture', reason: 'refused', name: resource('a'), error: REFUSED },
      { part: 'picture', reason: 'too-large', name: resource('b') },
      { part: 'picture', reason: 'not-a-picture', name: resource('c') },
      { part: 'picture', reason: 'refused', name: resource('d'), error: BUSY },
    ]);
    for (const id of ['a', 'b', 'c', 'd']) expect(page['text']).toContain(resource(id));
    expect(page['text']).toContain('data:image/png;base64,AQID');
  });

  it('are named too when the page has the address between single quotes', async () => {
    expect((await read(image('a').replaceAll('"', "'"), { a: err(REFUSED) }))['missing']).toEqual([{ part: 'picture', reason: 'refused', name: resource('a'), error: REFUSED }]);
  });

  it('are said once for a picture that the page shows two times', async () => {
    expect((await read(image('a') + image('a'), { a: err(REFUSED) }))['missing']).toHaveLength(1);
  });

  it('do not count the full-size copy that OneNote names beside a picture, which the text never shows', async () => {
    const page = await read(image('a', `data-fullres-src="${resource('big')}" data-src-type="image/png"`), { big: err(REFUSED) });

    expect(page['missing']).toBeUndefined();
    expect(page['text']).toContain('data:image/png;base64,AQID');
  });

  it('are named when the answer for a picture has no bytes', async () => {
    expect((await read(image('a'), { a: ok({ '@microsoft.graph.downloadUrl': 'https://files.example/a' }) }))['missing']).toEqual([
      { part: 'picture', reason: 'refused', name: resource('a') },
    ]);
  });

  it('are named beside the metadata too', async () => {
    const page = await read(image('a'), { a: err(REFUSED) }, { includeMetadata: 'true' });

    expect(page['text']).toContain('## OneNote metadata');
    expect(page['missing']).toHaveLength(1);
  });

  it('are not named when the caller asked for no pictures', async () => {
    expect((await read(image('a'), { a: err(REFUSED) }, { inlineImages: 'false' }))['missing']).toBeUndefined();
  });
});
