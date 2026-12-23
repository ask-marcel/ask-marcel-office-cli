import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import * as folder from './get-drive-special-folder.ts';
import * as photo from './get-my-profile-photo.ts';
import * as reports from './list-my-direct-reports.ts';

type Sent = { readonly path: string; readonly headers?: Readonly<Record<string, string>> };
type Execute = (graph: ReadGraph, params: Record<string, string>) => Promise<Result<unknown, unknown>>;

const run = async (execute: Execute, params: Record<string, string>): Promise<{ readonly sent: ReadonlyArray<Sent>; readonly answer: unknown }> => {
  const sent: Sent[] = [];
  const graph = fakeReadGraph({
    get: async (path, headers) => {
      sent.push({ path, headers });
      return ok({ value: [] });
    },
    getBinary: async (path) => {
      sent.push({ path });
      return ok({ contentType: 'image/jpeg', size: 3, base64: 'AQID' });
    },
  });
  const answer = await execute(graph, params);
  return { sent, answer };
};

describe('the direct reports', () => {
  it('in an order need the header that Graph asks for, and else no header is sent', async () => {
    expect((await run(reports.execute, { orderby: 'displayName' })).sent).toEqual([{ path: '/me/directReports?$orderby=displayName', headers: { ConsistencyLevel: 'eventual' } }]);
    expect((await run(reports.execute, { top: '5' })).sent).toEqual([{ path: '/me/directReports?$top=5', headers: {} }]);
  });

  it('with a wrong option are refused before any request', async () => {
    expect(await run(reports.execute, { top: '0' })).toMatchObject({ sent: [], answer: { ok: false, error: { type: 'validation_error' } } });
  });
});

describe('the special folders of the own OneDrive', () => {
  it('are the six that Graph names, each at its own address', async () => {
    for (const folderName of ['documents', 'photos', 'cameraroll', 'approot', 'music', 'attachments']) {
      expect((await run(folder.execute, { folderName })).sent.map((one) => one.path)).toEqual([`/me/drive/special/${folderName}`]);
    }
  });

  it('are no other names: they are refused before any request', async () => {
    for (const folderName of ['desktop', '', 'photos/../root']) {
      expect(await run(folder.execute, { folderName })).toMatchObject({ sent: [], answer: { ok: false, error: { type: 'validation_error' } } });
    }
  });
});

describe('the own profile photo', () => {
  it('is read with no option', async () => {
    expect(await run(photo.execute, {})).toMatchObject({ sent: [{ path: '/me/photo/$value' }], answer: { ok: true, value: { base64: 'AQID' } } });
  });

  it('takes no option: one that it does not know is refused by its name, before any request', async () => {
    expect(await run(photo.execute, { size: '48x48' })).toMatchObject({
      sent: [],
      answer: { ok: false, error: { type: 'validation_error', message: expect.stringContaining('size') } },
    });
  });
});
