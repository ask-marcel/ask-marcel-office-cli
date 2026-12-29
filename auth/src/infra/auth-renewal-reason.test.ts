import { describe, expect, it } from 'bun:test';
import { sharePointHostUnsafe } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { tenantIdUnsafe } from '@ask-marcel/office-core/domain/tenant-id.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { execute } from '../use-cases/commands/token.ts';
import type { TokenRequest } from '../use-cases/ports/token-issuer.ts';
import type { FetchFn } from './auth.ts';
import { createAuthLadder } from './auth.ts';

// A caller of the token helper must know if a new try can help. When a renewal
// fails, the failure line gives the reason: `refused` when Entra said no, with the
// AADSTS code, and `no_answer` when no usable answer came.

const CACHE_PATH = '/virtual/token-cache.json';

const RENEWABLE: ReadonlyArray<[string, TokenRequest]> = [
  ['basic', { tier: 'basic' }],
  ['Teams chat', { tier: 'chatsvcagg' }],
  ['Teams chat history', { tier: 'ic3' }],
  ['guest', { tier: 'guest', tenant: tenantIdUnsafe('aaaaaaaa-1111-2222-3333-444444444444') }],
  ['SharePoint', { tier: 'sharepoint', host: sharePointHostUnsafe('contoso.sharepoint.com') }],
];

const answering = (status: number, body: string): FetchFn => {
  const answer: FetchFn = async () => new Response(body, { status });
  return answer;
};

const refusing = (error: string, aadsts: string): FetchFn => answering(400, JSON.stringify({ error, error_description: `${aadsts}: No. eyJleaked-secret` }));

const lineOf = async (fetchFn: FetchFn, request: TokenRequest, refreshToken = 'the-refresh-token'): Promise<Readonly<Record<string, unknown>>> => {
  const fs = createFileSystemFake();
  fs.seed(CACHE_PATH, JSON.stringify({ access_token: 'expired', expires_on: 0, refresh_token: refreshToken, chatsvcagg_region: 'emea' }));
  const ladder = createAuthLadder({ cachePath: CACHE_PATH, browserProfileDir: '/virtual/profile', logger: createLoggerFake(), fs, interactive: false, fetchFn });
  const line = await execute(ladder, { request });
  if (line.ok) throw new Error('expected a failure line');
  return line.error;
};

describe('the reason in the failure line of the token helper', () => {
  it.each(RENEWABLE)('says that Entra refused the renewal of the %s token, with its code', async (_name, request) => {
    const line = await lineOf(refusing('invalid_grant', 'AADSTS50173'), request);
    expect(line).toMatchObject({ reason: 'refused', aadsts: 'AADSTS50173' });
    expect(line).not.toHaveProperty('cause');
    expect(JSON.stringify(line)).not.toContain('leaked');
  });

  it.each(RENEWABLE)('says that no answer came for the %s token when there is no network, and to try again', async (_name, request) => {
    const line = await lineOf(async () => Promise.reject(new TypeError('fetch failed')), request);
    expect(line).toMatchObject({ reason: 'no_answer', remedy: expect.stringContaining('Try again') });
    expect(line).not.toHaveProperty('aadsts');
    expect(line).not.toHaveProperty('cause');
  });

  it.each([
    ['the service is down', answering(503, 'Service Unavailable')],
    ['the service is down and names a code', answering(503, JSON.stringify({ error: 'server_error', error_description: 'AADSTS90033: Later.' }))],
    ['Entra asks to wait', answering(429, JSON.stringify({ error: 'temporarily_unavailable' }))],
    ['a page of a network stands between', answering(400, '<html>Sign in to this network</html>')],
    ['a proxy answers with its own page', answering(200, '<html>')],
    ['a proxy answers with its own data', answering(200, '[]')],
  ] satisfies ReadonlyArray<[string, FetchFn]>)('says that no usable answer came when %s', async (_name, fetchFn) => {
    expect(await lineOf(fetchFn, { tier: 'basic' })).toMatchObject({ errorCode: 'not_authenticated', reason: 'no_answer' });
  });

  it('keeps the cause of an ended session, and adds the reason and the code', async () => {
    const line = await lineOf(refusing('invalid_grant', 'AADSTS70043'), { tier: 'basic' });
    expect(line).toMatchObject({ cause: 'session_ended', reason: 'refused', aadsts: 'AADSTS70043' });
  });

  it('says that Entra refused a resource that it does not know', async () => {
    const line = await lineOf(refusing('invalid_resource', 'AADSTS500011'), { tier: 'sharepoint', host: sharePointHostUnsafe('contoso.sharepoint.com') });
    expect(line).toMatchObject({ reason: 'refused', aadsts: 'AADSTS500011' });
  });

  it('gives no code when the refusal of Entra names none', async () => {
    const line = await lineOf(answering(400, JSON.stringify({ error: 'invalid_grant' })), { tier: 'basic' });
    expect(line).toMatchObject({ reason: 'refused' });
    expect(line).not.toHaveProperty('aadsts');
  });

  it('gives no reason when there was nothing to renew', async () => {
    expect(await lineOf(answering(500, ''), { tier: 'basic' }, '')).not.toHaveProperty('reason');
  });
});
