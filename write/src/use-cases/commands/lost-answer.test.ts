import { describe, expect, it } from 'bun:test';
import { networkErrorMessage } from '@ask-marcel/office-core/infra/network-error.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { WriteCommand } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { fakeWriteGraph } from '@ask-marcel/office-core/test-helpers/write-graph-fake.ts';
import { createMailboxFake } from '../../test-helpers/mailbox-fake.ts';
import { meta, schema } from './create-mail-draft.ts';
import { LOOK_FIRST, withLookFirst } from './lost-answer.ts';
import { commands } from './write-commands.ts';

/*
 * When the answer to a request that creates something is lost, the item can be
 * there. The error said "transient; retry once", and a new try made a second
 * draft (review, 2026-12-23).
 */

const lost = (label: string): GraphError => ({ type: 'network_error', message: networkErrorMessage(new DOMException('late', 'TimeoutError'), label, '60s') });
const advice = (look: string): string =>
  `It is not known if Microsoft made the change. Look with \`${look}\` before you try again: a new try can make the same thing a second time.`;

const textOf = (result: Result<unknown, GraphError>): string => (result.ok ? 'no failure' : result.error.message);
const run = async (name: string, graph: WriteGraph, params: Record<string, string>): Promise<Result<unknown, GraphError>> => {
  const command = commands[name];
  if (command === undefined) throw new Error(name);
  return command.execute(graph, params);
};

const DRAFTS = [
  ['create-mail-draft', { subject: 'A', bodyContent: 'B', toRecipients: 'kim.lee@contoso.com' }],
  ['create-reply-draft', { replyToMessageId: 'msg-1', comment: 'Hi' }],
  ['create-forward-draft', { forwardMessageId: 'msg-1', comment: 'Hi', toRecipients: 'kim.lee@contoso.com' }],
] as const;

describe('the first request of a draft command whose answer is lost', () => {
  it.each(DRAFTS)('says to look for the draft before a new try, in %s', async (name, params) => {
    const graph = fakeWriteGraph({ post: async () => err(lost('POST /me/messages')) });
    expect(textOf(await run(name, graph, params))).toBe(`request timed out after 60s (POST /me/messages). ${advice('find-mail-drafts')}`);
  });

  it.each(DRAFTS)('says the same in the recorded run of %s', async (name, params) => {
    const graph = fakeWriteGraph({ post: async () => err(lost('POST /me/messages')) });
    const planned = await commands[name]?.plan?.(graph, params);
    if (planned === undefined || !planned.ok) throw new Error('no plan');
    expect(textOf(await planned.value.apply())).toContain(advice('find-mail-drafts'));
  });

  it('says the same for a gateway that waited too long', async () => {
    const graph = fakeWriteGraph({ post: async () => err({ type: 'api_error', status: 504, message: 'Gateway Timeout' }) });
    expect(textOf(await run('create-mail-draft', graph, DRAFTS[0][1]))).toBe(`Gateway Timeout. ${advice('find-mail-drafts')}`);
  });

  it('says the same for an error with no text', async () => {
    const message =
      'UnknownError: (Graph returned an empty error body — likely a transient backend glitch; retry once. If persistent, capture the failing request URL + body and report.)';
    const graph = fakeWriteGraph({ post: async () => err({ type: 'api_error', status: 500, code: 'UnknownError', message }) });
    const failure = await run('create-mail-draft', graph, DRAFTS[0][1]);
    expect(textOf(failure)).toBe(`${message.replace('; retry once.', '.')}. ${advice('find-mail-drafts')}`);
    expect(failure.ok ? undefined : failure.error).toMatchObject({ status: 500, code: 'UnknownError' });
  });

  it.each([403, 503])('leaves an answer %d of Graph as it is', async (status) => {
    const refused: GraphError = { type: 'api_error', status, code: 'Refused', message: 'Access is denied.' };
    expect(await run('create-mail-draft', fakeWriteGraph({ post: async () => err(refused) }), DRAFTS[0][1])).toEqual(err(refused));
  });
});

describe('the second request of a reply whose answer is lost', () => {
  it('does not say "retry once" beside "a new try would make a second draft"', async () => {
    const mailbox = createMailboxFake();
    const patch: WriteGraph['patch'] = async () => {
      mailbox.edit('draft-1', { subject: 'S' });
      return err(lost('PATCH /me/messages/draft-1'));
    };
    const text = textOf(await run('create-reply-draft', { ...mailbox.graph, patch }, { replyToMessageId: 'msg-1', comment: 'Hi', subject: 'S' }));
    expect(text).toStartWith('request timed out after 60s (PATCH /me/messages/draft-1). The draft draft-1 of this call changed after it was made');
    expect(text).not.toContain('retry once');
  });
});

describe('the commands that create something', () => {
  const failing = fakeWriteGraph({
    get: async () => err(lost('GET /me')),
    post: async () => err(lost('POST /x')),
    postAndWait: async () => err(lost('POST /x')),
    uploadAttachment: async () => err(lost('POST /x')),
    patch: async () => err(lost('PATCH /x')),
  });
  const calling = (member: 'get' | 'post' | 'postAndWait' | 'uploadAttachment' | 'patch'): WriteCommand => ({
    meta,
    schema,
    execute: async (graph) => (graph[member] as (path: string, body: unknown) => Promise<Result<unknown, GraphError>>)('/x', {}),
  });

  it.each(['post', 'postAndWait', 'uploadAttachment'] as const)('each say what to look with when the answer of %s is lost', async (member) => {
    for (const [name, look] of Object.entries(LOOK_FIRST)) {
      expect(textOf(await withLookFirst(name, calling(member)).execute(failing, {}))).toBe(`request timed out after 60s (POST /x). ${advice(look)}`);
    }
  });

  it('keep the advice to try again for a read, and for a change that can run twice', async () => {
    for (const member of ['get', 'patch'] as const) {
      expect(textOf(await withLookFirst('create-mail-draft', calling(member)).execute(failing, {}))).toContain('retry once');
    }
    expect(textOf(await withLookFirst('mark-mail-message', calling('post')).execute(failing, {}))).toContain('retry once');
  });

  // Written out, and not read from the program: a wrong name here sends an agent to a command that is not there.
  it.each([
    ['create-mail-draft', 'find-mail-drafts'],
    ['create-reply-draft', 'find-mail-drafts'],
    ['create-forward-draft', 'find-mail-drafts'],
    ['create-mail-folder', 'list-mail-folders'],
    ['add-mail-draft-attachment', 'list-mail-attachments'],
    ['create-todo-list', 'list-todo-task-lists'],
    ['create-todo-task', 'list-todo-tasks'],
    ['move-todo-task', 'list-todo-tasks'],
    ['apply-todo-ops', 'list-todo-tasks'],
    ['add-todo-task-step', 'get-todo-task'],
    ['add-todo-linked-resource', 'list-todo-linked-resources'],
    ['add-todo-task-attachment', 'list-todo-task-attachments'],
    ['create-calendar-draft', 'list-calendar-view'],
    ['add-calendar-draft-attachment', 'list-calendar-event-attachments'],
    ['create-planner-bucket', 'list-plan-buckets'],
    ['create-planner-task', 'list-plan-tasks'],
    ['create-drive-folder', 'list-folder-files'],
    ['copy-drive-item', 'list-folder-files'],
  ])('say after %s to look with %s', (name, look) => {
    expect(LOOK_FIRST[name]).toBe(look);
  });

  it('have no plan when the command has none, and pass on a plan that fails', async () => {
    expect(Object.hasOwn(withLookFirst('create-mail-draft', calling('post')), 'plan')).toBe(false);
    const refused = err<GraphError>({ type: 'validation_error', message: 'No.' });
    expect(await withLookFirst('create-mail-draft', { ...calling('post'), plan: async () => refused }).plan?.(failing, {})).toEqual(refused);
  });

  it('are all named: each command that creates, adds or copies, and the To Do ones that copy a task', () => {
    const creating = Object.keys(commands).filter((name) => /^(?:create|add|copy)-/.test(name));
    // A second try of these three makes nothing twice: a file or a link has its
    // address as its key, and a second checklist item of the same title is refused.
    const safe = new Set(['add-planner-task-file', 'add-planner-task-link', 'add-planner-checklist-item']);
    expect(Object.keys(LOOK_FIRST).toSorted((a, b) => a.localeCompare(b))).toEqual(
      [...creating.filter((name) => !safe.has(name)), 'move-todo-task', 'apply-todo-ops'].toSorted((a, b) => a.localeCompare(b))
    );
  });

  it('give a good answer as it is', async () => {
    const graph = fakeWriteGraph({ post: async () => ok({ id: 'draft-1' }) });
    expect(await withLookFirst('create-mail-draft', calling('post')).execute(graph, {})).toEqual(ok({ id: 'draft-1' }));
  });
});
