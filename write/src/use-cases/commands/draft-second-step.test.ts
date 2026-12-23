import { describe, expect, it } from 'bun:test';
import { runRegistryCommand } from '@ask-marcel/office-core/composition/run-registry-command.ts';
import type { RunRegistryCommandFailure } from '@ask-marcel/office-core/composition/run-registry-command.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { RunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { undoRun } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { createMailboxFake } from '../../test-helpers/mailbox-fake.ts';
import type { MailboxFake } from '../../test-helpers/mailbox-fake.ts';
import { commands, undoHandlers } from './write-commands.ts';

/*
 * A reply or a forward makes its draft with one request and finishes it with a
 * second one. When the second one failed, or when the thread was plain text and
 * the comment HTML, the command answered an error and left the empty draft in
 * Drafts, and an agent that tried again made a second one (2026-12-23).
 */

const RUN = '20261223T090507Z-0a1b2c3d';
const NOW = new Date('2026-12-23T09:05:07.000Z');
const HTML_BODY = { contentType: 'html', content: '<html><body><div id="divRplyFwdMsg">the original</div></body></html>' };
const TEXT_QUOTE = '\r\n________________________________\r\nFrom: Robin Chen\r\nSent: Monday\r\n\r\nif a < b & c:\r\n  sum   12\r\n x\ty';
const DENIED: GraphError = { type: 'api_error', status: 429, code: 'TooManyRequests', message: 'Too many requests', retryAfterSeconds: 7 };

const CASES = [
  ['a reply to all', 'create-reply-draft', { replyToMessageId: 'msg-1' }],
  ['a reply to the sender', 'create-reply-draft', { replyToMessageId: 'msg-1', replyAll: 'false' }],
  ['a forward', 'create-forward-draft', { forwardMessageId: 'msg-1', toRecipients: 'kim.lee@contoso.com' }],
] as const;

// The mailbox fake, with the body that Graph puts in a new reply or forward.
const mailboxWith = (body: unknown): MailboxFake => {
  const mailbox = createMailboxFake();
  const post: WriteGraph['post'] = async (path) => mailbox.graph.post(path, { body });
  return { ...mailbox, graph: { ...mailbox.graph, post } };
};

const run = async (graph: WriteGraph, name: string, params: Record<string, string>, journal: RunJournalFake): Promise<Result<unknown, RunRegistryCommandFailure>> => {
  const command = commands[name];
  if (command === undefined) throw new Error(name);
  return runRegistryCommand(
    {
      graph,
      fs: createFileSystemFake(),
      commandPackage: { registry: commands, binName: 'ask-marcel-office-write' },
      runs: { journal, now: () => NOW, randomSuffix: () => '0a1b2c3d' },
    },
    { name, command, params, surface: 'cli', dryRun: false }
  );
};

const failureOf = (result: Result<unknown, RunRegistryCommandFailure>): RunRegistryCommandFailure => (result.ok ? { message: 'no failure' } : result.error);
const contentOf = (mailbox: MailboxFake): unknown => mailbox.messages.get('draft-1')?.['body'];

describe.each(CASES)('an HTML comment on a plain-text thread, in %s', (_label, name, params) => {
  const html = { ...params, comment: '<p>Hello <b>all</b></p>', bodyContentType: 'HTML' };

  it('makes an HTML draft with the comment above the quoted text, each character of it kept', async () => {
    const mailbox = mailboxWith({ contentType: 'text', content: TEXT_QUOTE });
    const made = await run(mailbox.graph, name, html, createRunJournalFake());
    expect(made.ok).toBe(true);
    expect(contentOf(mailbox)).toEqual({
      contentType: 'HTML',
      content:
        '<html><body><p>Hello <b>all</b></p><div id="divRplyFwdMsg"><br>________________________________<br>From: Robin Chen<br>Sent: Monday<br><br>if a &lt; b &amp; c:<br>&nbsp; sum&nbsp;&nbsp; 12<br>&nbsp;x&nbsp;&nbsp;&nbsp; y</div></body></html>',
    });
  });

  it('makes a draft whose comment can be changed later, with the quote kept', async () => {
    const mailbox = mailboxWith({ contentType: 'text', content: TEXT_QUOTE });
    await run(mailbox.graph, name, html, createRunJournalFake());
    const updated = await run(mailbox.graph, 'update-mail-draft', { messageId: 'draft-1', comment: '<p>New</p>', bodyContentType: 'HTML' }, createRunJournalFake());
    expect(updated.ok).toBe(true);
    const content = JSON.stringify(contentOf(mailbox));
    expect([content.includes('<p>New</p>'), content.includes('Hello'), content.includes('From: Robin Chen')]).toEqual([true, false, true]);
  });

  it('marks no quote when the draft of Graph is empty', async () => {
    const mailbox = mailboxWith({ contentType: 'text', content: '\r\n' });
    await run(mailbox.graph, name, html, createRunJournalFake());
    expect(contentOf(mailbox)).toEqual({ contentType: 'HTML', content: '<html><body><p>Hello <b>all</b></p></body></html>' });
  });

  it('gives a run id, and its undo takes the draft back', async () => {
    const mailbox = mailboxWith({ contentType: 'text', content: TEXT_QUOTE });
    const journal = createRunJournalFake();
    const made = await run(mailbox.graph, name, html, journal);
    expect(made.ok ? made.value : undefined).toMatchObject({ runId: RUN, changes: [{ after: { messageId: 'draft-1', changeKey: 'draft-1-v2' } }] });
    const undone = await undoRun({ journal, graph: mailbox.graph, handlers: undoHandlers, now: () => NOW }, RUN, true);
    expect(undone.ok ? undone.value.changes.map((change) => change.status) : []).toEqual(['undone']);
    expect(mailbox.messages.size).toBe(0);
  });
});

describe.each(CASES)('a second request that fails, in %s', (_label, name, params) => {
  const requests = [
    ['the HTML comment', { ...params, comment: '<p>Hi</p>', bodyContentType: 'HTML' }],
    ['the subject', { ...params, comment: 'Hi', subject: 'Figures' }],
  ] as const;

  it.each(requests)('takes its own new draft back when it cannot write %s, and says that a new try is safe', async (_what, given) => {
    const mailbox = mailboxWith(HTML_BODY);
    const journal = createRunJournalFake();
    const failure = failureOf(await run({ ...mailbox.graph, patch: async () => err(DENIED) }, name, given, journal));
    expect(failure).toEqual({
      code: 'TooManyRequests',
      source: 'graph',
      retryAfterSeconds: 7,
      message: 'Too many requests. The unfinished draft of this call was moved to Deleted Items, so a new try makes no second draft.',
    });
    expect(mailbox.messages.size).toBe(0);
    expect(mailbox.calls.slice(1)).toEqual(['GET /me/messages/draft-1?$select=isDraft,changeKey', 'DELETE /me/messages/draft-1']);
    expect(journal.records.size).toBe(0);
  });

  const KEPT =
    'The draft draft-1 of this call can still be in Drafts, unfinished. A new try would make a second draft, so delete this one first: `delete-mail-draft --message-id draft-1`, or delete it in Outlook.';
  const failing = { ...params, comment: 'Hi', subject: 'Figures' };

  const doubts: ReadonlyArray<readonly [string, (mailbox: MailboxFake) => Partial<WriteGraph>]> = [
    // A timeout after Graph made the change, or a person who has the draft open.
    [
      'has changed since it was made',
      (mailbox) => ({
        patch: async () => {
          mailbox.edit('draft-1', { subject: 'Changed' });
          return err(DENIED);
        },
      }),
    ],
    [
      'is not a draft any more',
      (mailbox) => ({
        patch: async () => {
          const draft = mailbox.messages.get('draft-1');
          if (draft !== undefined) mailbox.messages.set('draft-1', { ...draft, isDraft: false });
          return err(DENIED);
        },
      }),
    ],
    ['cannot be read', () => ({ patch: async () => err(DENIED), get: async () => err({ type: 'network_error', message: 'offline' }) })],
    ['cannot be deleted', () => ({ patch: async () => err(DENIED), delete: async () => err({ type: 'network_error', message: 'offline' }) })],
    [
      'came with no changeKey',
      (mailbox) => ({
        patch: async () => err(DENIED),
        post: async (path, body) => {
          await mailbox.graph.post(path, body);
          return ok({ id: 'draft-1', isDraft: true });
        },
      }),
    ],
  ];

  it.each(doubts)('leaves the draft and names it with the next step when it %s', async (_why, faults) => {
    const mailbox = mailboxWith(HTML_BODY);
    const failure = failureOf(await run({ ...mailbox.graph, ...faults(mailbox) }, name, failing, createRunJournalFake()));
    expect(failure).toEqual({ code: 'TooManyRequests', source: 'graph', retryAfterSeconds: 7, message: `Too many requests. ${KEPT}` });
    expect([...mailbox.messages.keys()]).toEqual(['draft-1']);
    expect(mailbox.calls).not.toContain('DELETE /me/messages/draft-1');
  });

  it('takes the draft back when its body cannot be read, and keeps the end of the sentence of the error', async () => {
    const mailbox = mailboxWith(undefined);
    const failure = failureOf(await run(mailbox.graph, name, { ...params, comment: '<p>Hi</p>', bodyContentType: 'HTML' }, createRunJournalFake()));
    expect(failure.code).toBe('draft_body_unreadable');
    expect(failure.message).toBe(
      'The body of the new draft could not be read, so your text was not written into it. The unfinished draft of this call was moved to Deleted Items, so a new try makes no second draft.'
    );
    expect(mailbox.messages.size).toBe(0);
  });
});
