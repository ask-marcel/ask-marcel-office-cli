import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createLocalBytesFake, UTF8_BOM, utf8Bytes } from '../../test-helpers/local-bytes-fake.ts';
import { createMailboxFake } from '../../test-helpers/mailbox-fake.ts';
import type { MailboxFake, Message } from '../../test-helpers/mailbox-fake.ts';
import { runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';
import { commands } from './write-commands.ts';

/*
 * `--comment-file` on update-mail-draft: the reply text above the quote comes
 * from a local UTF-8 file, for a text too long for a command line. It stands in
 * for --comment, so the quote stays as it is. `--body-file` on the same command
 * stands in for --body-content and replaces the whole body.
 */

const QUOTE = '<div id="divRplyFwdMsg">From: Kim Lee</div><div>The first mail.</div>';
const THREADED: Message = {
  id: 'd1',
  isDraft: true,
  changeKey: 'd1-v1',
  subject: 'RE: Plan',
  body: { contentType: 'HTML', content: `<html><body><div>Old reply.</div>${QUOTE}</body></html>` },
};

const files = (): ReturnType<typeof createLocalBytesFake> =>
  createLocalBytesFake({
    'reply.html': utf8Bytes('<p>New reply: café, 東京.</p>', UTF8_BOM),
    'reply.txt': utf8Bytes('Costs < 5 & rising'),
    'empty.txt': new Uint8Array(0),
    'latin1.txt': Uint8Array.from([0x63, 0x61, 0x66, 0xe9]),
  });

const contentOf = (mailbox: MailboxFake): string => (mailbox.messages.get('d1')?.['body'] as { content: string }).content;

describe('--comment-file on update-mail-draft', () => {
  it('puts the HTML of the file above the quote and keeps the quote, and the undo writes the old text back', async () => {
    const mailbox = createMailboxFake([THREADED]);
    const journal = createRunJournalFake();
    await runWrite(mailbox.graph, 'update-mail-draft', { messageId: 'd1', commentFile: 'reply.html', bodyContentType: 'HTML' }, { journal, files: files() });
    expect(contentOf(mailbox)).toContain('<p>New reply: café, 東京.</p>');
    expect(contentOf(mailbox)).toContain(QUOTE);
    expect(contentOf(mailbox)).not.toContain('Old reply.');
    expect(statusesOf(await undoWrite(mailbox.graph, journal, true))).toEqual(['undone']);
    expect(mailbox.messages.get('d1')?.['body']).toEqual(THREADED['body']);
  });

  it('writes the characters of a text file as text, the same as --comment does', async () => {
    const mailbox = createMailboxFake([THREADED]);
    await runWrite(mailbox.graph, 'update-mail-draft', { messageId: 'd1', commentFile: 'reply.txt' }, { files: files() });
    expect(contentOf(mailbox)).toContain('Costs &lt; 5 &amp; rising');
    expect(contentOf(mailbox)).toContain(QUOTE);
  });

  it('reads the file in a dry-run too, and writes nothing', async () => {
    const mailbox = createMailboxFake([THREADED]);
    const disk = files();
    const dry = await runWrite(mailbox.graph, 'update-mail-draft', { messageId: 'd1', commentFile: 'reply.txt' }, { dryRun: true, files: disk });
    expect(dry['changes']).toHaveLength(1);
    expect(disk.reads).toEqual(['reply.txt']);
    expect(mailbox.messages.get('d1')?.['body']).toEqual(THREADED['body']);
  });

  it('refuses the file together with another option that gives body text, names both, and calls nothing', async () => {
    const others = { comment: '--comment', bodyContent: '--body-content', bodyFile: '--body-file' };
    for (const [key, flag] of Object.entries(others)) {
      const mailbox = createMailboxFake([THREADED]);
      const result = await runWrite(mailbox.graph, 'update-mail-draft', { messageId: 'd1', commentFile: 'reply.txt', [key]: 'reply.html' }, { files: files() });
      expect(result['error']).toMatchObject({
        code: 'body_file_conflict',
        message: `--comment-file and ${flag} are mutually exclusive: give the body text in one of them.`,
      });
      expect(mailbox.calls).toEqual([]);
    }
  });

  it('refuses a file that is not UTF-8, a file with no text and a file that is not there', async () => {
    for (const [path, code] of [
      ['latin1.txt', 'body_file_not_utf8'],
      ['empty.txt', 'body_file_empty'],
      ['missing.txt', 'local_file_not_found'],
    ] as const) {
      const mailbox = createMailboxFake([THREADED]);
      const result = await runWrite(mailbox.graph, 'update-mail-draft', { messageId: 'd1', commentFile: path }, { files: files() });
      expect(result['error']).toMatchObject({ code });
      expect(mailbox.calls).toEqual([]);
    }
  });

  it('reads --comment-file and --body-file with the file reader that a library caller gives to execute', async () => {
    const mailbox = createMailboxFake([THREADED]);
    const command = commands['update-mail-draft'];
    const revised = await command?.execute(mailbox.graph, { messageId: 'd1', commentFile: 'reply.txt' }, files());
    expect(revised).toMatchObject({ ok: true });
    expect(contentOf(mailbox)).toContain('Costs &lt; 5 &amp; rising');
    const replaced = await command?.execute(mailbox.graph, { messageId: 'd1', bodyFile: 'reply.txt', replaceQuotedHistory: 'true' }, files());
    expect(replaced).toMatchObject({ ok: true });
    expect(mailbox.messages.get('d1')?.['body']).toEqual({ contentType: 'Text', content: 'Costs < 5 & rising' });
  });
});
