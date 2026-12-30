import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createLocalBytesFake, utf8Bytes } from '../../test-helpers/local-bytes-fake.ts';
import { createMailboxFake } from '../../test-helpers/mailbox-fake.ts';
import type { MailboxFake } from '../../test-helpers/mailbox-fake.ts';
import { runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * Outlook draws a line above the quoted mail. When the draft has no
 * `appendonsend` marker, that line sits above the place where the quote starts,
 * so a revision of the reply text must keep it. A line that the author typed
 * belongs to the reply text, and goes with it.
 */

const HEAD = '<html><head><style><!-- p {margin:0} --></style></head><body dir="ltr">';
const LINE = '<hr tabindex="-1" style="display:inline-block; width:98%">';
const QUOTE = '<div id="divRplyFwdMsg" dir="ltr"><b>From:</b> Kim Lee<br><b>Sent:</b> Monday</div><div>The first mail.</div>';
const END = '</body></html>';

const draftOf = (content: string, contentType = 'html'): MailboxFake =>
  createMailboxFake([{ id: 'd1', isDraft: true, changeKey: 'd1-v1', subject: 'RE: Plan', body: { contentType, content } }]);

const contentOf = (mailbox: MailboxFake): string => (mailbox.messages.get('d1')?.['body'] as { content: string }).content;

const revise = async (mailbox: MailboxFake, comment: string): Promise<string> => {
  await runWrite(mailbox.graph, 'update-mail-draft', { messageId: 'd1', comment, bodyContentType: 'HTML' });
  return contentOf(mailbox);
};

describe('the line above the quoted mail, when the reply text is revised', () => {
  it('keeps the line, and shows one line only after a second and a third revision', async () => {
    const mailbox = draftOf(`${HEAD}<p>Old.</p><div class="elementToProof"></div>${LINE}${QUOTE}${END}`);
    expect(await revise(mailbox, '<p>One.</p>')).toBe(`${HEAD}<p>One.</p>${LINE}${QUOTE}${END}`);
    expect(await revise(mailbox, '<p>Two.</p>')).toBe(`${HEAD}<p>Two.</p>${LINE}${QUOTE}${END}`);
    expect(await revise(mailbox, '<p>Three.</p>')).toBe(`${HEAD}<p>Three.</p>${LINE}${QUOTE}${END}`);
  });

  it('adds no line to a draft that has none', async () => {
    const mailbox = draftOf(`${HEAD}<p>Old.</p>${QUOTE}${END}`);
    expect(await revise(mailbox, '<p>One.</p>')).toBe(`${HEAD}<p>One.</p>${QUOTE}${END}`);
    expect(await revise(mailbox, '<p>Two.</p>')).toBe(`${HEAD}<p>Two.</p>${QUOTE}${END}`);
  });

  it('keeps the line of a draft whose body has no body tag', async () => {
    expect(await revise(draftOf(`<p>Old.</p>${LINE}${QUOTE}`), '<p>One.</p>')).toBe(`<p>One.</p>${LINE}${QUOTE}`);
  });

  it.each([
    { label: 'other order of its attributes', line: '<hr style="display:inline-block;width:98%" tabindex="-1">' },
    { label: 'capital letters', line: '<HR TABINDEX="-1" STYLE="width:98%">' },
    { label: 'single quotes and a closing slash', line: "<hr tabindex='-1' />" },
    { label: 'no quotes', line: '<hr tabindex=-1>' },
    { label: 'line breaks below it', line: `${LINE}\r\n\n` },
  ])('knows the line of Outlook with $label', async ({ line }) => {
    expect(await revise(draftOf(`${HEAD}<p>Old.</p>${line}${QUOTE}${END}`), '<p>One.</p>')).toBe(`${HEAD}<p>One.</p>${line}${QUOTE}${END}`);
  });

  it.each([
    { label: 'the marker for new text, with its line below it', quote: `<div id="appendonsend"></div>${LINE}${QUOTE}`, above: '' },
    { label: 'the marker for new text, with a line above it', quote: `<div id="appendonsend"></div>${QUOTE}`, above: LINE },
    { label: 'a bold header with no marker', quote: '<p><b>From:</b> Kim Lee<br><b>Sent:</b> Monday</p><p>The first mail.</p>', above: LINE },
    { label: 'the container of Outlook mobile', quote: '<div id="mail-editor-reference-message-container"><b>From:</b> Kim Lee<br><b>Sent:</b> Monday</div>', above: LINE },
    { label: 'a header with a border', quote: '<div style="border:none; border-top:solid #E1E1E1 1.0pt"><p>From: Kim Lee</p></div>', above: LINE },
    {
      label: 'a header with the long form of the border',
      quote: '<div style="border-style:solid none none; border-color:rgb(225, 225, 225)"><p>From: Kim Lee</p></div>',
      above: LINE,
    },
    { label: 'the quote of Gmail', quote: '<div class="gmail_quote"><p>The first mail.</p></div>', above: LINE },
    { label: 'the old separator of Outlook', quote: '<hr id="stopSpelling"><p>The first mail.</p>', above: '' },
  ])('keeps what stands above and in the quote, three times: $label', async ({ quote, above }) => {
    const mailbox = draftOf(`${HEAD}<p>Old.</p>${above}${quote}${END}`);
    await revise(mailbox, '<p>One.</p>');
    await revise(mailbox, '<p>Two.</p>');
    expect(await revise(mailbox, '<p>Three.</p>')).toBe(`${HEAD}<p>Three.</p>${above}${quote}${END}`);
  });

  it('keeps the own lines of the author while they are in the text, and drops them with it', async () => {
    const mailbox = draftOf(`${HEAD}<p>Old.</p><hr>${LINE}${QUOTE}${END}`);
    expect(await revise(mailbox, '<p>One.</p><hr><p>More.</p><hr>')).toBe(`${HEAD}<p>One.</p><hr><p>More.</p><hr>${LINE}${QUOTE}${END}`);
    expect(await revise(mailbox, '<p>Two.</p>')).toBe(`${HEAD}<p>Two.</p>${LINE}${QUOTE}${END}`);
  });

  it.each(['<hr>', '<hr style="width:50%">'])('drops an own line of the author that stands directly above the quote: %s', async (own) => {
    const mailbox = draftOf(`${HEAD}<p>Old.</p>${QUOTE}${END}`);
    await revise(mailbox, `<p>One.</p>${own}`);
    expect(await revise(mailbox, '<p>Two.</p>')).toBe(`${HEAD}<p>Two.</p>${QUOTE}${END}`);
  });

  it('drops a line of Outlook that stands higher in the old text', async () => {
    expect(await revise(draftOf(`${HEAD}${LINE}<p>Old.</p>${QUOTE}${END}`), '<p>One.</p>')).toBe(`${HEAD}<p>One.</p>${QUOTE}${END}`);
  });

  it('makes no second line when the new text ends with the line of Outlook itself', async () => {
    const mailbox = draftOf(`${HEAD}<p>Old.</p>${LINE}${QUOTE}${END}`);
    expect(await revise(mailbox, `<p>One.</p>${LINE}`)).toBe(`${HEAD}<p>One.</p>${LINE}${QUOTE}${END}`);
    expect(await revise(mailbox, '<p>Two.</p>')).toBe(`${HEAD}<p>Two.</p>${LINE}${QUOTE}${END}`);
  });

  it.each([
    { label: 'the marker for new text and a line', quote: `<div id="appendonsend"></div>${LINE}${QUOTE}` },
    { label: 'the marker for new text and a line, with line breaks between them', quote: `<div id="appendonsend">\r\n</div>\r\n<HR>${QUOTE}` },
    { label: 'the old separator of Outlook', quote: '<hr id="stopSpelling"><p>The first mail.</p>' },
  ])('drops a line of Outlook that the author pasted, with the text, when the quote starts with $label', async ({ quote }) => {
    const mailbox = draftOf(`${HEAD}<p>Old.</p>${quote}${END}`);
    expect(await revise(mailbox, `<p>One.</p>${LINE}`)).toBe(`${HEAD}<p>One.</p>${LINE}${quote}${END}`);
    expect(await revise(mailbox, '<p>Two.</p>')).toBe(`${HEAD}<p>Two.</p>${quote}${END}`);
  });

  it('keeps the line above the marker for new text when the next line stands lower in the quote', async () => {
    const quote = `<div id="appendonsend"></div>${QUOTE}<hr><p>An older mail.</p>`;
    expect(await revise(draftOf(`${HEAD}<p>Old.</p>${LINE}${quote}${END}`), '<p>One.</p>')).toBe(`${HEAD}<p>One.</p>${LINE}${quote}${END}`);
  });

  it('keeps the line for a text comment and for a file, and the undo writes the old text back', async () => {
    const old = `${HEAD}<p>Old.</p>${LINE}${QUOTE}${END}`;
    const mailbox = draftOf(old);
    const journal = createRunJournalFake();
    const files = createLocalBytesFake({ 'reply.txt': utf8Bytes('One <hr>') });
    await runWrite(mailbox.graph, 'update-mail-draft', { messageId: 'd1', commentFile: 'reply.txt' }, { journal, files });
    expect(contentOf(mailbox)).toBe(`${HEAD}One &lt;hr&gt;${LINE}${QUOTE}${END}`);
    expect(statusesOf(await undoWrite(mailbox.graph, journal, true))).toEqual(['undone']);
    expect(contentOf(mailbox)).toBe(old);
  });

  it('keeps the one line of a plain-text draft after each revision', async () => {
    const quote = '________________________________\nFrom: Kim Lee\nSent: Monday\n\nThe first mail.';
    const mailbox = draftOf(`Old.\n\n${quote}`, 'text');
    await runWrite(mailbox.graph, 'update-mail-draft', { messageId: 'd1', comment: 'One.' });
    await runWrite(mailbox.graph, 'update-mail-draft', { messageId: 'd1', comment: 'Two.' });
    expect(contentOf(mailbox)).toBe(`Two.\n\n${quote}`);
  });
});
