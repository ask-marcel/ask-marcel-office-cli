import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeGraphClient } from '@ask-marcel/office-core/test-helpers/graph-client-fake.ts';
import { commands } from '../../composition/read-commands.ts';

// `--mark-quoted true` with `--keep-quoted true`: the full body, with one fixed
// line where the quoted part starts. A caller (decant) splits at the line and
// needs the text before it to be the same bytes as the default cut form gives
// before its strip marker. The line is a contract: it is pinned here as a
// literal, never imported. All fixtures are synthetic.
const LINE = '<!-- ask-marcel:quoted-part -->';

const mail = commands['convert-mail-to-markdown'];
if (!mail) throw new Error('convert-mail-to-markdown is not registered');

type Envelope = { readonly text: string; readonly note?: string };

// A message with a body only, so the envelope text is the body alone.
const renderMail = async (
  contentType: 'html' | 'text',
  content: string,
  params: Record<string, string>
): Promise<{
  readonly result: Awaited<ReturnType<typeof mail.execute>>;
  readonly gets: string[];
}> => {
  const gets: string[] = [];
  const graph = fakeGraphClient({
    get: async (path) => {
      gets.push(path);
      return ok({ body: { contentType, content }, hasAttachments: false });
    },
  });
  const result = await mail.execute(graph, { messageId: 'm1', ...params });
  return { result, gets };
};

const envelopeOf = (result: Awaited<ReturnType<typeof mail.execute>>): Envelope => {
  if (!result.ok) throw new Error(`expected markdown, got ${result.error.type}: ${result.error.message}`);
  return result.value as Envelope;
};

const MARKED = { keepQuoted: 'true', markQuoted: 'true' };

const outlookReply = [
  '<html><head><style>p.MsoNormal{margin:0}</style></head><body lang=EN-US><div class=WordSection1>',
  '<p class=MsoNormal>Hi Sam,<o:p></o:p></p><p class=MsoNormal>The figures for Q3 are attached.<o:p></o:p></p>',
  '<div><div style="border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0in 0in 0in"><p class=MsoNormal>',
  '<b>From:</b> Alex Kim &lt;alex.kim@contoso.com&gt;<br><b>Sent:</b> Monday, December 14, 2026 9:12 AM<br><b>Subject:</b> Q3 figures</p></div></div>',
  '<p class=MsoNormal>Can you send the Q3 figures?<o:p></o:p></p></div></body></html>',
].join('');

const plainReply = 'Thanks, that works.\n\nOn Mon, Dec 14, 2026 at 9:12 AM Alex Kim <alex.kim@contoso.com> wrote:\n> Lunch on Friday?\n> Alex';

// The text before the line that holds the default strip marker, and the text
// before the mark line: the two halves the caller compares.
const beforeStripMarker = (text: string): string => text.slice(0, text.lastIndexOf('\n', text.indexOf('Quoted reply chain removed')) + 1);
const beforeLine = (text: string): string => text.slice(0, text.indexOf(LINE));

describe('marking where the quoted part of a mail starts', () => {
  it('puts the line alone on its own line in a plain-text reply and leaves every other character as it was', async () => {
    const { text } = envelopeOf((await renderMail('text', plainReply, MARKED)).result);

    expect(text).toBe(`Thanks, that works.\n\n${LINE}\nOn Mon, Dec 14, 2026 at 9:12 AM Alex Kim <alex.kim@contoso.com> wrote:\n> Lunch on Friday?\n> Alex`);
  });

  it.each([
    {
      label: 'a plain-text reply',
      contentType: 'text' as const,
      content: plainReply,
    },
  ])('keeps the text before the line equal to the text before the default strip marker: $label', async ({ contentType, content }) => {
    const cut = envelopeOf((await renderMail(contentType, content, {})).result).text;
    const marked = envelopeOf((await renderMail(contentType, content, MARKED)).result).text;

    expect(beforeLine(marked)).toBe(beforeStripMarker(cut));
  });

  it.each([
    {
      label: 'plain text',
      contentType: 'text' as const,
      content: 'Standalone message, nothing quoted.',
    },
  ])('writes no line for a $label body with no quoted part, the same output as --keep-quoted true alone', async ({ contentType, content }) => {
    const kept = envelopeOf((await renderMail(contentType, content, { keepQuoted: 'true' })).result);
    const marked = envelopeOf((await renderMail(contentType, content, MARKED)).result);

    expect(marked.text).not.toContain(LINE);
    expect(marked).toEqual(kept);
  });

  it.each<{ readonly label: string; readonly params: Record<string, string> }>([
    { label: 'without --keep-quoted', params: { markQuoted: 'true' } },
    {
      label: 'with --keep-quoted false',
      params: { markQuoted: 'true', keepQuoted: 'false' },
    },
  ])('refuses --mark-quoted true $label before any Graph call', async ({ params }) => {
    const { result, gets } = await renderMail('html', outlookReply, params);

    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.type).toBe('validation_error');
    expect(result.error.message).toContain('--mark-quoted true needs --keep-quoted true');
    expect(gets).toEqual([]);
  });

  it('names the option and the exact line in the help of the mail command', () => {
    const option = mail.meta.options.find((o) => o.name === 'mark-quoted');

    expect(option?.key).toBe('markQuoted');
    expect(option?.required).toBe(false);
    expect(option?.description).toContain(LINE);
  });
});
