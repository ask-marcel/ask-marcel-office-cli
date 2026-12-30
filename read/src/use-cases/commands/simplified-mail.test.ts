import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { commands } from '../../composition/read-commands.ts';
import { CONVERTERS } from '../../infra/converters.ts';
import { createExecuteLocal } from './convert-local-file-to-markdown.ts';

/*
 * `simplified: true` in the answer of a mail or a page whose HTML was too much for
 * markdown. A program that keeps a copy of the mails records it by this field.
 */

type Answer = { readonly text: string; readonly simplified?: true };

const NOTE = '> _this HTML is too large or too deeply nested for markdown; showing its plain text, without its links and pictures_';
const TOO_DEEP = `<p>Dear Kim,</p>${'<div>x '.repeat(20_000)}`;

const mailAnswer = async (content: string, contentType = 'html', params: Record<string, string> = {}): Promise<Answer> => {
  const graph = fakeReadGraph({ get: async () => ok({ subject: 'Changes', body: { contentType, content } }) });
  const result = await commands['convert-mail-to-markdown']?.execute(graph, { messageId: 'm1', ...params });
  if (result?.ok !== true) throw new Error('the command failed');
  return result.value as Answer;
};

const fileAnswer = async (name: string, text: string): Promise<Answer> => {
  const fs = createFileSystemFake();
  fs.seedBytes(`/work/${name}`, new TextEncoder().encode(text));
  const result = await createExecuteLocal(CONVERTERS)(fs, { path: `/work/${name}` });
  if (!result.ok) throw new Error('the command failed');
  return result.value as Answer;
};

const eml = (html: string): string => `From: kim@example.com\r\nSubject: Changes\r\nContent-Type: text/html; charset=utf-8\r\n\r\n${html.replaceAll('<div>', '\r\n<div>')}`;

describe('the field `simplified`', () => {
  it('is in the answer of a mail that was too much for markdown, with the note above its plain text', async () => {
    const modes: ReadonlyArray<Record<string, string>> = [{}, { keepQuoted: 'true' }, { keepQuoted: 'true', markQuoted: 'true' }];
    for (const params of modes) {
      const answer = await mailAnswer(TOO_DEEP, 'html', params);
      expect(answer.simplified).toBe(true);
      expect(answer.text).toContain(`${NOTE}\n\nDear Kim,\nx x x`);
    }
  });

  it('is in the answer of a local page and of a saved mail', async () => {
    expect(await fileAnswer('page.html', TOO_DEEP)).toMatchObject({ contentType: 'text/markdown', simplified: true });
    expect(await fileAnswer('mail.eml', eml(TOO_DEEP))).toMatchObject({ contentType: 'text/markdown', simplified: true });
  });

  it('is not there for an ordinary mail, page or saved mail', async () => {
    const answers = [await mailAnswer('<p>Hello</p>'), await fileAnswer('page.html', '<p>Hello</p>'), await fileAnswer('mail.eml', eml('<p>Hello</p>'))];
    expect(answers.map((answer) => [answer.text.includes('Hello'), 'simplified' in answer])).toEqual([
      [true, false],
      [true, false],
      [true, false],
    ]);
  });

  it('is in the answer of a saved mail for a page that is attached to it', async () => {
    const mail = (page: string): string => {
      const parts = ['--b', '', 'Hello', '--b', 'Content-Type: text/html', 'Content-Disposition: attachment; filename="page.html"', '', page, '--b--'];
      return ['Subject: Changes', 'Content-Type: multipart/mixed; boundary=b', '', ...parts].join('\r\n');
    };
    expect((await fileAnswer('mail.eml', mail(TOO_DEEP.replaceAll('<div>', '\r\n<div>')))).simplified).toBe(true);
    expect('simplified' in (await fileAnswer('mail.eml', mail('<p>Hello</p>')))).toBe(false);
  });

  it('is not there for a mail that only writes the words of the note', async () => {
    const inCode = `<pre><code>a\n${NOTE.replace('>', '&gt;')}\n</code></pre>`;
    for (const answer of [await mailAnswer(inCode), await fileAnswer('page.html', inCode), await fileAnswer('mail.eml', eml(inCode))]) {
      expect([answer.text.includes(NOTE), 'simplified' in answer]).toEqual([true, false]);
    }
    const plain = await fileAnswer('mail.eml', `Subject: Changes\r\nContent-Type: text/plain\r\n\r\n${NOTE}\r\n`);
    expect('simplified' in plain).toBe(false);

    expect('simplified' in (await mailAnswer(`<p>&gt; ${NOTE.slice(2)}</p>`))).toBe(false);
    expect('simplified' in (await mailAnswer(NOTE, 'text'))).toBe(false);
    expect('simplified' in (await mailAnswer(NOTE, 'text', { keepQuoted: 'true', markQuoted: 'true' }))).toBe(false);
  });
});
