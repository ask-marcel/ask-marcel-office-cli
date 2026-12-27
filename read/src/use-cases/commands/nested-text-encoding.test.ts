import { describe, expect, it } from 'bun:test';
import JSZip from 'jszip';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '@ask-marcel/office-core/test-helpers/graph-client-fake.ts';
import { commands } from '../../composition/read-commands.ts';
import { CONVERTERS } from '../../infra/converters.ts';
import { createExecuteLocal } from './convert-local-file-to-markdown.ts';
import { bytesToMarkdown, NESTED_HINTS } from './markdown-dispatch.ts';

/*
 * A text in another character set than UTF-8 inside a zip, a saved mail or an
 * attached mail: Excel and Notepad on Windows write Windows-1252 or UTF-16.
 * An accent came out as a replacement character, and a .txt was not read.
 */

const windows = (text: string): Uint8Array => Uint8Array.from(text, (letter) => letter.charCodeAt(0));
const utf16 = (text: string): Uint8Array => new Uint8Array(Buffer.from(`\uFEFF${text}`, 'utf16le'));

const FILES: ReadonlyArray<readonly [string, Uint8Array, string]> = [
  ['Prices.csv', windows('Name,Price\nCaf\u00E9,5 \u0080\n'), '| Café | 5 € |'],
  ['Wide.csv', utf16('Name,Price\nCafé,5\n'), '| Café | 5 |'],
  ['Note.TXT', windows('Caf\u00E9 at 5'), 'Café at 5'],
  ['Data.xml', windows('<?xml version="1.0" encoding="ISO-8859-15"?><a>5 \u00A4</a>'), '<a>5 €</a>'],
  ['Page.html', windows('<html><head><meta charset="windows-1250"></head><body><p>\u009Cr\u00F3da</p></body></html>'), 'śróda'],
];

const eml = (): Uint8Array =>
  windows(
    [
      'From: Robin Chen <robin.chen@example.com>',
      'Subject: Files',
      'MIME-Version: 1.0',
      'Content-Type: multipart/mixed; boundary="b1"',
      '',
      '--b1',
      'Content-Type: text/plain',
      '',
      'See the files.',
      ...FILES.flatMap(([name, bytes]) => [
        '--b1',
        `Content-Type: application/octet-stream; name="${name}"`,
        `Content-Disposition: attachment; filename="${name}"`,
        'Content-Transfer-Encoding: base64',
        '',
        Buffer.from(bytes).toString('base64'),
      ]),
      '--b1--',
      '',
    ].join('\r\n')
  );

const expectAllRead = (text: string): void => {
  for (const [name, , words] of FILES) expect([name, text.includes(words)]).toEqual([name, true]);
  expect(text).not.toContain('\uFFFD');
};

describe('a text in another character set', () => {
  it('is read right in a zip on the disk', async () => {
    const zip = new JSZip();
    for (const [name, bytes] of FILES) zip.file(name, bytes);
    const fs = createFileSystemFake();
    fs.seedBytes('/work/files.zip', await zip.generateAsync({ type: 'uint8array' }));
    const answer = await createExecuteLocal(CONVERTERS)(fs, { path: '/work/files.zip' });
    expectAllRead(answer.ok ? (answer.value as { files: ReadonlyArray<{ text?: string }> }).files.map((file) => file.text).join('\n') : answer.error.message);
  });

  it('is read right in a saved mail, an .eml and a .msg', async () => {
    const mail = await bytesToMarkdown(CONVERTERS, eml(), 'Mail.eml', {}, NESTED_HINTS);
    expectAllRead(mail.ok ? (mail.value as { text: string }).text : mail.error.message);
    const outlook = { ...CONVERTERS, extractMsg: async () => ok({ to: [], cc: [], recipients: [], attachments: FILES.map(([fileName, content]) => ({ fileName, content })) }) };
    const saved = await bytesToMarkdown(outlook, new Uint8Array([1]), 'Mail.msg', {}, NESTED_HINTS);
    expectAllRead(saved.ok ? (saved.value as { text: string }).text : saved.error.message);
  });

  it('is read right as the attachment of a mail that is attached to a mail', async () => {
    const contentBytes = Buffer.from(eml()).toString('base64');
    const graph = fakeGraphClient({ get: async () => ok({ '@odata.type': '#microsoft.graph.fileAttachment', name: 'Mail.eml', contentBytes }) });
    const answer = await commands['convert-mail-attachment-to-markdown']?.execute(graph, { messageId: 'm1', attachmentId: 'a1' });
    expectAllRead(answer?.ok === true ? (answer.value as { text: string }).text : '');
  });

  it('gives its size in UTF-8, and a file that is no text stays refused', async () => {
    expect(await bytesToMarkdown(CONVERTERS, windows('Caf\u00E9 at 5'), 'Note.txt', {}, NESTED_HINTS)).toEqual(ok({ contentType: 'text/plain', size: 10, text: 'Café at 5' }));
    expect(await bytesToMarkdown(CONVERTERS, windows('\u0089PNG\r\n\u001A\n\0\0\0'), 'Note.txt', {}, NESTED_HINTS)).toMatchObject({
      ok: false,
      error: { code: 'unsupported_format' },
    });
  });
});
