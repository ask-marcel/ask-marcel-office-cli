import { expect, it } from 'bun:test';
import { runRegistryCommand } from '@ask-marcel/office-core/composition/run-registry-command.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createMailboxFake } from '../test-helpers/mailbox-fake.ts';
import { commands } from '../use-cases/commands/write-commands.ts';
import { commandPackage } from './write-package.ts';

// `create-mail-draft --output-path` made the draft and then answered an error:
// a second try made a second draft (review, 2026-12-23).
it('no write that gives no file sends a request when it is given --output-path or --output-dir', async () => {
  const without = Object.entries(commands).filter(([, command]) => command.meta.producesBytes !== true);
  expect(without.length).toBeGreaterThan(40);
  const params = { subject: 'Agenda', bodyContent: 'Hi.', toRecipients: 'kim.lee@contoso.com' };
  const answers = await Promise.all(
    without.flatMap(([name, command]) =>
      [{ outputPath: 'a.md' }, { outputDir: 'images' }].map(async (output) => {
        const mailbox = createMailboxFake();
        const request = { name, command, params: name === 'create-mail-draft' ? params : {}, surface: 'cli' as const, ...output };
        const result = await runRegistryCommand({ graph: mailbox.graph, fs: createFileSystemFake(), commandPackage }, request);
        const refused = !result.ok && (result.error.code === 'no_inlined_bytes' || result.error.code === 'no_media') && result.error.message.includes('nothing ran');
        return refused && mailbox.calls.length === 0 ? [] : [name];
      })
    )
  );
  expect(answers.flat()).toEqual([]);
});
