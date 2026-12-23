import { describe, expect, it } from 'bun:test';
import { buildManifest, renderSingleCommand } from '@ask-marcel/office-core/use-cases/commands/docs-builders.ts';
import { WRITE_LIFECYCLE_ENTRIES } from './write-lifecycle-entries.ts';

/*
 * The manifest entry of `config` (ADR 0006), as `help-json` and `docs config`
 * give it: an agent reads its options, its example and its response shape there.
 */

const LIFECYCLE_ONLY = { registry: {}, lifecycle: WRITE_LIFECYCLE_ENTRIES, packageName: '@ask-marcel/office-write' };

const OPTIONS = [
  {
    name: 'list',
    key: 'list',
    required: false,
    description: 'Print each command with its group, its effect, its state (on or off) and where the state comes from (file, environment or default). It changes nothing.',
  },
  { name: 'enable', key: 'enable', required: false, description: 'Turn commands on: command names, group names or `all`, with a comma between them.' },
  { name: 'disable', key: 'disable', required: false, description: 'Turn commands off: the same values as --enable. With --enable in the same call, --enable is done first.' },
  { name: 'reset', key: 'reset', required: false, description: 'Turn each command off. With --enable in the same call, only the names of --enable are on after it.' },
];

const ADR = 'https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/docs/adr/0006-write-commands-off-by-default.md';
const FILE_NOTE = '(lifecycle) reads and writes the file ~/.ask-marcel/write-commands.json; not a Graph endpoint';
const SHAPE = '`{ file, on, off, commands: [{ name, group, effect, state, source }], warning?, saved? }`.';

const manifestEntry = (): Record<string, unknown> => {
  const found = buildManifest(LIFECYCLE_ONLY, '1.0.0').commands.find((command) => command.name === 'config');
  if (found === undefined) throw new Error('no manifest entry for config');
  return found;
};

describe('the manifest entry of config', () => {
  it('gives help-json the four options, none of them required, with the key and the text of each one', () => {
    expect(manifestEntry()['options']).toStrictEqual(OPTIONS);
  });

  it('gives help-json a lifecycle entry that names the file and the decision record, and no Graph endpoint', () => {
    const { category, graphMethod, graphPathTemplate, graphDocsUrl, example } = manifestEntry();

    expect({ category, graphMethod, graphPathTemplate, graphDocsUrl, example }).toStrictEqual({
      category: 'lifecycle',
      graphMethod: 'GET',
      graphPathTemplate: FILE_NOTE,
      graphDocsUrl: ADR,
      example: 'config --enable mail-drafts,create-todo-task',
    });
  });

  it('says in its summary what each option does, that the PDF conversions are not in the list, and when an agent can change a switch', () => {
    const summary = String(manifestEntry()['summary']);

    expect(summary).toStartWith('Show or change which write commands are on. Each command that changes Microsoft 365 is off until you turn it on:');
    expect(summary).toContain('`--enable` and `--disable` take command names, group names (mail-drafts, mail-state, todo, planner, calendar, drive) or `all`');
    expect(summary).toContain('with no terminal it prints the list and asks nothing.');
    expect(summary).toContain('The PDF conversions are always on and are not in the list.');
    expect(summary).toContain('An agent runs a change only when the user asks for it in the chat.');
    expect(summary).toEndWith('Over MCP, the tool is `config` (actions list, enable, disable).');
  });

  it('gives the shape of the answer and the error codes of a refusal', () => {
    const shape = String(manifestEntry()['responseShape']);

    expect(shape).toStartWith(SHAPE);
    expect(shape).toContain('`source` is `file`, `environment` (the variable ASKMARCEL_WRITE_COMMANDS) or `default`.');
    expect(shape).toContain('`write_commands_value_invalid`');
    expect(shape).toContain('`switch_file_failed`');
  });

  it('renders on the page of `docs config` with its options, its example and its response', () => {
    const page = renderSingleCommand(LIFECYCLE_ONLY, 'config');
    const text = page.ok ? page.value : '';

    expect(text).toStartWith('# `config`');
    expect(text).toContain(`- **Graph endpoint:** \`GET ${FILE_NOTE}\``);
    expect(text).toContain(`- **Microsoft Learn:** ${ADR}`);
    expect(text).toContain(`- **Response:** ${SHAPE}`);
    for (const option of OPTIONS) expect(text).toContain(`| \`--${option.name}\` | ${option.description} |`);
    expect(text).toContain('```bash\nconfig --enable mail-drafts,create-todo-task\n```');
  });
});
