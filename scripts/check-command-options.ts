#!/usr/bin/env bun
/*
 * Every `command --option` that a text of the program names really exists.
 *
 * An error of `create-reply-draft` said "read it with `get-mail-message --id`".
 * That option is `--message-id`, so the one step that the error gave failed
 * (3.1.0). No test saw it: the text and the option are in two packages, and a
 * package tests alone. This check loads the commands of auth, read and write,
 * and reads the source of the four packages: each command between backticks,
 * after a bin (`{read-bin} list-drives --top 5`), or with an option right after
 * it, can only have the options of that command and the ones that each has.
 *
 *   --selftest  proves that a wrong option is reported, in each form that a text
 *               has, and that a right one, a word that is no command and a
 *               comment are not (rule 15.10).
 *
 * Exit codes: 0 every option exists; 1 one does not, or the selftest failed.
 *
 * Run it from the repository root: bun scripts/check-command-options.ts [--selftest]
 */

import type { CommandManifestEntry } from '@ask-marcel/office-core/use-cases/commands/docs-render.ts';
import { loadPackage } from './command-packages.ts';

const PACKAGES = [
  ['auth/src/composition/auth-package.ts', 'authPackage'],
  ['read/src/composition/single-package.ts', 'commandPackage'],
  ['write/src/composition/write-package.ts', 'commandPackage'],
] as const;

// What the shells add to each command (cli-shell.ts).
const EVERY_COMMAND = ['output', 'output-path', 'output-dir', 'dry-run', 'help', 'verbose'];
// The options of `help-json` are in the shell only; its manifest entry has none.
const SHELL_ONLY: Readonly<Record<string, ReadonlyArray<string>>> = { 'help-json': ['terse', 'category'] };

type Options = ReadonlyMap<string, ReadonlySet<string>>;

const FLAG = /(?:^|[\s[(|])--([a-z][a-z0-9-]*)/g;

// The options of a command or of a lifecycle entry.
const flagsOf = (name: string, { options }: Pick<CommandManifestEntry, 'options'>): ReadonlySet<string> =>
  new Set([...EVERY_COMMAND, ...(SHELL_ONLY[name] ?? []), ...options.map((option) => option.name)]);

// A bin: a placeholder, or the name of a program of this repository.
const BIN = String.raw`(?:\{[a-z-]*bin\}|ask-marcel-office(?:-[a-z]+)?)\s+`;
const NAME = '([a-z][a-z0-9-]*)';
// One command: a text ends at a backtick, and a shell line at its next program.
const ENDS = /\\?`|\s(?:&&|\|\|?|;)\s/;
const AT_START = new RegExp(`^\\s*(?:${BIN})?${NAME}(\\s.*)`);
const AFTER_BIN = new RegExp(`${BIN}${NAME}(\\s.*)`);
// With no backticks and no bin, only the options right after the name are surely its own.
const VALUE = String.raw`(?:\s+(?:<[^>]*>|'[^']*'|\$?\{[^}]*\}|\.{3}))?`;
const BARE = new RegExp(String.raw`(?:^|[\s'"(])${NAME}((?:\s+\[?--[a-z][a-z0-9-]*${VALUE}\]?)+)`, 'g');

const isComment = (line: string): boolean => /^\s*(?:\/\/|\/\*|\*)/.test(line);

const wrongOptions = (line: string, options: Options): ReadonlyArray<string> => {
  if (isComment(line)) return [];
  const named = line.split(ENDS).flatMap((part) => [AT_START.exec(part), AFTER_BIN.exec(part), ...part.matchAll(BARE)].filter((found) => found !== null));
  const wrong = named.flatMap(([, command = '', rest = '']) => {
    const known = options.get(command);
    if (known === undefined) return [];
    return [...rest.matchAll(FLAG)].flatMap(([, flag = '']) => (known.has(flag) ? [] : [`${command} --${flag}`]));
  });
  return [...new Set(wrong)];
};

const selftest = (): number => {
  const options: Options = new Map([['get-widget', new Set(['widget-id', 'output'])]]);
  const cases: ReadonlyArray<readonly [name: string, line: string, wrong: ReadonlyArray<string>]> = [
    ['a wrong option in a text is reported', "'Read it with `get-widget --id <id>`.'", ['get-widget --id']],
    ['one in a template is reported', 'return `Read it with \\`get-widget --id ${id}\\`, and ask.`;', ['get-widget --id']],
    ['one after a bin with no backticks is reported', "example: \"{read-bin} get-widget --widget-id 'a' --all\",", ['get-widget --all']],
    ['one after a value is reported', "'`{read-bin} get-widget --widget-id <id> --id <id>`'", ['get-widget --id']],
    ['the right options pass', "'Read it with `{read-bin} get-widget --widget-id <id> --output json`.'", []],
    ['a word that is no command passes', "'`git-thing --id`'", []],
    ['an option after the closing backtick passes', "'`get-widget`, or an update with --comment'", []],
    ['one after the full name of a program is reported', "'Run ask-marcel-office-read get-widget --id 1'", ['get-widget --id']],
    ['one between square brackets is reported', "'`get-widget --widget-id <id> [--id <id>]`'", ['get-widget --id']],
    ['one with no backticks and no bin is reported', "'Read it with get-widget --widget-id <id> --id <id> first.'", ['get-widget --id']],
    ['one after the second program of a line is reported', "'`open-shop && {read-bin} get-widget --id 1`'", ['get-widget --id']],
    ['the options of the next program of a line pass', "'`{read-bin} get-widget --widget-id 1 | jq --raw-output .a && git-thing --all`'", []],
    ['an option later in a sentence passes', "'Use get-widget first, or an update with --comment'", []],
    ['a comment passes', '// `get-widget --id` was wrong', []],
  ];
  const failed = cases.filter(([, line, wrong]) => wrongOptions(line, options).join() !== wrong.join());
  for (const [name, line] of failed) process.stderr.write(`check-command-options: SELFTEST FAILED: ${name}: ${wrongOptions(line, options).join()}\n`);
  if (failed.length === 0) process.stdout.write(`check-command-options: selftest passed (${cases.map(([name]) => name).join('; ')}).\n`);
  return failed.length === 0 ? 0 : 1;
};

const loadOptions = async (): Promise<Options> => {
  const options = new Map<string, ReadonlySet<string>>();
  for (const [path, exportName] of PACKAGES) {
    const loaded = await loadPackage(path, exportName);
    if (!loaded.ok) throw new Error(loaded.error);
    for (const entry of loaded.value.lifecycle) options.set(entry.name, flagsOf(entry.name, entry));
    for (const [name, { meta }] of Object.entries(loaded.value.registry)) options.set(name, flagsOf(name, meta));
  }
  return options;
};

const check = async (): Promise<number> => {
  const options = await loadOptions();
  const problems: string[] = [];
  let files = 0;
  for (const folder of ['core', 'auth', 'read', 'write']) {
    for await (const path of new Bun.Glob(`${folder}/src/**/*.ts`).scan('.')) {
      if (path.endsWith('.test.ts') || path.includes('test-helpers')) continue;
      files += 1;
      const lines = (await Bun.file(path).text()).split('\n');
      problems.push(...lines.flatMap((line, at) => wrongOptions(line, options).map((wrong) => `${path}:${at + 1}: \`${wrong}\` is no option of the command`)));
    }
  }
  if (files === 0) problems.push('no source file was found: run it from the repository root');
  for (const problem of problems) process.stderr.write(`check-command-options: ${problem}\n`);
  if (problems.length > 0) return 1;
  process.stdout.write(`check-command-options: each option that ${files} files name exists (${options.size} commands).\n`);
  return 0;
};

process.exit(process.argv.includes('--selftest') ? selftest() : await check());
