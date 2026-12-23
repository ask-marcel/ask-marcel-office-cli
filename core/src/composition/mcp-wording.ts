import { dryRunAndUndo } from '../use-cases/commands/docs-render.ts';

/*
 * The words of an answer over MCP. The texts of the commands are written for the
 * command line, and there `--dry-run`, `--output-path`, `--output-dir` and
 * `undo --apply` are flags. Over MCP they are arguments beside `params`, or a
 * tool. A page that said "`--dry-run`" taught an agent the wrong name, and some
 * clients drop an unknown argument before they send it (2026-12-23).
 */

/** The arguments beside `params`, each with its flag on the command line. */
const ARGUMENTS: ReadonlyArray<readonly [flag: string, argument: string]> = [
  ['--dry-run', 'dryRun'],
  ['--output-path', 'outputPath'],
  ['--output-dir', 'outputDir'],
];

const argumentOf = (flag: string): string => ARGUMENTS.find(([name]) => name === flag)?.[1] ?? flag;

/** A text of the CLI, with the arguments and the undo tool in the place of the flags. */
export const mcpText = (text: string): string =>
  text
    .replaceAll(
      /`([a-z0-9-]+) (--output-(?:path|dir)) ([^\s`]+)`/g,
      (_all, command: string, flag: string, value: string) => `\`${command}\` with \`${argumentOf(flag)}: "${value}"\``
    )
    .replaceAll(/`--dry-run`|--dry-run\b/g, '`dryRun: true`')
    .replaceAll(/(?:the global )?`?(--output-(?:path|dir))\b(?: <[^>`]+>)?`?(?: flag\b)?/g, (_all, flag: string) => `\`${argumentOf(flag)}\``)
    .replaceAll('`undo` with --apply', 'the tool `undo-apply`')
    .replaceAll(/with --apply\b/g, 'with the tool `undo-apply`');

/**
 * An error of a command in the words of MCP. The refusal of large images keeps
 * the words of the command line: a test holds that the two are the same.
 */
export const mcpErrorText = (message: string, code: string | undefined): string => (code === 'inline_too_large' ? message : mcpText(message));

const mcpDryRunAndUndo = (undo: string): string =>
  `\`dryRun: true\`, beside \`params\` and not in it, shows each change (the target and the ids before it) and makes none. A run that is not a dry-run answers a \`runId\` and the ids before and after each change, and the run journal keeps it 30 days. The tool \`undo\` shows the undo of a \`runId\`, and the tool \`undo-apply\` does it: the undo ${undo}.`;

const FLAG = /--([a-z0-9-]+)(?: ('[^']*'|"[^"]*"|[^\s'"-][^\s'"]*))?/g;

// `x --subject "Hi" --dry-run` as the arguments of the run tool.
const callOf = (name: string, example: string): string => {
  const flags = [...example.matchAll(FLAG)].map(([, flag = '', value]) => [`--${flag}`, value?.replaceAll(/^['"]|['"]$/g, '')] as const);
  const beside = flags.filter(([flag]) => argumentOf(flag) !== flag).map(([flag, value]) => [argumentOf(flag), value ?? true]);
  const params = flags.filter(([flag]) => argumentOf(flag) === flag).map(([flag, value]) => [flag.slice(2), value ?? true]);
  return JSON.stringify({ command: name, params: Object.fromEntries(params), ...Object.fromEntries(beside) });
};

type PageSource = { readonly name: string; readonly tool: string; readonly example: string; readonly undo: string | undefined };

const BASH_EXAMPLE = /```bash\n([\s\S]*?)\n```/;

/** The docs page of a command over MCP. An example that uses one of the flags becomes the call of the tool. */
export const mcpDocsPage = (page: string, { name, tool, example, undo }: PageSource): string => {
  const usesFlag = ARGUMENTS.some(([flag]) => example.includes(flag));
  const withExample = usesFlag ? page.replace(BASH_EXAMPLE, () => `Call the tool \`${tool}\` with:\n\n\`\`\`json\n${callOf(name, example)}\n\`\`\``) : page;
  const withUndo = undo === undefined ? withExample : withExample.replace(dryRunAndUndo(undo), () => mcpDryRunAndUndo(undo));
  return mcpText(withUndo);
};

/** The page of the lifecycle command `undo`, which is two tools over MCP. */
export const mcpUndoPage = (page: string): string =>
  mcpText(
    page.replace(/\n## Options\n[\s\S]*?(?=\n## )/, '').replace(BASH_EXAMPLE, (_all, example: string) => {
      const runId = example.split(' ').at(1) ?? '';
      return `Call the tool \`undo\` with this, then the tool \`undo-apply\` with the same:\n\n\`\`\`json\n${JSON.stringify({ runId })}\n\`\`\``;
    })
  );

const isPlainRecord = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value);
const withNote = (value: unknown): unknown => (isPlainRecord(value) && typeof value['note'] === 'string' ? { ...value, note: mcpText(value['note']) } : value);

/** The notes that the CLI puts in an answer, in the words of MCP. All other fields are data and stay as they are. */
export const mcpNotes = (value: unknown): unknown => {
  const noted = withNote(value);
  return isPlainRecord(noted) && Array.isArray(noted['files']) ? { ...noted, files: noted['files'].map(withNote) } : noted;
};

const BINARY_LINE = /^(binary: .* bytes — use )--output-path( to save)$/m;
const MEDIA_LINE = /^(\d+ image\(s\), \d+ KB total — use )--output-dir <dir>( to extract them to disk) \(base64 omitted from text output; add --output json to inline it\)$/m;

/** The two lines of the text output that name a flag. */
export const mcpAnswer = (text: string): string => text.replace(BINARY_LINE, '$1`outputPath`$2').replace(MEDIA_LINE, '$1`outputDir`$2 (the images are not in this answer)');

/** Why an argument of the tool that is inside `params` is refused, or undefined when there is none. */
export const misplacedArgument = (params: Readonly<Record<string, string>>, options: ReadonlyArray<{ readonly key: string }>): string | undefined => {
  const wrong = ARGUMENTS.map(([, argument]) => argument).filter((argument) => Object.hasOwn(params, argument) && !options.some((option) => option.key === argument));
  if (wrong[0] === undefined) return undefined;
  return `\`${wrong[0]}\` is an argument of the tool: give it beside \`params\`, not in it. Nothing ran.`;
};
