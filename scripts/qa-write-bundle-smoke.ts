#!/usr/bin/env bun
/*
 * Bundle smoke of @ask-marcel/office-write: the built write/dist/ run the way a
 * person and an MCP client run it, under node and bun.
 *
 *   1. dist/cli.js and dist/index.js hold no read code: no converter library
 *      (unpdf, mammoth, jszip, turndown), no playwright, no read graph
 *      (createReadGraph) and no member of the read tiers (getElevated,
 *      teamsChatIc3);
 *   2. `--version` answers the package version; `--help` lists the 54 write
 *      commands, `help-json`, `docs`, `config` and `undo` (not `mcp`: the bin
 *      serves it before commander); `help-json` gives the package and 59
 *      entries, `mcp`, `config` and `undo` among them; `docs create-mail-draft`
 *      prints its page;
 *   3. a missing required flag and an unknown flag each exit 1 with the
 *      commander code and no crash line, before any token request (the run has
 *      a bad tier token, so a token request would answer env_token_invalid);
 *   4. a command that changes the tenant is off by default (ADR 0006): a full
 *      call answers write_command_off, exit 1, with no token request, and its
 *      `--dry-run` shows the draft with `commandOff`, exit 0. With
 *      `ASKMARCEL_WRITE_COMMANDS=create-mail-draft` and
 *      `ASKMARCEL_TOKEN_BASIC=bad`, the full call answers env_token_invalid,
 *      exit 1 (never a helper search: a stale auth/dist can be on PATH), and
 *      the `--dry-run` shows the draft with no `commandOff`. A bad value of the
 *      variable answers write_commands_value_invalid. `undo` refuses a bad run
 *      id and an unknown run, exit 1, with each command off. `config` with no
 *      option and no terminal prints the list (51 commands off) and asks
 *      nothing, and `config --enable create-mail-draft` writes only
 *      `.ask-marcel/write-commands.json` under HOME;
 *   5. `list-drives` names @ask-marcel/office-read, exit 1;
 *   6. `dist/cli.js mcp` writes only JSON-RPC frames to stdout (a tolerant SDK
 *      client skips a stray line, so this reads the raw stdout) and has exactly
 *      the tools list-commands, get-command-docs, run-write-command,
 *      run-destructive-command, config, undo and undo-apply;
 *   7. no probe leaves a file under its HOME except the update-notifier
 *      configstore of this package and bun's own cache (the bin writes no token
 *      cache and no locator);
 *   8. the library loads by name, and its `commands` refuse a command that is
 *      off (write_command_off) on an empty home.
 *
 * Each probe gets a new temporary HOME (and USERPROFILE) and no ASKMARCEL_*
 * variable except the bad tier token and the switch variable where it says so (.claude/LESSONS.md,
 * 2026-10-16). Offline: no probe reaches Graph.
 *
 * Run from write/ after the build: `bun run build && bun ../scripts/qa-write-bundle-smoke.ts`
 * (or `bun run smoke`). Run it as `bun <file>`, not `bun run <file>`, so that
 * bun puts no `node` shim on PATH and the node probes run on node.
 * Exit non-zero on any failure.
 */
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, relative, resolve } from 'node:path';
import { spawnSync } from 'node:child_process';
import type { SpawnSyncReturns } from 'node:child_process';

const ROOT = resolve(import.meta.dir, '../write');
if (!existsSync(join(ROOT, 'dist/cli.js')) || !existsSync(join(ROOT, 'dist/index.js'))) {
  console.error(`write bundle smoke: no dist/cli.js and dist/index.js under ${ROOT}; run \`bun run build\` in write/ first`);
  process.exit(1);
}
const PACKAGE = JSON.parse(readFileSync(join(ROOT, 'package.json'), 'utf8')) as { name?: string; version?: string };
const runtimeVersion = (rt: string): string => spawnSync(rt, ['--version']).stdout?.toString().trim() || 'missing';
console.log(`write bundle smoke: ${ROOT} at ${PACKAGE.version}, node ${runtimeVersion('node')}, bun ${runtimeVersion('bun')}`);

const WRITE_COMMANDS = [
  'add-mail-draft-attachment',
  'add-planner-checklist-item',
  'add-planner-task-file',
  'add-planner-task-link',
  'add-todo-linked-resource',
  'add-todo-task-attachment',
  'add-todo-task-step',
  'apply-todo-ops',
  'complete-todo-task',
  'convert-calendar-event-attachment-to-pdf',
  'convert-group-post-attachment-to-pdf',
  'convert-mail-attachment-to-pdf',
  'create-calendar-draft',
  'copy-drive-item',
  'create-drive-folder',
  'create-forward-draft',
  'create-mail-draft',
  'create-mail-folder',
  'create-planner-bucket',
  'create-planner-task',
  'create-reply-draft',
  'create-todo-list',
  'create-todo-task',
  'delete-calendar-draft',
  'delete-mail-draft',
  'delete-planner-bucket',
  'delete-planner-task',
  'delete-todo-task',
  'delete-todo-task-step',
  'mark-mail-message',
  'move-drive-item',
  'move-mail-message',
  'move-mail-thread',
  'move-todo-task',
  'remove-mail-draft-attachment',
  'remove-planner-checklist-item',
  'remove-planner-task-link',
  'remove-todo-task-attachment',
  'rename-drive-item',
  'set-mail-categories',
  'set-mail-flag',
  'update-calendar-draft',
  'update-mail-draft',
  'update-planner-bucket',
  'update-planner-checklist-item',
  'update-planner-plan',
  'update-planner-task',
  'update-planner-task-details',
  'update-todo-list',
  'update-todo-task',
  'update-todo-task-step',
  'upload-drive-file',
];
const READ_MARKERS = ['unpdf', 'mammoth', 'jszip', 'turndown', 'playwright', 'createReadGraph', 'getElevated', 'teamsChatIc3'];
// The file that `config` writes, relative to HOME, with forward slashes on each platform.
const SWITCH_FILE = '.ask-marcel/write-commands.json';
const slashed = (path: string): string => path.replaceAll('\\', '/');
const BAD_TOKEN = { ASKMARCEL_TOKEN_BASIC: 'bad' };
// The draft command on for one process (ADR 0006), with the bad tier token.
const DRAFT_ON = { ...BAD_TOKEN, ASKMARCEL_WRITE_COMMANDS: 'create-mail-draft' };
const BIN = 'ask-marcel-office-write';
const DRAFT_FLAGS = ['--subject', 'S', '--body-content', 'B', '--to-recipients', 'alice@example.com'];

const HOMES = mkdtempSync(join(tmpdir(), 'write-smoke-'));
const CALLER_ENV = Object.fromEntries(Object.entries(process.env).filter(([key]) => !key.startsWith('ASKMARCEL_')));
// The configstore file that update-notifier writes for this package, and the
// transpiler cache that bun itself keeps under HOME (.bun/install/cache).
const ALLOWED_FILE = /^(\.config\/configstore\/update-notifier-@ask-marcel\/office-write\.json|\.bun\/install\/cache\/.+)$/;

// A probe passes only when its process ended by itself with the expected status.
const PROBE_TIMEOUT_MS = 20000;
const exited = (p: SpawnSyncReturns<Buffer>, status: number): boolean => p.error === undefined && p.signal === null && p.status === status;
const exitNote = (p: SpawnSyncReturns<Buffer>): string => p.error?.message ?? (p.signal === null ? `exit ${p.status}` : `signal ${p.signal}`);

const filesUnder = (dir: string): ReadonlyArray<string> =>
  readdirSync(dir, { recursive: true, withFileTypes: true })
    .filter((entry) => entry.isFile())
    .map((entry) => relative(dir, join(entry.parentPath, entry.name)));

type Run = { readonly p: SpawnSyncReturns<Buffer>; readonly out: string; readonly err: string; readonly strayFiles: ReadonlyArray<string> };

const run = (rt: string, args: ReadonlyArray<string>, extraEnv: Readonly<Record<string, string>> = {}, input?: string): Run => {
  const home = mkdtempSync(join(HOMES, 'home-'));
  const p = spawnSync(rt, ['dist/cli.js', ...args], {
    cwd: ROOT,
    env: { ...CALLER_ENV, ...extraEnv, HOME: home, USERPROFILE: home },
    ...(input === undefined ? { stdio: ['ignore', 'pipe', 'pipe'] as const } : { input }),
    timeout: PROBE_TIMEOUT_MS,
    maxBuffer: 64 * 1024 * 1024,
  });
  const strayFiles = filesUnder(home).filter((path) => !ALLOWED_FILE.test(path));
  return { p, out: p.stdout?.toString() ?? '', err: p.stderr?.toString() ?? '', strayFiles };
};

// The JSON envelope of a failed command (`--output json`).
const errorCode = (out: string): string => {
  try {
    return String((JSON.parse(out) as { errorCode?: unknown }).errorCode ?? '');
  } catch {
    return `no JSON envelope: ${out.slice(0, 120)}`;
  }
};

// The files that a run left under its HOME, with forward slashes, without the files that each run can leave.
const written = (r: Run): ReadonlyArray<string> => r.strayFiles.map(slashed).filter((path) => !ALLOWED_FILE.test(path));

type Check = readonly [string, boolean, string];

const probeBundles = (): ReadonlyArray<Check> =>
  ['dist/cli.js', 'dist/index.js'].map((file): Check => {
    const text = readFileSync(join(ROOT, file), 'utf8');
    const found = READ_MARKERS.filter((marker) => text.includes(marker));
    return [`${file} holds no read code`, found.length === 0, found.length === 0 ? 'clean' : `holds ${found.join(', ')}`];
  });

const probeCli = (rt: string): ReadonlyArray<Check> => {
  const version = run(rt, ['--version']);
  const help = run(rt, ['--help']);
  const helpListed = (name: string): boolean => help.out.split('\n').some((line) => line.startsWith(`  ${name} `));
  const missingHelp = [...WRITE_COMMANDS, 'help-json', 'docs', 'config', 'undo'].filter((name) => !helpListed(name));
  const helpJson = run(rt, ['help-json']);
  const manifest = ((): { package?: string; commands?: ReadonlyArray<{ name: string }> } => {
    try {
      return JSON.parse(helpJson.out) as { package?: string; commands?: ReadonlyArray<{ name: string }> };
    } catch {
      return {};
    }
  })();
  const names = (manifest.commands ?? []).map((c) => c.name);
  const docs = run(rt, ['docs', 'create-mail-draft']);
  const missing = run(rt, ['create-mail-draft', '--subject', 'S', '--output', 'json'], BAD_TOKEN);
  const unknown = run(rt, ['create-mail-draft', ...DRAFT_FLAGS, '--subjet', 'x', '--output', 'json'], BAD_TOKEN);
  // Off by default: the refusal comes before the token request (the bad token gives no env_token_invalid).
  const off = run(rt, ['create-mail-draft', ...DRAFT_FLAGS, '--output', 'json'], BAD_TOKEN);
  const offDryRun = run(rt, ['create-mail-draft', ...DRAFT_FLAGS, '--dry-run', '--output', 'json'], BAD_TOKEN);
  const badSwitch = run(rt, ['create-mail-draft', ...DRAFT_FLAGS, '--output', 'json'], { ...BAD_TOKEN, ASKMARCEL_WRITE_COMMANDS: 'create-mail-drafts' });
  const bad = run(rt, ['create-mail-draft', ...DRAFT_FLAGS, '--output', 'json'], DRAFT_ON);
  const readName = run(rt, ['list-drives']);
  // A dry-run of a new draft needs no read, so it runs with no token request.
  const dryRun = run(rt, ['create-mail-draft', ...DRAFT_FLAGS, '--dry-run', '--output', 'json'], DRAFT_ON);
  const badRun = run(rt, ['undo', '../token-cache', '--output', 'json']);
  // The id has the time of this run: the journal keeps a run 30 days, so an id with a fixed date answers run_expired after that.
  const unknownRunId = `${new Date()
    .toISOString()
    .replace(/\.\d{3}Z$/, 'Z')
    .replaceAll(/[-:]/g, '')}-00000000`;
  const unknownRun = run(rt, ['undo', unknownRunId, '--output', 'json']);
  // No option and no terminal (stdin is not one here): the list, and no question.
  const configList = run(rt, ['config', '--output', 'json']);
  const configEnable = run(rt, ['config', '--enable', 'create-mail-draft', '--output', 'json']);
  const all = [version, help, helpJson, docs, missing, unknown, off, offDryRun, badSwitch, bad, readName, dryRun, badRun, unknownRun, configList];
  const stray = [...new Set(all.flatMap((r) => r.strayFiles))];
  return [
    ['--version answers the package version', exited(version.p, 0) && version.out.trim() === PACKAGE.version, `${exitNote(version.p)}, ${version.out.trim()}`],
    [
      '--help lists the 54 write commands, help-json, docs, config and undo, and not mcp',
      exited(help.p, 0) && missingHelp.length === 0 && !helpListed('mcp'),
      missingHelp.length === 0 ? exitNote(help.p) : `missing ${missingHelp.join(', ')}`,
    ],
    [
      'help-json gives the package and 59 entries, mcp, config and undo among them',
      exited(helpJson.p, 0) && manifest.package === PACKAGE.name && names.length === 59 && ['mcp', 'config', 'undo'].every((name) => names.includes(name)),
      `${manifest.package ?? 'no package'}, ${names.length} entries`,
    ],
    ['docs create-mail-draft prints its page', exited(docs.p, 0) && docs.out.startsWith('# `create-mail-draft`'), exitNote(docs.p)],
    [
      'a missing required flag exits 1 before any token request',
      exited(missing.p, 1) && errorCode(missing.out) === 'commander.missingMandatoryOptionValue' && missing.err === '',
      `${exitNote(missing.p)}, ${errorCode(missing.out)}`,
    ],
    [
      'an unknown flag exits 1 before any token request',
      exited(unknown.p, 1) && errorCode(unknown.out) === 'commander.unknownOption' && unknown.err === '',
      `${exitNote(unknown.p)}, ${errorCode(unknown.out)}`,
    ],
    [
      'a command that is off answers write_command_off before any token request, and names config',
      exited(off.p, 1) && errorCode(off.out) === 'write_command_off' && off.out.includes(`${BIN} config --enable create-mail-draft`) && off.err === '',
      `${exitNote(off.p)}, ${errorCode(off.out)}`,
    ],
    [
      '--dry-run of a command that is off shows the draft and says that the command is off',
      exited(offDryRun.p, 0) && offDryRun.out.includes('"dryRun":true') && offDryRun.out.includes('"commandOff":true'),
      exitNote(offDryRun.p),
    ],
    [
      'a bad value of ASKMARCEL_WRITE_COMMANDS answers write_commands_value_invalid',
      exited(badSwitch.p, 1) && errorCode(badSwitch.out) === 'write_commands_value_invalid',
      `${exitNote(badSwitch.p)}, ${errorCode(badSwitch.out)}`,
    ],
    [
      'with the command on, a bad tier token answers env_token_invalid',
      exited(bad.p, 1) && errorCode(bad.out) === 'env_token_invalid',
      `${exitNote(bad.p)}, ${errorCode(bad.out)}`,
    ],
    ['list-drives names @ask-marcel/office-read', exited(readName.p, 1) && readName.out.includes('@ask-marcel/office-read'), exitNote(readName.p)],
    [
      'with the command on, --dry-run shows the draft with no token request and no off note',
      exited(dryRun.p, 0) && dryRun.out.includes('"dryRun":true') && !dryRun.out.includes('commandOff'),
      exitNote(dryRun.p),
    ],
    ['undo refuses a bad run id', exited(badRun.p, 1) && errorCode(badRun.out) === 'invalid_run_id', `${exitNote(badRun.p)}, ${errorCode(badRun.out)}`],
    ['undo says that an unknown run is not in the journal', exited(unknownRun.p, 1) && errorCode(unknownRun.out) === 'run_not_found', `${exitNote(unknownRun.p)}, ${errorCode(unknownRun.out)}`],
    [
      'config with no option and no terminal prints the 51 commands off and asks nothing',
      exited(configList.p, 0) && configList.out.includes('"on":0') && configList.out.includes('"off":51'),
      exitNote(configList.p),
    ],
    [
      'config --enable turns the command on and writes only the switch file under HOME',
      exited(configEnable.p, 0) && configEnable.out.includes('"on":1') && JSON.stringify(written(configEnable)) === JSON.stringify([SWITCH_FILE]),
      `${exitNote(configEnable.p)}, ${written(configEnable).join(', ') || 'no file'}`,
    ],
    ['no file under HOME but the update-notifier configstore', stray.length === 0, stray.length === 0 ? 'clean' : stray.join(', ')],
  ];
};

const MCP_INIT = { jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2024-11-05', capabilities: {}, clientInfo: { name: 'qa', version: '1' } } };
const MCP_LIST = { jsonrpc: '2.0', id: 2, method: 'tools/list', params: {} };
// A tool call that needs no token: the docs of one write command.
const MCP_DOCS = { jsonrpc: '2.0', id: 3, method: 'tools/call', params: { name: 'get-command-docs', arguments: { command: 'create-mail-draft' } } };

type Frame = {
  readonly jsonrpc?: string;
  readonly id?: number;
  readonly result?: {
    readonly serverInfo?: { readonly name?: string };
    readonly tools?: ReadonlyArray<{ readonly name: string }>;
    readonly content?: ReadonlyArray<{ readonly text?: string }>;
  };
};

const frames = (stdout: string): ReadonlyArray<Frame> | string => {
  const lines = stdout.split('\n').filter((l) => l.trim() !== '');
  if (lines.length === 0) return 'no stdout';
  const parsed = lines.map((line): Frame | undefined => {
    try {
      return JSON.parse(line) as Frame;
    } catch {
      return undefined;
    }
  });
  const polluted = parsed.filter((frame) => frame?.jsonrpc !== '2.0').length;
  return polluted === 0 ? (parsed as ReadonlyArray<Frame>) : `STDOUT POLLUTED by ${polluted} non-JSON-RPC line(s)`;
};

const probeMcp = (rt: string): ReadonlyArray<Check> => {
  const served = run(rt, ['mcp'], {}, `${[MCP_INIT, MCP_LIST, MCP_DOCS].map((m) => JSON.stringify(m)).join('\n')}\n`);
  const read = frames(served.out);
  const ok = typeof read !== 'string';
  const server = ok ? (read.find((frame) => frame.id === 1)?.result?.serverInfo?.name ?? '') : '';
  const tools = ok ? (read.find((frame) => frame.id === 2)?.result?.tools ?? []).map((tool) => tool.name).toSorted() : [];
  const docsText = ok ? (read.find((frame) => frame.id === 3)?.result?.content ?? []).map((part) => part.text ?? '').join('') : '';
  return [
    ['the server exits cleanly when its input closes', exited(served.p, 0), exitNote(served.p)],
    ['stdout holds only JSON-RPC frames', ok, ok ? `${read.length} line(s)` : read],
    ['the server is ask-marcel-office-write', server === 'ask-marcel-office-write', server],
    [
      'the tools are exactly list-commands, get-command-docs, run-write-command, run-destructive-command, config, undo and undo-apply',
      JSON.stringify(tools) === JSON.stringify(['config', 'get-command-docs', 'list-commands', 'run-destructive-command', 'run-write-command', 'undo', 'undo-apply']),
      tools.join(', '),
    ],
    ['get-command-docs answers the create-mail-draft page', docsText.startsWith('# `create-mail-draft`'), docsText.split('\n')[0] ?? ''],
    ['no file under HOME but the update-notifier configstore', served.strayFiles.length === 0, served.strayFiles.length === 0 ? 'clean' : served.strayFiles.join(', ')],
  ];
};

const probeLibrary = (rt: string): ReadonlyArray<Check> => {
  // The names of the exports, the count of the commands, and the answer of a command that is off on an empty home.
  const script = `const m = await import('${PACKAGE.name}'); const r = await m.commands['create-mail-draft'].execute({}, {}); process.stdout.write(Object.keys(m).sort().join(',') + ' ' + Object.keys(m.commands).length + ' ' + (r.ok ? 'ran' : r.error.code));`;
  const home = mkdtempSync(join(HOMES, 'home-'));
  const p = spawnSync(rt, rt === 'node' ? ['--input-type=module', '-e', script] : ['-e', script], {
    cwd: ROOT,
    env: { ...CALLER_ENV, HOME: home, USERPROFILE: home },
    stdio: ['ignore', 'pipe', 'pipe'],
    timeout: PROBE_TIMEOUT_MS,
  });
  const out = p.stdout?.toString() ?? '';
  return [
    [
      'the library loads by name with its exports and the 54 commands, and refuses a command that is off',
      exited(p, 0) && out === 'commands,createEnvThenHelperTokenSource,createWriteClient,createWriteCommands,createWriteGraph 54 write_command_off',
      out || (p.stderr?.toString().slice(0, 200) ?? exitNote(p)),
    ],
  ];
};

let fails = 0;
const report = (title: string, checks: ReadonlyArray<Check>): void => {
  console.log(`=== ${title} ===`);
  for (const [label, passed, note] of checks) {
    if (!passed) fails++;
    console.log(`  ${passed ? '✓' : '✗'} ${label} (${note})`);
  }
};
report('bundles', probeBundles());
for (const rt of ['node', 'bun']) {
  report(`cli @ ${rt}`, probeCli(rt));
  report(`mcp stdio @ ${rt}`, probeMcp(rt));
  report(`library @ ${rt}`, probeLibrary(rt));
}
rmSync(HOMES, { recursive: true, force: true });
console.log(`\n${fails === 0 ? 'WRITE BUNDLE OK under node + bun ✓' : `!! ${fails} write bundle FAILURES`}`);
process.exit(fails > 0 ? 1 : 0);
