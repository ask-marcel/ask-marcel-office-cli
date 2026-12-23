#!/usr/bin/env bun
/*
 * Installs the release tarball as a user does, and starts what it installs.
 *
 *   bun scripts/check-release-tarball.ts [<tarball>]   builds the tarball when none is given
 *   bun scripts/check-release-tarball.ts --selftest    proves that steps 1 to 4 can fail
 *
 *   1. the tarball holds the files of scripts/release-tarball.ts and no other;
 *   2. its manifest is the one of cli/package.json with the registry packages of
 *      the three (each field: the version, the license, the bins, ...), and names
 *      no package of the @ask-marcel scope: these names on npm belong to
 *      somebody else;
 *   3. THIRD-PARTY-NOTICES has the license text of each library that is inside
 *      a bundle, and the bundler names the same libraries; each copyright line
 *      of their sources names a holder that these texts name too;
 *   4. no file of the tarball and no user doc of the repository holds a command
 *      or a sentence that installs or updates a package of that scope;
 *   5. `npm i -g` and `bun add -g` install it in an empty folder with an empty
 *      home. Then each bin answers --version and --help, its MCP server lists
 *      its tools, its answers to `update` and to a command of another program
 *      name no install of that scope, read converts a spreadsheet, and auth
 *      records a token helper that exists.
 *
 * Every run also proves that step 5 can fail (rule 15.10): with the read
 * package removed, the read bin must fail. Needs the npm registry. Never signs in.
 */

import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { buildRichXlsx } from '../read/src/test-helpers/office-fixtures.ts';
import type { Manifest } from './facade-bundle.ts';
import { FACADE, PACKAGES, ROOT, readManifest } from './facade-bundle.ts';
import { sourceOf } from './package-targets.ts';
import { INSIDE, buildReleaseTarball, bundleFiles, dirtyFiles, isRegistryRange, releaseFiles, releaseManifest } from './release-tarball.ts';
import { NOTICES, bundledFolders, bundlerFolders, copiedProblems, libraryFolders, noticeProblems, readLibraries, unknownPrebuilt } from './third-party-notices.ts';

const TOOLS: Readonly<Record<string, ReadonlyArray<string>>> = {
  auth: ['login', 'status'],
  read: ['list-commands', 'get-command-docs', 'run-command'],
  write: ['list-commands', 'get-command-docs', 'run-write-command', 'run-destructive-command', 'config', 'undo', 'undo-apply'],
};

// The commands of the hint probe that a program has itself: it must not run them here.
const OWN_COMMANDS: Readonly<Record<string, ReadonlyArray<string>>> = { auth: ['login', 'token'], read: ['list-drives'], write: ['create-mail-draft'] };

const fileProblems = (files: ReadonlyArray<string>, expected: ReadonlyArray<string>): ReadonlyArray<string> => [
  ...expected.filter((file) => !files.includes(file)).map((file) => `the tarball misses ${file}`),
  ...files.filter((file) => !expected.includes(file)).map((file) => `the tarball holds ${file}, which is not a file of the release`),
];

// The fields that differ from the manifest that the sources give, with the name of each library that is absent.
const differenceProblems = (manifest: Manifest, expected: Manifest): ReadonlyArray<string> => [
  ...[...new Set([...Object.keys(expected), ...Object.keys(manifest)])]
    .filter((field) => !Bun.deepEquals(manifest[field], expected[field], true))
    .map((field) => `package.json has another ${field} than the sources: ${JSON.stringify(manifest[field])}`),
  ...Object.keys(expected.dependencies ?? {})
    .filter((name) => manifest.dependencies?.[name] === undefined)
    .map((name) => `dependencies misses ${name}`),
];

// The fields that npm shows: a facade that loses one makes the comparison above blind for it.
const facadeProblems = (facade: Manifest): ReadonlyArray<string> =>
  ['version', 'license', 'repository', 'engines', 'bin', 'description'].filter((field) => facade[field] === undefined).map((field) => `cli/package.json has no ${field}`);

const manifestProblems = (manifest: Manifest): ReadonlyArray<string> => [
  ...Object.entries(manifest.dependencies ?? {}).flatMap(([name, range]) => [
    ...(name.startsWith('@ask-marcel/') ? [`dependencies names ${name}, which belongs to somebody else on npm`] : []),
    ...(isRegistryRange(range) ? [] : [`dependencies names ${name} at ${range}, which is not a version range of the registry`]),
  ]),
  ...['bundledDependencies', 'bundleDependencies', 'optionalDependencies', 'peerDependencies', 'devDependencies', 'scripts']
    .filter((field) => manifest[field] !== undefined)
    .map((field) => `package.json has the field ${field}`),
];

// What sends a user to a package of the scope: a package manager and the name on
// one line of code, `install <name>` in a sentence, or the `npx -y` of an MCP
// client. A sentence that forbids it puts the name in backticks.
const SENDS_THERE: ReadonlyArray<RegExp> = [
  /\b(?:npm|npx|pnpm|yarn|bunx?)\s[^`\n"']*@ask-marcel\/\S*/,
  /\b(?:install|update|add) @ask-marcel\/\S*/i,
  /["']-y["'],\s*["']@ask-marcel\/[^"']*/,
];

const textProblems = (where: string, text: string): ReadonlyArray<string> =>
  SENDS_THERE.flatMap((pattern) => {
    const found = pattern.exec(text);
    return found === null ? [] : [`${where} sends a user to a package of somebody else: ${found[0].slice(-120)}`];
  });

const USER_DOCS = ['README.md', '{cli,auth,read,write}/*.md'];

const docProblems = async (): Promise<ReadonlyArray<string>> => {
  const paths = USER_DOCS.flatMap((pattern) => [...new Bun.Glob(pattern).scanSync(ROOT)]);
  const texts = await Promise.all(paths.map(async (path) => textProblems(path, await Bun.file(join(ROOT, path)).text())));
  return paths.length === 0 ? ['no user doc was read'] : texts.flat();
};

type Ran = { readonly ok: boolean; readonly stdout: string; readonly out: string };

const run = (cmd: ReadonlyArray<string>, cwd: string, env: Readonly<Record<string, string>>, stdin = ''): Ran => {
  try {
    const proc = Bun.spawnSync([...cmd], { cwd, stdin: Buffer.from(stdin), stdout: 'pipe', stderr: 'pipe', env: { ...env }, timeout: 300_000 });
    const stdout = proc.stdout.toString();
    return { ok: proc.exitCode === 0, stdout, out: `${stdout}${proc.stderr.toString()}` };
  } catch (error) {
    return { ok: false, stdout: '', out: `it did not start: ${error instanceof Error ? error.message : String(error)}` };
  }
};

const MCP_LINES = [
  { jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2024-11-05', capabilities: {}, clientInfo: { name: 'qa', version: '1' } } },
  { jsonrpc: '2.0', method: 'notifications/initialized' },
  { jsonrpc: '2.0', id: 2, method: 'tools/list', params: {} },
];

type Frame = { readonly id?: number; readonly result?: { readonly tools?: ReadonlyArray<{ readonly name: string }> } };

// The tool names of an MCP server, or its raw output when that output is not JSON-RPC alone.
const toolsOf = (stdout: string): string => {
  try {
    const frames = stdout
      .trim()
      .split('\n')
      .map((line) => JSON.parse(line) as Frame);
    return (frames.find((frame) => frame.id === 2)?.result?.tools ?? []).map((tool) => tool.name).join(' ');
  } catch {
    return stdout.slice(0, 200);
  }
};

// The caller's environment with an empty home, and no variable that points npm, Bun or a bin at the real one.
const isolatedEnv = (home: string): Readonly<Record<string, string>> => ({
  ...Object.fromEntries(
    Object.entries(process.env).flatMap(([key, value]) => (value === undefined || /^(ASKMARCEL_|npm_|NPM_|BUN_INSTALL|XDG_)/.test(key) ? [] : [[key, value] as const]))
  ),
  HOME: home,
  USERPROFILE: home,
  BUN_INSTALL: join(home, '.bun'),
});

type Install = { readonly label: string; readonly command: ReadonlyArray<string>; readonly bins: string; readonly facade: string };

const installs = (tarball: string, home: string): ReadonlyArray<Install> => [
  {
    label: 'npm i -g',
    command: ['npm', 'install', '--global', '--prefix', join(home, 'npm'), tarball],
    bins: join(home, 'npm', 'bin'),
    facade: join(home, 'npm', 'lib', 'node_modules', 'ask-marcel-office-cli'),
  },
  {
    label: 'bun add -g',
    command: ['bun', 'add', '--global', tarball],
    bins: join(home, '.bun', 'bin'),
    facade: join(home, '.bun', 'install', 'global', 'node_modules', 'ask-marcel-office-cli'),
  },
];

const binProblems = (install: Install, folder: string, version: string, home: string): ReadonlyArray<string> => {
  const env = isolatedEnv(home);
  const bin = join(install.bins, `ask-marcel-office-${folder}`);
  const answered = run([bin, '--version'], home, env);
  const help = run([bin, '--help'], home, env);
  const served = run([bin, 'mcp'], home, env, `${MCP_LINES.map((line) => JSON.stringify(line)).join('\n')}\n`);
  const tools = toolsOf(served.stdout);
  const hints = ['update', 'login', 'list-drives', 'create-mail-draft', 'token'].filter((name) => !OWN_COMMANDS[folder]?.includes(name)).map((name) => run([bin, name], home, env).out);
  return [
    ...hints.flatMap((hint) => textProblems(`the answer of ${folder}`, hint)),
    ...(answered.ok && answered.stdout.trim() === version ? [] : [`${folder} --version did not answer ${version}: ${answered.out.slice(0, 300)}`]),
    ...(help.ok && help.stdout.includes(`Usage: ask-marcel-office-${folder}`) ? [] : [`${folder} --help failed: ${help.out.slice(0, 300)}`]),
    ...(served.ok && tools === (TOOLS[folder] ?? []).join(' ') ? [] : [`${folder} mcp did not list its tools: ${tools || served.out.slice(0, 300)}`]),
  ].map((problem) => `${install.label}: ${problem}`);
};

// The token helper that the auth bin recorded for read and write in this home.
const helperProblems = async (install: Install, home: string): Promise<ReadonlyArray<string>> => {
  const locator = Bun.file(join(home, '.ask-marcel', 'token-helper.json'));
  const entry = (await locator.exists()) ? ((await locator.json()) as { readonly entry?: string }).entry : undefined;
  return entry !== undefined && existsSync(entry) ? [] : [`${install.label}: the auth bin recorded no token helper that exists (${entry ?? 'none'})`];
};

const installProblems = async (tarball: string, label: string, versions: Readonly<Record<string, string>>): Promise<ReadonlyArray<string>> => {
  const home = mkdtempSync(join(tmpdir(), 'release-consumer-'));
  try {
    const install = installs(tarball, home).find((each) => each.label === label);
    if (install === undefined) return [`no install named ${label}`];
    const env = isolatedEnv(home);
    const installed = run(install.command, home, env);
    if (!installed.ok) return [`${label} failed: ${installed.out.slice(0, 400)}`];
    const bins = PACKAGES.flatMap((folder) => binProblems(install, folder, versions[folder] ?? '', home));
    const helper = await helperProblems(install, home);
    const sheet = join(home, 'sheet.xlsx');
    await Bun.write(sheet, await buildRichXlsx());
    const read = join(install.bins, 'ask-marcel-office-read');
    const converted = run([read, 'convert-local-file-to-markdown', '--path', sheet, '--output', 'json'], home, env);
    rmSync(join(install.facade, INSIDE, '@ask-marcel', 'office-read'), { recursive: true, force: true });
    const control = run([read, '--version'], home, env);
    return [
      ...bins,
      ...helper,
      ...(converted.ok ? [] : [`${label}: read did not convert a spreadsheet: ${converted.out.slice(0, 300)}`]),
      ...(control.ok ? [`${label}: the control passed: the read bin starts with its package removed`] : []),
    ];
  } finally {
    rmSync(home, { recursive: true, force: true });
  }
};

const readTarball = async (tarball: string): Promise<{ readonly files: ReadonlyArray<string>; readonly manifest: Manifest }> => {
  const env = isolatedEnv(tmpdir());
  const files = run(['tar', '-tzf', tarball], tmpdir(), env).stdout.split('\n');
  const manifest = JSON.parse(run(['tar', '-xzOf', tarball, 'package/package.json'], tmpdir(), env).stdout) as Manifest;
  return { files: files.map((file) => file.replace(/^package\//, '')).filter((file) => file !== '' && !file.endsWith('/')), manifest };
};

const LIBRARY_FILE = new RegExp(`^${INSIDE}/@ask-marcel/office-([^/]+)/(.*)$`);

// The bundler's own list for one bundle of the tarball: its source entry in the repository, with the dependencies of its folder left out.
const listedByBundler = async (file: string): Promise<ReadonlyArray<string>> => {
  const [, folder = FACADE, target = file] = LIBRARY_FILE.exec(file) ?? [];
  const { dependencies = {} } = await readManifest(folder);
  return bundlerFolders(join(ROOT, folder, sourceOf(target) ?? ''), Object.keys(dependencies));
};

const licenseProblems = async (tarball: string, files: ReadonlyArray<string>): Promise<ReadonlyArray<string>> => {
  const read = (file: string): string => run(['tar', '-xzOf', tarball, `package/${file}`], tmpdir(), isolatedEnv(tmpdir())).stdout;
  const bundles = bundleFiles(files);
  const texts = bundles.map(read);
  const folders = bundledFolders(texts);
  const listed = (await Promise.all(bundles.map(listedByBundler))).flat();
  return [
    ...listed.filter((folder) => !folders.includes(folder)).map((folder) => `the bundler puts ${folder} in a bundle, and the bundle does not name it`),
    ...unknownPrebuilt(texts).map((folder) => `${folder} has a pre-built file: look which libraries are inside it, and add them to PREBUILT (scripts/third-party-notices.ts)`),
    ...(await copiedProblems(texts)),
    ...noticeProblems(files.includes(NOTICES) ? read(NOTICES) : undefined, await readLibraries(libraryFolders(texts))),
  ];
};

const tarballTexts = async (tarball: string): Promise<ReadonlyArray<string>> => {
  const files = [...(await new Bun.Archive(await Bun.file(tarball).bytes()).files())];
  const texts = await Promise.all(files.map(async ([path, file]) => textProblems(path, await file.text())));
  return files.length === 0 ? ['no file of the tarball was read'] : texts.flat();
};

const main = async (given: string | undefined): Promise<number> => {
  const dir = mkdtempSync(join(tmpdir(), 'release-check-'));
  try {
    const tarball = given === undefined ? await buildReleaseTarball(dir) : resolve(given);
    const packages = await Promise.all(PACKAGES.map(readManifest));
    const versions = Object.fromEntries(packages.map((manifest, index) => [PACKAGES[index] ?? '', manifest.version]));
    const { files, manifest } = await readTarball(tarball);
    const facade = await readManifest(FACADE);
    const problems = [
      ...fileProblems(files, releaseFiles(packages)),
      ...facadeProblems(facade),
      ...differenceProblems(manifest, releaseManifest(facade, packages)),
      ...manifestProblems(manifest),
      ...(await licenseProblems(tarball, files)),
      ...(await tarballTexts(tarball)),
      ...(await docProblems()),
      ...(await installProblems(tarball, 'npm i -g', versions)),
      ...(await installProblems(tarball, 'bun add -g', versions)),
    ];
    for (const problem of problems) console.error(`check-release-tarball: ${problem}`);
    if (problems.length > 0) return 1;
    console.log(`check-release-tarball: ${files.length} files, no foreign or URL dependency, the license text of each bundled library, no text that installs a foreign package, and 3 bins and 3 MCP servers that start after npm i -g and after bun add -g; the control failed as it must.`);
    return 0;
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
};

const selftest = (): number => {
  const one: Manifest = { name: '@x/one', version: '1.0.0', dependencies: { zod: '^4.0.0', unpdf: '>=1.6.2 <1.8.0', xlsx: 'https://example.com/xlsx-1.0.0.tgz' } };
  const facade: Manifest = { name: 'x', version: '3.0.0', scripts: { test: 'x' }, dependencies: { '@x/one': 'workspace:*' }, devDependencies: { core: '1.0.0' } };
  const released = releaseManifest(facade, [one]);
  const files = releaseFiles([one]);
  const cases: ReadonlyArray<readonly [string, boolean]> = [
    ['the release manifest has no problem', manifestProblems(released).length === 0],
    ['the release manifest keeps the registry ranges only', JSON.stringify(released.dependencies) === JSON.stringify({ zod: '^4.0.0', unpdf: '>=1.6.2 <1.8.0' })],
    ['the URL dependency goes into the tarball', files.includes(`${INSIDE}/xlsx/xlsx.mjs`)],
    ['the right file list has no problem', fileProblems(files, files).length === 0],
    ['a stray file is a problem', fileProblems([...files, 'dist/auth.test.js'], files).length === 1],
    ['a missing file is a problem', fileProblems(files.slice(1), files).length === 1],
    ['a name of the scope is a problem', manifestProblems({ ...released, dependencies: { '@ask-marcel/office-read': '1.0.0' } }).length === 1],
    ['a URL dependency is a problem', manifestProblems({ ...released, dependencies: { xlsx: 'https://example.com/x.tgz' } }).length === 1],
    ['a workspace dependency is a problem', manifestProblems({ ...released, dependencies: { a: 'workspace:*' } }).length === 1],
    ['a list of bundled dependencies is a problem', manifestProblems({ ...released, bundledDependencies: ['a'] }).length === 1],
    ['the manifest of the sources has no difference', differenceProblems(released, releaseManifest(facade, [one])).length === 0],
    ...(['version', 'license', 'repository', 'engines', 'bin'] as const).map(
      (field) => [`another ${field} is a problem`, differenceProblems({ ...released, [field]: field === 'bin' ? { x: 'a', y: 'b' } : 'other' }, released).length === 1] as const
    ),
    ['a field that is absent is a problem', differenceProblems({ name: 'x', version: '3.0.0', dependencies: released.dependencies ?? {} }, { ...released, license: 'MIT' }).length === 1],
    ['a library that is absent is a problem', differenceProblems({ ...released, dependencies: { zod: '^4.0.0' } }, released).includes('dependencies misses unpdf')],
    ['a facade with no license is a problem', facadeProblems({ ...facade, repository: 'r', engines: {}, bin: {}, description: 'd' }).length === 1],
    ['the notices are a file of the release', files.includes(NOTICES)],
    ['the bundles are the files that Bun wrote, not a library', bundleFiles(files).length === 5 && bundleFiles(files).includes(`${INSIDE}/@x/one/dist/token.js`)],
    ['a program that is absent is a problem, not a crash', !run(['/nowhere/ask-marcel-office-read'], tmpdir(), {}).ok],
    ['a change that is not committed stops the build', dirtyFiles(' M auth/src/main.ts\n?? x\n').join(' ') === 'auth/src/main.ts x' && dirtyFiles('').length === 0],
    ['npm i of the scope is a problem', textProblems('a', 'Run `npm i -g @ask-marcel/office-auth`.').length > 0],
    ['npx of the scope is a problem', textProblems('a', '-- npx -y @ask-marcel/office-read mcp').length > 0],
    ['the npx of an MCP client is a problem', textProblems('a', '"args": ["-y", "@ask-marcel/office-read", "mcp"]').length > 0],
    ['a sentence that says to install or update the scope is a problem', ['To fix it, install @ask-marcel/x', 'Update @ask-marcel/x'].every((text) => textProblems('a', text).length > 0)],
    ['a warning, an import and a plain name are no problem', textProblems('a', "Do not install `@ask-marcel/x`. import x from '@ask-marcel/x'; `y` lives in @ask-marcel/x").length === 0],
    ['stdout that is not JSON-RPC is no tool list', toolsOf('banner\n') === 'banner\n'],
  ];
  const failed = cases.filter(([, ok]) => !ok);
  for (const [name] of failed) console.error(`check-release-tarball: SELFTEST FAILED: ${name}`);
  if (failed.length === 0) console.log(`check-release-tarball: selftest passed (${cases.length} cases).`);
  return failed.length === 0 ? 0 : 1;
};

process.exit(process.argv.includes('--selftest') ? selftest() : await main(process.argv[2]));
