#!/usr/bin/env bun
/*
 * The release tarball of ask-marcel-office-cli (cli/, ADR 0005): the file that
 * the owner publishes on npm.
 *
 *   bun scripts/release-tarball.ts <out-dir>   writes the tarball and SHA256SUMS
 *
 * Run it on Linux (GNU tar). It builds the four folders itself, and stops when
 * the tree has a change that is not committed: the tarball is the commit, and
 * the same commit and the same Bun give the same bytes.
 *
 * Why not the tarball of `bun pm pack`: it names @ask-marcel/office-auth, -read
 * and -write as npm dependencies, and these names on npm belong to somebody
 * else (plan row HND-01). Why not the local bundle (scripts/facade-bundle.ts):
 *
 *   - `bundledDependencies` makes `npm publish` declare the three names as
 *     dependencies at `*`, and
 *   - `npm i -g` of a package with bundled dependencies leaves the registry
 *     dependencies of the bundled packages as empty folders, so no bin starts.
 *
 * This tarball holds the three packages under dist/node_modules/. npm does not
 * look there, and Node and Bun do when a bin of the facade (dist/auth.js, ...)
 * asks for its package. The manifest names registry packages only.
 *
 * A dependency that is a URL goes into the tarball too (sheetjs has no current
 * release on npm): npm 12 refuses to install a URL dependency by default.
 *
 * THIRD-PARTY-NOTICES has the license text of each library inside the bundles
 * (scripts/third-party-notices.ts).
 */

import { copyFileSync, mkdirSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import type { Manifest } from './facade-bundle.ts';
import { FACADE, PACKAGES, ROOT, bundleManifest, packFolder, readManifest } from './facade-bundle.ts';
import { NOTICES, copiedProblems, libraryFolders, noticesOf, readLibraries } from './third-party-notices.ts';

// Where the files of the facade look first for a package.
export const INSIDE = 'dist/node_modules';

// What a bin of a package needs to run. The library, its declarations and the
// docs stay out: nothing can import a package that is inside the facade.
const PACKAGE_FILES: Readonly<Record<string, ReadonlyArray<string>>> = {
  auth: ['package.json', 'LICENSE', 'dist/cli.js', 'dist/token.js'],
  read: ['package.json', 'LICENSE', 'dist/cli.js'],
  write: ['package.json', 'LICENSE', 'dist/cli.js'],
};

// The files of each URL dependency: what `import('<name>')` loads, and its license.
const VENDORED_FILES: Readonly<Record<string, ReadonlyArray<string>>> = {
  xlsx: ['package.json', 'LICENSE', 'xlsx.mjs'],
};

// A range that the npm registry answers, and not a URL, a file, a git or a workspace specifier.
export const isRegistryRange = (range: string): boolean => /^[\w\s.^~<>=|*-]+$/.test(range);

export const vendoredNames = (packages: ReadonlyArray<Manifest>): ReadonlyArray<string> =>
  Object.entries(bundleManifest({ name: '', version: '' }, packages).dependencies ?? {})
    .filter(([, range]) => !isRegistryRange(range))
    .map(([name]) => name);

// The package.json that npm shows: no workspace scripts, no name of the three packages, registry ranges only.
export const releaseManifest = (facade: Manifest, packages: ReadonlyArray<Manifest>): Manifest => {
  const { bundledDependencies: _bundled, scripts: _scripts, ...kept } = bundleManifest(facade, packages);
  const vendored = vendoredNames(packages);
  return { ...kept, dependencies: Object.fromEntries(Object.entries(kept.dependencies ?? {}).filter(([name]) => !vendored.includes(name))) };
};

const vendoredFiles = (name: string): ReadonlyArray<string> => {
  const files = VENDORED_FILES[name];
  if (files === undefined) throw new Error(`release-tarball: ${name} is a URL dependency with no file list (VENDORED_FILES)`);
  return files;
};

// Every file of the tarball, relative to its package/ folder.
export const releaseFiles = (packages: ReadonlyArray<Manifest>): ReadonlyArray<string> =>
  [
    ...['package.json', 'LICENSE', NOTICES, 'README.md', 'CHANGELOG.md', 'dist/auth.js', 'dist/read.js', 'dist/write.js'],
    ...packages.flatMap((manifest, index) => (PACKAGE_FILES[PACKAGES[index] ?? ''] ?? []).map((file) => `${INSIDE}/${manifest.name}/${file}`)),
    ...vendoredNames(packages).flatMap((name) => vendoredFiles(name).map((file) => `${INSIDE}/${name}/${file}`)),
  ].sort();

// The files that Bun bundled: each one can hold the code of a library.
export const bundleFiles = (files: ReadonlyArray<string>): ReadonlyArray<string> => files.filter((file) => /(?:^|\/)dist\/[^/]+\.js$/.test(file));

export const tarballName = (facade: Manifest): string => `${facade.name}-${facade.version}.tgz`;

const run = (cmd: ReadonlyArray<string>, cwd: string): string => {
  const proc = Bun.spawnSync([...cmd], { cwd, stdout: 'pipe', stderr: 'pipe' });
  if (proc.exitCode !== 0) throw new Error(`release-tarball: \`${cmd.join(' ')}\` failed: ${proc.stderr.toString().slice(0, 400)}`);
  return proc.stdout.toString();
};

const copyInto = (from: string, to: string, files: ReadonlyArray<string>): void => {
  for (const file of files) {
    mkdirSync(dirname(join(to, file)), { recursive: true });
    copyFileSync(join(from, file), join(to, file));
  }
};

const unpack = (folder: string, work: string): string => {
  const dir = join(work, folder);
  mkdirSync(dir);
  run(['tar', '-xzf', join(work, packFolder(folder, work)), '-C', dir, '--strip-components=1'], work);
  return dir;
};

// Sorted names, one owner and the time of the commit: the bytes depend on the content only.
const packDeterministic = (work: string, name: string): string => {
  const time = run(['git', 'log', '-1', '--format=%ct'], ROOT).trim();
  const tar = name.replace(/\.tgz$/, '.tar');
  run(['tar', '--sort=name', `--mtime=@${time}`, '--owner=0', '--group=0', '--numeric-owner', '--mode=u=rwX,go=rX', '--format=ustar', '-cf', tar, 'package'], work);
  run(['gzip', '-9', '-n', '-S', '.gz', tar], work);
  return join(work, `${tar}.gz`);
};

// The changes of `git status --porcelain` that the tarball would hold and its commit would not.
export const dirtyFiles = (status: string): ReadonlyArray<string> =>
  status
    .split('\n')
    .filter((line) => line.trim() !== '')
    .map((line) => line.slice(3));

const buildFolders = (): void => {
  const dirty = dirtyFiles(run(['git', 'status', '--porcelain'], ROOT));
  if (dirty.length > 0) throw new Error(`release-tarball: commit these changes first, the tarball must be the commit: ${dirty.slice(0, 10).join(', ')}`);
  for (const folder of [...PACKAGES, FACADE]) run(['bun', 'run', 'build'], join(ROOT, folder));
};

export const buildReleaseTarball = async (outDir: string): Promise<string> => {
  buildFolders();
  const work = mkdtempSync(join(tmpdir(), 'release-tarball-'));
  try {
    const packages = await Promise.all(PACKAGES.map(readManifest));
    const target = join(work, 'package');
    copyInto(unpack(FACADE, work), target, ['LICENSE', 'README.md', 'CHANGELOG.md', 'dist/auth.js', 'dist/read.js', 'dist/write.js']);
    for (const [index, manifest] of packages.entries()) {
      const folder = PACKAGES[index] ?? '';
      copyInto(unpack(folder, work), join(target, INSIDE, manifest.name), PACKAGE_FILES[folder] ?? []);
    }
    for (const name of vendoredNames(packages)) copyInto(join(ROOT, 'node_modules', name), join(target, INSIDE, name), vendoredFiles(name));
    const bundles = await Promise.all(bundleFiles(releaseFiles(packages)).map((file) => Bun.file(join(target, file)).text()));
    const notices = noticesOf(await readLibraries(libraryFolders(bundles)));
    const copied = await copiedProblems(bundles);
    if (copied.length > 0) throw new Error(`release-tarball: ${copied.join('; ')}`);
    await Bun.write(join(target, NOTICES), notices);
    const facade = await readManifest(FACADE);
    await Bun.write(join(target, 'package.json'), `${JSON.stringify(releaseManifest(facade, packages), null, 2)}\n`);
    const name = tarballName(facade);
    mkdirSync(outDir, { recursive: true });
    copyFileSync(packDeterministic(work, name), join(outDir, name));
    const sum = new Bun.CryptoHasher('sha256').update(await Bun.file(join(outDir, name)).arrayBuffer()).digest('hex');
    await Bun.write(join(outDir, 'SHA256SUMS'), `${sum}  ${name}\n`);
    return join(outDir, name);
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
};

const main = async (): Promise<number> => {
  const outDir = process.argv[2];
  if (outDir === undefined || outDir.startsWith('--')) {
    console.error('release-tarball: name the folder for the tarball, for example `bun scripts/release-tarball.ts release-out`');
    return 1;
  }
  const tarball = await buildReleaseTarball(resolve(outDir));
  console.log(tarball);
  console.log((await Bun.file(join(dirname(tarball), 'SHA256SUMS')).text()).trim());
  return 0;
};

if (import.meta.main) process.exit(await main());
