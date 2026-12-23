#!/usr/bin/env bun
/*
 * THIRD-PARTY-NOTICES of the release tarball: the name, the version and the
 * license text of each library that is inside a bundle. The licenses of these
 * libraries (MIT, ISC, BSD-3-Clause) ask for that text in every copy.
 *
 *   bun scripts/third-party-notices.ts --selftest
 *
 * What is in a bundle comes from the bundle: Bun puts the line
 * `// ../node_modules/<name>/<file>` above the code of each module. The
 * release check compares that answer with a second one, the list of inputs that
 * the bundler itself reports (`bundlerFolders`), so a Bun that stops writing
 * these lines fails the check instead of emptying the file.
 *
 * Some libraries publish one file that a bundler wrote, with the code of other
 * libraries in it. No line names these, so PREBUILT lists them by hand, and a
 * file of that kind that PREBUILT does not know is a problem of the check.
 *
 * An author can also copy a file by hand. A copyright line in it whose holder no
 * license text of that library names stops the build (scripts/copyright-lines.ts).
 * COPIED then says from which library the code is. When the holder is the one of
 * the license text in another spelling, SPELLINGS accepts it for that library.
 *
 * A library that npm installs next to the package brings its own license.
 */

import { existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { missingHolders } from './copyright-lines.ts';
import { ROOT } from './facade-bundle.ts';

export const NOTICES = 'THIRD-PARTY-NOTICES';

// What a pre-built file of a library holds: each entry is the way through the dependencies to one library.
export const PREBUILT: Readonly<Record<string, ReadonlyArray<ReadonlyArray<string>>>> = {
  'node_modules/@so-ric/colorspace': [['color'], ['color', 'color-string'], ['color', 'color-convert'], ['color', 'color-string', 'color-name'], ['text-hex']],
};

// A library with code that its author copied by hand, and the way to each library that the code is from.
const COPIED: Readonly<Record<string, ReadonlyArray<ReadonlyArray<string>>>> = {
  'node_modules/triple-beam': [['winston']],
};

type Spelling = { readonly holder: string; readonly reason: string };

// A holder that the license text of one library names in another spelling, as the message of the check gives it, and why it is the same one.
const SPELLINGS: Readonly<Record<string, ReadonlyArray<Spelling>>> = {};

// A helper that rollup or webpack writes in a file.
const BUNDLER_HELPER = /getDefaultExportFromCjs|__webpack_(?:require|modules)__/;

export type Library = { readonly name: string; readonly version: string; readonly license: string; readonly text: string };

const MODULE_LINE = /^\/\/ (.*node_modules\/.*)$/gm;
const LIBRARY_FOLDER = /node_modules\/(?:.*\/node_modules\/)?(?:@[^/]+\/)?[^/]+(?=\/)/;
const LICENSE_FILE = /^(?:licen[cs]e|copying|notice)/i;

const folderOf = (path: string): ReadonlyArray<string> => LIBRARY_FOLDER.exec(path)?.slice(0, 1) ?? [];

const sorted = (folders: ReadonlyArray<string>): ReadonlyArray<string> => [...new Set(folders)].sort();

// The library folders (`node_modules/<name>`) that the text of the bundles names.
export const bundledFolders = (bundles: ReadonlyArray<string>): ReadonlyArray<string> =>
  sorted(bundles.flatMap((bundle) => [...bundle.matchAll(MODULE_LINE)].flatMap((line) => folderOf(line[1] ?? ''))));

// Where Node finds `name` for the code of `from`: in its own node_modules, or in one above it.
const resolveFrom = (from: string, name: string): string => {
  const own = join(from, 'node_modules', name);
  if (existsSync(join(ROOT, own))) return own;
  if (from === '.') throw new Error(`third-party-notices: ${name} is in PREBUILT or COPIED, as code inside a file of another library, and it is not installed`);
  return resolveFrom(dirname(from), name);
};

// The libraries inside a file of this one, pre-built or copied.
const insideFolders = (folder: string, copied = COPIED): ReadonlyArray<string> => [...(PREBUILT[folder] ?? []), ...(copied[folder] ?? [])].map((names) => names.reduce(resolveFrom, folder));

// Every library whose code is in the bundles: the ones they name, and the ones inside a file of these.
export const libraryFolders = (bundles: ReadonlyArray<string>): ReadonlyArray<string> =>
  sorted(bundledFolders(bundles).flatMap((folder) => [folder, ...insideFolders(folder)]));

// The libraries with a pre-built file that PREBUILT does not know.
export const unknownPrebuilt = (bundles: ReadonlyArray<string>): ReadonlyArray<string> =>
  sorted(
    bundles
      .flatMap((bundle) => bundle.split(/^\/\/ (?=.*node_modules\/)/m).slice(1))
      .filter((part) => BUNDLER_HELPER.test(part))
      .flatMap((part) => folderOf(part.split('\n')[0] ?? ''))
  ).filter((folder) => PREBUILT[folder] === undefined);

type Output = { readonly inputs: Readonly<Record<string, { readonly bytesInOutput: number }>> };

// The same folders from the bundler: it builds `entry` again and says how many bytes of each file stay.
export const bundlerFolders = async (entry: string, external: ReadonlyArray<string>): Promise<ReadonlyArray<string>> => {
  const built = await Bun.build({ entrypoints: [entry], target: 'node', format: 'esm', external: [...external], metafile: true });
  const outputs: ReadonlyArray<Output> = Object.values(built.metafile?.outputs ?? {});
  return sorted(outputs.flatMap((output) => Object.entries(output.inputs).flatMap(([path, input]) => (input.bytesInOutput > 0 ? folderOf(path) : []))));
};

const readText = async (dir: string): Promise<string> => {
  const files = existsSync(dir)
    ? readdirSync(dir)
        .filter((file) => LICENSE_FILE.test(file))
        .sort()
    : [];
  const texts = await Promise.all(files.map((file) => Bun.file(join(dir, file)).text()));
  return texts
    .map((text) => text.replaceAll('\r\n', '\n').trim())
    .filter((text) => text !== '')
    .join('\n\n');
};

export const readLibraries = async (folders: ReadonlyArray<string>): Promise<ReadonlyArray<Library>> =>
  Promise.all(
    folders.map(async (folder) => {
      const { name, version, license } = (await Bun.file(join(ROOT, folder, 'package.json')).json()) as { readonly name: string; readonly version: string; readonly license?: unknown };
      return { name, version, license: typeof license === 'string' ? license : 'see the text', text: await readText(join(ROOT, folder)) };
    })
  );

const LINE = '-'.repeat(80);
const sectionOf = ({ name, version, license, text }: Library): string => `${LINE}\n${name} ${version} (${license})\n${LINE}\n\n${text}\n`;

const INTRO = `The programs of ask-marcel-office-cli hold code of these libraries. Each one is
under its own license, which follows. SheetJS (xlsx) is in dist/node_modules/xlsx
with its LICENSE file.
`;

export const noticesOf = (libraries: ReadonlyArray<Library>): string => {
  const silent = libraries.filter((library) => library.text === '').map((library) => library.name);
  if (silent.length > 0) throw new Error(`third-party-notices: no license text for ${silent.join(', ')}`);
  return [INTRO, ...libraries.map(sectionOf)].join('\n');
};

// What is wrong with the notices of a tarball that holds these libraries.
export const noticeProblems = (notices: string | undefined, libraries: ReadonlyArray<Library>): ReadonlyArray<string> => {
  if (notices === undefined) return [`the tarball has no ${NOTICES}`];
  if (libraries.length === 0) return ['no library was found in the bundles'];
  return libraries.flatMap((library) => {
    if (library.text === '') return [`${library.name} ${library.version} is in a bundle and has no license text`];
    return notices.includes(sectionOf(library)) ? [] : [`${NOTICES} misses ${library.name} ${library.version}, which is in a bundle`];
  });
};

// The source files of libraries that the text of the bundles names. A bundle keeps no copyright line, so the check reads the sources.
const bundledFiles = (bundles: ReadonlyArray<string>): ReadonlyArray<string> =>
  sorted(bundles.flatMap((bundle) => [...bundle.matchAll(MODULE_LINE)].map((line) => (line[1] ?? '').replace(/^(?:\.\.\/)+/, ''))));

// The holders in the code of a library that neither its own license text nor the ones of the libraries inside it name.
// A library with no text of its own is a problem of `noticesOf`: any name would be missing.
const copiedProblem = (folder: string, code: string, own: string, inside: ReadonlyArray<string>, accepted: ReadonlyArray<Spelling>): ReadonlyArray<string> => {
  const missing = missingHolders(code, [own, ...inside].join('\n')).filter((holder) => !accepted.some((one) => one.holder === holder));
  if (own === '' || missing.length === 0) return [];
  return [
    `${folder} has a copyright line of ${missing.join(' and of ')}, and no license text of it names them. Is it code of another library? Add that library to COPIED. Is it the holder of the license text in another spelling? Add the spelling to SPELLINGS, with the reason (both in scripts/third-party-notices.ts)`,
  ];
};

// An entry with no reason says nothing to the next reader: it is a problem, also for a library that is not in a bundle.
const silentSpellings = (spellings: typeof SPELLINGS): ReadonlyArray<string> =>
  Object.entries(spellings).flatMap(([folder, list]) => list.filter(({ reason }) => reason.trim() === '').map(({ holder }) => `SPELLINGS (scripts/third-party-notices.ts) gives no reason for ${holder} of ${folder}`));

type Lists = { readonly copied?: typeof COPIED; readonly spellings?: typeof SPELLINGS };

export const copiedProblems = async (bundles: ReadonlyArray<string>, { copied = COPIED, spellings = SPELLINGS }: Lists = {}): Promise<ReadonlyArray<string>> => {
  const byFolder = Map.groupBy(bundledFiles(bundles), (file) => folderOf(file)[0] ?? '');
  const problems = await Promise.all(
    [...byFolder].map(async ([folder, files]) => {
      const code = await Promise.all(files.map((file) => Bun.file(join(ROOT, file)).text()));
      const inside = await Promise.all(insideFolders(folder, copied).map((each) => readText(join(ROOT, each))));
      return copiedProblem(folder, code.join('\n'), await readText(join(ROOT, folder)), inside, spellings[folder] ?? []);
    })
  );
  return [...silentSpellings(spellings), ...problems.flat()];
};

const selftest = async (): Promise<number> => {
  const one: Library = { name: 'one', version: '1.0.0', license: 'MIT', text: 'Copyright one' };
  const two: Library = { name: '@x/two', version: '2.0.0', license: 'ISC', text: 'Copyright two' };
  const throws = (libraries: ReadonlyArray<Library>): boolean => {
    try {
      return noticesOf(libraries) === '';
    } catch {
      return true;
    }
  };
  const bundle = '// ../node_modules/one/a.js\nx\n// ../node_modules/one/b.js\n// ../node_modules/one/node_modules/@x/two/i.js\n// src/main.ts\n';
  const prebuilt = (name: string): string => `// ../node_modules/${name}/dist/index.cjs.js\nfunction getDefaultExportFromCjs(x) {}\n`;
  const colorspace = libraryFolders([prebuilt('@so-ric/colorspace')]);
  const inside = await readLibraries(colorspace);
  const copiedFile = '// ../node_modules/triple-beam/config/npm.js\n';
  const absent = copiedProblems([copiedFile], { copied: { 'node_modules/triple-beam': [['not-installed']] } }).then(
    () => '',
    (error: unknown) => String(error)
  );
  const spellings: typeof SPELLINGS = { 'node_modules/one': [{ holder: 'contoso inc', reason: 'the license text leaves out the legal form' }] };
  const holderProblem = (folder: string, own: string): ReadonlyArray<string> => copiedProblem(folder, '// Copyright 2020 Contoso, Inc.', own, [], spellings[folder] ?? []);
  // The holder comes from the installed file: a test names no real person.
  const [holder = ''] = missingHolders(await Bun.file(join(ROOT, 'node_modules/triple-beam/config/npm.js')).text(), '');
  const spelledFor = (folder: string, reason = 'a test'): Lists => ({ copied: {}, spellings: { [folder]: [{ holder, reason }] } });
  const cases: ReadonlyArray<readonly [string, boolean]> = [
    ['a bundle names each library folder one time', JSON.stringify(bundledFolders([bundle, bundle])) === JSON.stringify(['node_modules/one', 'node_modules/one/node_modules/@x/two'])],
    ['the notices of the libraries have no problem', noticeProblems(noticesOf([one, two]), [one, two]).length === 0],
    ['no file is a problem', noticeProblems(undefined, [one]).length === 1],
    ['a library that is absent is a problem', noticeProblems(noticesOf([one]), [one, two]).length === 1],
    ['another version is a problem', noticeProblems(noticesOf([one]), [{ ...one, version: '1.0.1' }]).length === 1],
    ['a library with no license text is a problem', noticeProblems(noticesOf([one]), [one, { ...two, text: '' }]).length === 1],
    ['no library at all is a problem', noticeProblems(noticesOf([]), []).length === 1],
    ['a pre-built file brings the libraries inside it', colorspace.length === 6],
    ...['color', 'color-string', 'color-convert', 'color-name', 'text-hex'].map(
      (name) => [`${name} inside @so-ric/colorspace is a problem when it is absent`, noticeProblems(noticesOf(inside.filter((library) => library.name !== name)), inside).length === 1] as const
    ),
    ['a pre-built file that is not known is a problem', unknownPrebuilt([`${prebuilt('one')}// ../node_modules/two/a.js\n`]).join(' ') === 'node_modules/one'],
    ['a pre-built file that is known is no problem', unknownPrebuilt([prebuilt('@so-ric/colorspace')]).length === 0],
    ['a copied file whose library is in COPIED is no problem', (await copiedProblems([copiedFile])).length === 0],
    ['a library that names all its holders is no problem', (await copiedProblems(['// ../../node_modules/winston/lib/winston.js\n', '// src/main.ts\n'], { copied: {} })).length === 0],
    ['a copied file that names somebody else is a problem', (await copiedProblems([copiedFile], { copied: {} })).join('').startsWith('node_modules/triple-beam has a copyright line of ')],
    ['a library of COPIED that is not installed is named', (await absent).includes('not-installed is in PREBUILT or COPIED')],
    ['another holder is a problem, with both ways out', holderProblem('one', 'Contoso').length === 1 && ['contoso inc', 'COPIED', 'SPELLINGS'].every((word) => holderProblem('one', 'Contoso')[0]?.includes(word))],
    ['each holder is named', copiedProblem('one', '// (c) 2020 Contoso\n// (c) 2021 Fabrikam', 'text', [], []).join('').includes('of contoso and of fabrikam,')],
    ['an accepted spelling is no problem for its library', holderProblem('node_modules/one', 'Contoso').length === 0],
    ['an accepted spelling is a problem for another library', holderProblem('node_modules/two', 'Contoso').length === 1],
    ['the check takes a spelling of the library itself', (await copiedProblems([copiedFile], spelledFor('node_modules/triple-beam'))).length === 0],
    ['the check does not take a spelling of another library', (await copiedProblems([copiedFile], spelledFor('node_modules/winston'))).join('').startsWith('node_modules/triple-beam has a copyright line of ')],
    ['a spelling with no reason is a problem', (await copiedProblems([copiedFile], spelledFor('node_modules/triple-beam', ' '))).join('').includes('gives no reason for')],
    ['another holder is a problem next to an accepted spelling', copiedProblem('one', '// (c) 2020 Fabrikam', 'Contoso', [], spellings['node_modules/one'] ?? []).length === 1],
    ['a text of a library inside it counts', copiedProblem('one', '// (c) 2020 Fabrikam', 'Contoso', ['Fabrikam'], []).length === 0],
    ['a library with no license text is left to the check of the texts', holderProblem('one', '').length === 0],
    ['the build stops at a library with no license text', throws([one, { ...two, text: '' }])],
  ];
  const failed = cases.filter(([, ok]) => !ok);
  for (const [name] of failed) console.error(`third-party-notices: SELFTEST FAILED: ${name}`);
  if (failed.length === 0) console.log(`third-party-notices: selftest passed (${cases.length} cases).`);
  return failed.length === 0 ? 0 : 1;
};

if (import.meta.main) process.exit(await selftest());
