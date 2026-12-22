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
 * A library that npm installs next to the package brings its own license.
 */

import { existsSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { ROOT } from './facade-bundle.ts';

export const NOTICES = 'THIRD-PARTY-NOTICES';

export type Library = { readonly name: string; readonly version: string; readonly license: string; readonly text: string };

const MODULE_LINE = /^\/\/ (.*node_modules\/.*)$/gm;
const LIBRARY_FOLDER = /node_modules\/(?:.*\/node_modules\/)?(?:@[^/]+\/)?[^/]+(?=\/)/;
const LICENSE_FILE = /^(?:licen[cs]e|copying|notice)/i;

const folderOf = (path: string): ReadonlyArray<string> => LIBRARY_FOLDER.exec(path)?.slice(0, 1) ?? [];

const sorted = (folders: ReadonlyArray<string>): ReadonlyArray<string> => [...new Set(folders)].sort();

// The library folders (`node_modules/<name>`) that the text of the bundles names.
export const bundledFolders = (bundles: ReadonlyArray<string>): ReadonlyArray<string> =>
  sorted(bundles.flatMap((bundle) => [...bundle.matchAll(MODULE_LINE)].flatMap((line) => folderOf(line[1] ?? ''))));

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

const selftest = (): number => {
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
  const cases: ReadonlyArray<readonly [string, boolean]> = [
    ['a bundle names each library folder one time', JSON.stringify(bundledFolders([bundle, bundle])) === JSON.stringify(['node_modules/one', 'node_modules/one/node_modules/@x/two'])],
    ['the notices of the libraries have no problem', noticeProblems(noticesOf([one, two]), [one, two]).length === 0],
    ['no file is a problem', noticeProblems(undefined, [one]).length === 1],
    ['a library that is absent is a problem', noticeProblems(noticesOf([one]), [one, two]).length === 1],
    ['another version is a problem', noticeProblems(noticesOf([one]), [{ ...one, version: '1.0.1' }]).length === 1],
    ['a library with no license text is a problem', noticeProblems(noticesOf([one]), [one, { ...two, text: '' }]).length === 1],
    ['no library at all is a problem', noticeProblems(noticesOf([]), []).length === 1],
    ['the build stops at a library with no license text', throws([one, { ...two, text: '' }])],
  ];
  const failed = cases.filter(([, ok]) => !ok);
  for (const [name] of failed) console.error(`third-party-notices: SELFTEST FAILED: ${name}`);
  if (failed.length === 0) console.log(`third-party-notices: selftest passed (${cases.length} cases).`);
  return failed.length === 0 ? 0 : 1;
};

if (import.meta.main) process.exit(selftest());
