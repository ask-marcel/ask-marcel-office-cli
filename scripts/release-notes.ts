#!/usr/bin/env bun
/*
 * Checks a release tag against the repository, and writes the notes of its GitHub release.
 *
 *   bun scripts/release-notes.ts vX.Y.Z    prints the notes, or fails
 *   bun scripts/release-notes.ts --selftest
 *
 * The tag must be `v` and the version of the facade (cli/package.json), and
 * cli/CHANGELOG.md must start with the dated section of that version:
 * `## X.Y.Z (YYYY-MM-DD)`. The notes are that section and the versions of the
 * three programs at the tag.
 */

import { join } from 'node:path';
import type { Manifest } from './facade-bundle.ts';
import { FACADE, PACKAGES, ROOT, readManifest } from './facade-bundle.ts';

type Release = { readonly tag: string; readonly version: string; readonly changelog: string; readonly programs: ReadonlyArray<Manifest> };
type Notes = { readonly ok: true; readonly text: string } | { readonly ok: false; readonly problem: string };

const HEADING = /^## (\S+)(?: \((\d{4}-\d{2}-\d{2})\))?$/;

const notesOf = ({ tag, version, changelog, programs }: Release): Notes => {
  if (tag !== `v${version}`) return { ok: false, problem: `the tag is ${tag}, and cli/package.json has the version ${version}` };
  const lines = changelog.split(/\r?\n/);
  const start = lines.findIndex((line) => line.startsWith('## '));
  const heading = HEADING.exec(lines[start] ?? '');
  if (heading?.[1] !== version || heading[2] === undefined)
    return { ok: false, problem: `the first section of cli/CHANGELOG.md must be "## ${version} (YYYY-MM-DD)", not "${lines[start] ?? 'nothing'}"` };
  const rest = lines.slice(start + 1);
  const next = rest.findIndex((line) => line.startsWith('## '));
  const body = (next === -1 ? rest : rest.slice(0, next)).join('\n').trim();
  if (body === '') return { ok: false, problem: `the section ${version} of cli/CHANGELOG.md is empty` };
  const versions = programs.map((manifest) => `- \`${Object.keys(manifest.bin ?? {})[0] ?? manifest.name}\` ${manifest.version}`);
  return { ok: true, text: `${body}\n\n### The programs of this release\n\n${versions.join('\n')}\n` };
};

const selftest = (): number => {
  const right: Release = {
    tag: 'v3.0.0',
    version: '3.0.0',
    changelog: '# Changelog\n\n## 3.0.0 (2026-12-22)\n\n### Added\n\n- one\n\n## 2.9.0 (2026-01-01)\n\n- old\n',
    programs: [{ name: '@x/one', version: '1.0.0', bin: { 'x-one': './dist/cli.js' } }],
  };
  const notes = notesOf(right);
  const refused = (change: Partial<Release>, part: string): boolean => {
    const answer = notesOf({ ...right, ...change });
    return !answer.ok && answer.problem.includes(part);
  };
  const cases: ReadonlyArray<readonly [string, boolean]> = [
    ['the notes hold the section and the versions, and no older section', notes.ok && notes.text.startsWith('### Added') && notes.text.includes('`x-one` 1.0.0') && !notes.text.includes('old')],
    ['a tag of another version is refused', refused({ tag: 'v3.0.1' }, 'v3.0.1')],
    ['a tag with no v is refused', refused({ tag: '3.0.0' }, 'the tag is 3.0.0')],
    ['a first section of another version is refused', refused({ changelog: '## 3.1.0 (2026-12-22)\n\n- x\n\n## 3.0.0 (2026-12-22)\n\n- y\n' }, '3.1.0')],
    ['a section with no date is refused', refused({ changelog: '## 3.0.0\n\n- x\n' }, 'YYYY-MM-DD')],
    ['an empty section is refused', refused({ changelog: '## 3.0.0 (2026-12-22)\n\n## 2.9.0\n' }, 'is empty')],
    ['a changelog with no section is refused', refused({ changelog: '# Changelog\n' }, 'YYYY-MM-DD')],
  ];
  const failed = cases.filter(([, ok]) => !ok);
  for (const [name] of failed) console.error(`release-notes: SELFTEST FAILED: ${name}`);
  if (failed.length === 0) console.log(`release-notes: selftest passed (${cases.length} cases).`);
  return failed.length === 0 ? 0 : 1;
};

const main = async (tag: string | undefined): Promise<number> => {
  if (tag === undefined) {
    console.error('release-notes: name the tag, for example `bun scripts/release-notes.ts v3.0.0`');
    return 1;
  }
  const facade = await readManifest(FACADE);
  const changelog = await Bun.file(join(ROOT, FACADE, 'CHANGELOG.md')).text();
  const notes = notesOf({ tag, version: facade.version, changelog, programs: await Promise.all(PACKAGES.map(readManifest)) });
  if (!notes.ok) {
    console.error(`release-notes: ${notes.problem}`);
    return 1;
  }
  console.log(notes.text);
  return 0;
};

process.exit(process.argv[2] === '--selftest' ? selftest() : await main(process.argv[2]));
