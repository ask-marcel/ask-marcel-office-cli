import { describe, expect, it } from 'bun:test';
import { join } from 'node:path';
import { changedIn, changedOf, wordOf } from './changed-lines.ts';
import type { Ran, ScratchRepo } from './scratch-repo.ts';
import { SCRATCH_REPO_MS, inScratchRepo } from './scratch-repo.ts';

const TEN = Array.from({ length: 10 }, (_, at) => `export const n${at + 1} = ${at + 1};`);
const text = (lines: ReadonlyArray<string>): string => `${lines.join('\n')}\n`;

// What `mutate-changed.sh --lines` prints for a branch that starts at `before` and ends as `change` leaves it,
// against `from`, or against that start.
const listed = (before: Readonly<Record<string, string>>, change: (repo: ScratchRepo) => void, from?: string, env: Readonly<Record<string, string>> = {}): Ran => {
  const seen: Ran[] = [];
  inScratchRepo((repo) => {
    for (const [path, content] of Object.entries(before)) repo.write(path, content);
    const base = repo.commit('chore: start');
    change(repo);
    seen.push(repo.run(['bash', join(import.meta.dir, 'mutate-changed.sh'), '--lines'], { BASE: from ?? base, ...env }));
  });
  return seen[0] ?? { code: -1, out: '', err: '' };
};

describe('the changed lines of a branch', () => {
  it(
    'are the new lines, and the places where lines only went out',
    () => {
      const after = [...TEN.slice(0, 2), 'export const n3 = 33;', 'export const n4 = 44;', ...TEN.slice(4, 6), ...TEN.slice(8), 'export const n11 = 11;'];
      const ran = listed({ 'src/domain/a.ts': text(TEN) }, (repo) => {
        repo.write('src/domain/a.ts', text(after));
        repo.commit('feat: change');
      });

      expect(ran).toMatchObject({ code: 0, out: 'src/domain/a.ts:3-4+9-9+6^\n' });
    },
    SCRATCH_REPO_MS
  );

  it(
    'are all lines of a new file, also of one that git does not know yet, and none of a file that only moved',
    () => {
      const ran = listed({ 'src/domain/old.ts': text(TEN) }, (repo) => {
        repo.git(['mv', 'src/domain/old.ts', 'src/domain/moved.ts']);
        repo.write('src/use-cases/new.ts', text(TEN.slice(0, 3)));
        repo.commit('feat: new');
        repo.write('src/use-cases/unknown.ts', 'export const a = 1;\nexport const b = 2;');
      });

      expect(ran).toMatchObject({ code: 0, out: 'src/use-cases/new.ts:1-3\nsrc/use-cases/unknown.ts:1-2\n' });
    },
    SCRATCH_REPO_MS
  );

  it(
    'are found in a file that had a name with a space, or one that git writes in quotes, before it moved',
    () => {
      const ran = listed({ 'src/domain/old name.ts': text(TEN), 'src/domain/ä\t.ts': text(TEN.map((line) => `${line} // other text`)) }, (repo) => {
        repo.git(['mv', 'src/domain/old name.ts', 'src/domain/one.ts']);
        repo.git(['mv', 'src/domain/ä\t.ts', 'src/domain/two.ts']);
        repo.write('src/domain/one.ts', text([...TEN, 'export const n11 = 11;']));
        repo.write('src/domain/two.ts', text(['// first', ...TEN.map((line) => `${line} // other text`)]));
        repo.commit('feat: move and change');
      });

      expect(ran).toMatchObject({ code: 0, out: 'src/domain/one.ts:11-11\nsrc/domain/two.ts:1-1\n' });
    },
    SCRATCH_REPO_MS
  );

  it(
    'hold a line that is not committed yet, at its place in the file as it is now',
    () => {
      const ran = listed({ 'src/domain/a.ts': text(TEN) }, (repo) => {
        repo.write('src/domain/a.ts', text([...TEN, 'export const n11 = 11;']));
        repo.commit('feat: last');
        repo.write('src/domain/a.ts', text(['// first', ...TEN, 'export const n11 = 11;']));
      });

      expect(ran).toMatchObject({ code: 0, out: 'src/domain/a.ts:1-1+12-12\n' });
    },
    SCRATCH_REPO_MS
  );

  it(
    'leave out a line that only the base changed since the branch began, and every file outside the scope',
    () => {
      const start = { 'src/domain/a.ts': text(TEN), 'src/domain/a.test.ts': '\n', 'src/infra/b.ts': '\n' };
      const branchBesideMain = (repo: ScratchRepo): void => {
        repo.git(['checkout', '-q', '-b', 'work']);
        for (const path of ['src/domain/a.test.ts', 'src/infra/b.ts']) repo.write(path, 'export const c = 3;\n');
        repo.write('src/domain/a.ts', text([...TEN, 'export const n11 = 11;']));
        repo.commit('feat: work');
        repo.git(['checkout', '-q', 'main']);
        repo.write('src/domain/a.ts', text(['// main', ...TEN]));
        repo.commit('feat: main');
        repo.git(['checkout', '-q', 'work']);
      };

      expect(listed(start, branchBesideMain, 'main')).toMatchObject({ code: 0, out: 'src/domain/a.ts:11-11\n' });
    },
    SCRATCH_REPO_MS
  );

  it(
    'leave out the source of a test when only the test changed, and divide only what is left over the shards',
    () => {
      const start = { 'src/domain/a.ts': text(TEN), 'src/domain/a.test.ts': '\n', 'src/domain/b.ts': text(TEN), 'src/domain/c.ts': text(TEN) };
      const shard = (index: string): Ran =>
        listed(
          start,
          (repo) => {
            for (const path of ['src/domain/a.test.ts', 'src/domain/b.ts', 'src/domain/c.ts']) repo.write(path, '// new\n');
            repo.commit('test: change');
          },
          undefined,
          { SHARD_INDEX: index, SHARD_COUNT: '2' }
        );

      expect(shard('0')).toMatchObject({ code: 0, out: 'src/domain/b.ts:1-1\n' });
      expect(shard('1')).toMatchObject({ code: 0, out: 'src/domain/c.ts:1-1\n' });
      expect(shard('2').code).not.toBe(0);
    },
    SCRATCH_REPO_MS
  );

  it(
    'fail the run when the branch and the base have no commit in common',
    () => {
      const ran = listed({ 'src/domain/a.ts': text(TEN) }, (repo) => {
        repo.git(['checkout', '-q', '--orphan', 'other']);
        repo.commit('feat: other');
      });

      expect(ran).toMatchObject({ out: '' });
      expect(ran.code).not.toBe(0);
    },
    SCRATCH_REPO_MS
  );

  it(
    'come out the same whatever git is told on this computer about the form of a diff',
    () => {
      const ran = listed({ 'src/domain/a.ts': text(TEN) }, (repo) => {
        for (const [key, value] of [
          ['diff.noprefix', 'true'],
          ['color.ui', 'always'],
          ['diff.external', 'false'],
          ['diff.renames', 'false'],
        ] as const)
          repo.git(['config', key, value]);
        repo.git(['mv', 'src/domain/a.ts', 'src/domain/b.ts']);
        repo.write('src/domain/b.ts', text([...TEN.slice(0, 9), 'export const n10 = 0;']));
        repo.commit('feat: move and change');
      });

      expect(ran).toMatchObject({ code: 0, out: 'src/domain/b.ts:10-10\n' });
    },
    SCRATCH_REPO_MS
  );

  it(
    'fail the run on a path that Stryker would read as a pattern, where the file would go out without a word',
    () => {
      const ran = listed({}, (repo) => {
        repo.write('src/domain/[id].ts', 'export const a = 1;\n');
        repo.commit('feat: odd');
      });

      expect(ran).toMatchObject({ code: 1, out: '' });
      expect(ran.err).toContain('Stryker cannot take these paths as they are: src/domain/[id].ts');
    },
    SCRATCH_REPO_MS
  );

  it(
    'have the paths of the folder that the command runs in, as Stryker does',
    () => {
      const seen: Ran[] = [];
      inScratchRepo((repo) => {
        repo.write('packages/one/src/domain/a.ts', text(TEN));
        const base = repo.commit('chore: start');
        repo.write('packages/one/src/domain/a.ts', text(TEN.slice(1)));
        repo.write('packages/one/src/domain/b.ts', 'export const b = 1;\n');
        repo.write('files', 'src/domain/a.ts\nsrc/domain/b.ts\n');
        seen.push(repo.run(['bash', '-c', `cd packages/one && bun run "${join(import.meta.dir, 'changed-lines.ts')}" ${base} < ../../files`]));
      });

      expect(seen).toMatchObject([{ code: 0, out: 'src/domain/a.ts:0^\nsrc/domain/b.ts:1-2\n' }]);
    },
    SCRATCH_REPO_MS
  );
});

describe('reading a diff', () => {
  it('takes no line of a file for a header', () => {
    const diff = text([
      'diff --git a/src/a.ts b/src/a.ts',
      '--- a/src/a.ts',
      '+++ b/src/a.ts',
      '@@ -1,0 +2,2 @@ export',
      '+@@ -9 +9 @@',
      '+++ b/src/other.ts',
      '@@ -5 +7 @@',
      '-diff --git a/x b/x',
      '+x',
    ]);

    expect(changedIn(diff)).toStrictEqual([
      {
        path: 'src/a.ts',
        spans: [
          [2, 3],
          [7, 7],
        ],
        gaps: [],
      },
    ]);
    expect(changedIn('')).toStrictEqual([]);
  });

  it('writes each file as one word that is read back the same, and reads no other word', () => {
    const changed = {
      path: 'src/domain/a-b.ts',
      spans: [
        [1, 20],
        [33, 33],
      ],
      gaps: [40, 0],
    } as const;

    expect(wordOf(changed)).toBe('src/domain/a-b.ts:1-20+33-33+40^+0^');
    expect(changedOf(wordOf(changed))).toStrictEqual(changed);
    const odd = ['src/a.ts', 'src/a.ts:', ':1-2', 'src/a.ts:1', 'src/a.ts:1-2,3-4', 'src/*.ts:1-2', 'src/a.ts:1-2+', ''];
    expect(odd.filter((word) => changedOf(word) !== undefined)).toStrictEqual([]);
  });
});
