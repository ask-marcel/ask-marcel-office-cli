import { afterEach, describe, expect, it } from 'bun:test';
import { mkdtempSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { err, ok } from '../domain/result.ts';
import type { FileSystemError } from '../use-cases/ports/filesystem.ts';
import type { WorkNote } from '../use-cases/ports/run-journal.ts';
import { createNodeFileSystem } from './filesystem-node.ts';
import { createRunJournal } from './run-journal-files.ts';
import type { NoteDisk } from './work-note-files.ts';
import { createWorkNotes } from './work-note-files.ts';

/* The notes of the changes that are at work, on a real disk in a temp folder. */

const dirs: string[] = [];
const scratch = (): string => {
  const dir = mkdtempSync(join(tmpdir(), 'work-notes-'));
  dirs.push(dir);
  return dir;
};

afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

const notesIn = (folder: string, disk: Partial<NoteDisk> = {}): ReturnType<typeof createWorkNotes> => createWorkNotes(folder, { ...createNodeFileSystem(), ...disk });

const keptOf = async (note: WorkNote): Promise<unknown> => ('kept' in note ? note.kept : 'none');

describe('the note of a change', () => {
  it('is for the next work on the same change, only its owner can read it, and its end removes it', async () => {
    const folder = scratch();
    const work = notesIn(folder);
    expect(await work('move a', keptOf)).toEqual(ok('none'));
    await work('move a', async (note) => note.keep({ copy: 1 }));
    const [file = ''] = readdirSync(folder);
    expect(file).toMatch(/^work-[0-9a-f]{32}\.json$/);
    if (process.platform !== 'win32') expect(statSync(join(folder, file)).mode & 0o777).toBe(0o600);
    expect(await work('move A', keptOf)).toEqual(ok('none'));
    expect(await work('move a', keptOf)).toEqual(ok({ copy: 1 }));
    expect(await work('move a', async (note) => note.file)).toEqual(ok(join(folder, file)));
    await work('move a', async (note) => note.end());
    expect(readdirSync(folder)).toEqual([]);
  });

  it('is for one work at a time', async () => {
    const work = notesIn(scratch());
    const both = await work('move a', async () => [await work('move a', keptOf), await work('move b', keptOf)]);
    expect(both).toMatchObject({ ok: true, value: [{ ok: false, error: { type: 'busy' } }, { ok: true }] });
  });

  it('that is not JSON is null, so that its reader refuses it', async () => {
    const folder = scratch();
    const work = notesIn(folder);
    await work('move a', async (note) => note.keep(1));
    writeFileSync(join(folder, readdirSync(folder)[0] ?? ''), '{ not json');
    expect(await work('move a', keptOf)).toEqual(ok(null));
  });

  it('says io_failed when it cannot be read or written', async () => {
    const failed: FileSystemError = { type: 'io_failed', message: 'the disk is full' };
    expect(await notesIn(scratch(), { readJson: async () => err(failed) })('move a', keptOf)).toEqual(err({ type: 'io_failed', message: 'the disk is full' }));
    expect(await notesIn(scratch(), { writeTextAtomic: async () => err(failed) })('move a', async (note) => note.keep(1))).toEqual(
      ok(err({ type: 'io_failed', message: 'the disk is full' }))
    );
  });

  it('has a lock, which goes with the runs of its time when a killed command left it', async () => {
    const folder = scratch();
    const kept: string[] = [];
    await notesIn(folder)('move a', async () => {
      for (const name of readdirSync(folder)) kept.push(name, readFileSync(join(folder, name), 'utf8'));
    });
    const [name = '', text = ''] = kept;
    expect(name).toMatch(/^work-[0-9a-f]{32}\.1\.lock$/);
    expect(readdirSync(folder)).toEqual([]);
    writeFileSync(join(folder, name), text);
    const made = Date.parse((JSON.parse(text) as { at: string }).at);
    const journal = createRunJournal(folder, createNodeFileSystem());
    await journal.removeOlderThan(new Date(made));
    expect(readdirSync(folder)).toEqual([name]);
    await journal.removeOlderThan(new Date(made + 1));
    expect(readdirSync(folder)).toEqual([]);
  });

  it('is removed with the runs of its time, and any other file of that kind stays', async () => {
    const folder = scratch();
    const names = ['a', 'b', 'c', 'd', 'e'].map((letter) => `work-${letter.repeat(32)}.json`);
    const notes = ['{"at":"2026-10-19T09:05:06.000Z"}', '{"at":"2026-10-19T09:05:07.000Z"}', '{"at":1}', 'null', '{ not json'];
    for (const [index, name] of names.entries()) writeFileSync(join(folder, name), notes[index] ?? '');
    writeFileSync(join(folder, 'work-list.json'), '{"at":"2026-10-19T09:05:06.000Z"}');
    expect(await createRunJournal(folder, createNodeFileSystem()).removeOlderThan(new Date('2026-10-19T09:05:07.000Z'))).toEqual(ok(undefined));
    expect(readdirSync(folder).toSorted((a, b) => a.localeCompare(b))).toEqual([...names.slice(1), 'work-list.json']);
  });
});
