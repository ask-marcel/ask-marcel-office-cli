import { describe, expect, it } from 'bun:test';
import { join } from 'node:path';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { recordTokenHelperLocation } from './token-helper.ts';

// Built with join, as production builds them: the separator is a backslash on Windows.
const LOCATOR = join('/virtual/home', '.ask-marcel', 'token-helper.json');
const COMPILED = { execPath: join('/opt', 'ask-marcel', 'ask-marcel-office-auth.exe'), compiled: true, version: '1.0.0' } as const;

describe('the locator file of a compiled auth bin', () => {
  it('does not write the locator file again when the compiled location is the same', async () => {
    const fs = createFileSystemFake();
    const sameButSpaced = JSON.stringify(COMPILED, null, 2);
    fs.seed(LOCATOR, sameButSpaced);
    await recordTokenHelperLocation(fs, LOCATOR, COMPILED);
    expect(fs.snapshot(LOCATOR)).toBe(sameButSpaced);
    // The same program and version in the entry form is a different location.
    const entryForm = { execPath: COMPILED.execPath, entry: join('/opt', 'ask-marcel', 'token.js'), version: COMPILED.version };
    fs.seed(LOCATOR, JSON.stringify(entryForm));
    await recordTokenHelperLocation(fs, LOCATOR, COMPILED);
    expect(JSON.parse(fs.snapshot(LOCATOR) ?? '')).toStrictEqual(COMPILED);
    await recordTokenHelperLocation(fs, LOCATOR, entryForm);
    expect(JSON.parse(fs.snapshot(LOCATOR) ?? '')).toStrictEqual(entryForm);
  });
});
