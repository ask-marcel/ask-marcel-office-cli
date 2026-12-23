import { describe, expect, it } from 'bun:test';
import { normalizeVersionId } from './version-id.ts';

describe('the version id that a person types', () => {
  it('gets .0 when it is a whole number, of one digit or more, because Graph names a version 79.0', () => {
    expect(['4', '79', '128'].map((id) => normalizeVersionId(id))).toEqual(['4.0', '79.0', '128.0']);
  });

  it('stays as it is in each other form', () => {
    for (const id of ['79.0', '12.5', 'v79', '79a', '']) expect(normalizeVersionId(id)).toBe(id);
  });
});
