import { describe, expect, it } from 'bun:test';

/*
 * The zone is one value for the whole process, and other tests set it. So the default is read from a copy of the
 * module that nothing else has loaded: the address with a query is a module of its own.
 */
const FRESH = './date-zone.ts?copy=default';

describe('the date zone of a run that sets none', () => {
  it('is UTC, a zone that each date command can use', async () => {
    const { currentDateZone, setDateZone } = await import('./date-zone.ts');
    const before = currentDateZone();
    setDateZone('Asia/Kolkata');
    try {
      const copy = (await import(FRESH)) as typeof import('./date-zone.ts');
      expect(copy.currentDateZone()).toBe('UTC');
    } finally {
      setDateZone(before);
    }
  });
});
