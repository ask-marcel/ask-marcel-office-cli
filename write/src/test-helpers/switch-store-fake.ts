import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { SwitchStore } from '../use-cases/ports/switch-store.ts';

/**
 * An in-memory store of the command switches. `enabled` holds the names that
 * are on (a test reads it after a save). `unreadable` makes each load answer
 * `unreadable` with that text, and `failSaves` each save answer `io_failed`.
 */
export type SwitchStoreFake = SwitchStore & { readonly enabled: () => ReadonlyArray<string>; readonly loads: () => number };

export const SWITCH_FILE = '/home/u/.ask-marcel/write-commands.json';

export const createSwitchStoreFake = (initial: ReadonlyArray<string> = [], options: { readonly unreadable?: string; readonly failSaves?: string } = {}): SwitchStoreFake => {
  let enabled = initial;
  let loads = 0;
  return {
    path: SWITCH_FILE,
    enabled: () => enabled,
    loads: () => loads,
    load: async () => {
      loads += 1;
      return options.unreadable === undefined ? ok(enabled) : err({ type: 'unreadable', message: options.unreadable });
    },
    save: async (names) => {
      if (options.failSaves !== undefined) return err({ type: 'io_failed', message: options.failSaves });
      enabled = names;
      return ok(undefined);
    },
  };
};
