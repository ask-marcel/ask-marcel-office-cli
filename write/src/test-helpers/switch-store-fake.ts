import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { SwitchStore } from '../use-cases/ports/switch-store.ts';
import type { SwitchDeps } from '../use-cases/switches/read-switches.ts';
import { WRITE_SWITCH_SET } from '../use-cases/switches/write-switch-set.ts';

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

/** The switches of the write registry on a fake store, with no variable. */
export const switchesOn = (store: SwitchStore): SwitchDeps => ({ set: WRITE_SWITCH_SET, store, binName: 'ask-marcel-office-write' });

/** The switches of a test whose subject is not the gate: each command is on. */
export const switchesAllOn = (): SwitchDeps => switchesOn(createSwitchStoreFake(WRITE_SWITCH_SET.switches.map((item) => item.name)));
