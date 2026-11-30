import type { Result } from '@ask-marcel/office-core/domain/result.ts';

/*
 * The store of the command switches (ADR 0006): the names of the write commands
 * that the user turned on. In production it is one file in the home folder
 * (infra/switch-store-file.ts).
 */

/** `unreadable`: the store holds something that is not the switch format, or the read failed. `io_failed`: the write failed. */
export type SwitchStoreError = { readonly type: 'unreadable' | 'io_failed'; readonly message: string };

export type SwitchStore = {
  /** Where the choice is, as a message names it. */
  readonly path: string;
  /** The names that are on; an empty list when the store is absent. */
  readonly load: () => Promise<Result<ReadonlyArray<string>, SwitchStoreError>>;
  /** Replaces the names that are on. */
  readonly save: (enabled: ReadonlyArray<string>) => Promise<Result<void, SwitchStoreError>>;
};
