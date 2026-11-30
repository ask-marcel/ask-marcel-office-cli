/*
 * The switches of the write package (ADR 0006): the file `write-commands.json`
 * in the `.ask-marcel` folder of the home folder, the variable
 * ASKMARCEL_WRITE_COMMANDS of this process, and the option of a program that
 * uses the library. The CLI, the MCP server and the library entry all get them.
 * This module imports no logger, so the library bundle carries no winston.
 */
import { homedir } from 'node:os';
import type { CommandGate } from '@ask-marcel/office-core/composition/run-registry-command.ts';
import { createBunFileSystem } from '@ask-marcel/office-core/infra/filesystem-bun.ts';
import { createNodeFileSystem } from '@ask-marcel/office-core/infra/filesystem-node.ts';
import type { SwitchDisk } from '../infra/switch-store-file.ts';
import { createSwitchStore, switchFilePath } from '../infra/switch-store-file.ts';
import { checkCommand } from '../use-cases/switches/check-command.ts';
import type { SwitchDeps } from '../use-cases/switches/read-switches.ts';
import { SWITCH_VARIABLE } from '../use-cases/switches/read-switches.ts';
import { WRITE_SWITCH_SET } from '../use-cases/switches/write-switch-set.ts';
import { WRITE_PACKAGE_NAMES } from './write-package-names.ts';

export type WriteSwitchesOptions = {
  /** The home folder; `os.homedir()` when not given. */
  readonly home?: string;
  /** The environment; that of this process when not given. */
  readonly env?: Readonly<Record<string, string | undefined>>;
  /** The disk; the file system of this runtime when not given. */
  readonly disk?: SwitchDisk;
  /** The value that a program gave to `createWriteCommands({ enable })`. */
  readonly enabledInCode?: string;
};

const defaultDisk = (): SwitchDisk => (typeof globalThis.Bun === 'undefined' ? createNodeFileSystem() : createBunFileSystem());

export const buildWriteSwitches = (options: WriteSwitchesOptions = {}): SwitchDeps => {
  const environment = (options.env ?? process.env)[SWITCH_VARIABLE];
  return {
    set: WRITE_SWITCH_SET,
    store: createSwitchStore(switchFilePath(options.home ?? homedir()), options.disk ?? defaultDisk()),
    binName: WRITE_PACKAGE_NAMES.binName,
    ...(environment === undefined ? {} : { environment }),
    ...(options.enabledInCode === undefined ? {} : { enabledInCode: options.enabledInCode }),
  };
};

/** The gate that the shells give to the run of a registry command: it reads the file at each call. */
export const createWriteGate =
  (switches: SwitchDeps): CommandGate =>
  async (request) =>
    checkCommand(switches, request);
