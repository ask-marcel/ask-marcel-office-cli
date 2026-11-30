import type { SwitchSet } from '../../domain/command-switches.ts';
import { switchSetOf } from '../../domain/command-switches.ts';
import { commands } from '../commands/write-commands.ts';

/**
 * The switches of the write registry (ADR 0006): each command that changes the
 * tenant, with its group, and the PDF conversions that are always on. Derived
 * from the registry, so a new command gets a switch with no other change.
 */
export const WRITE_SWITCH_SET: SwitchSet = switchSetOf(Object.entries(commands).map(([name, command]) => ({ name, category: command.meta.category, effect: command.meta.effect })));
