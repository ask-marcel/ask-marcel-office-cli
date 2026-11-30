/*
 * The `config` of the write package (ADR 0006): the CLI command
 * `config [--list] [--enable <names>] [--disable <names>] [--reset]`. It
 * shows the state of each command with a switch, and changes the file of the
 * user. With no option on a terminal, the CLI command runs the numbered list
 * (config-session.ts). With no terminal it prints the list: it never waits.
 */
import type { Command } from 'commander';
import type { CliOutput } from '@ask-marcel/office-core/composition/cli-shell.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { Terminal } from '../use-cases/ports/terminal.ts';
import { changeSwitches, listSwitches } from '../use-cases/switches/change-switches.ts';
import type { SwitchChange, SwitchChangeFailure, SwitchListing } from '../use-cases/switches/change-switches.ts';
import { runConfigSession } from '../use-cases/switches/config-session.ts';
import type { SwitchDeps } from '../use-cases/switches/read-switches.ts';

/** What `config` needs: the switches, and the terminal of the person when the bin has one. */
export type ConfigShellDeps = { readonly switches: SwitchDeps; readonly terminal?: Terminal };

const VALUES_HELP = 'command names, group names (mail-drafts, mail-state, todo, planner, calendar) or `all`, with a comma between them';

type ConfigOptions = { readonly list?: true; readonly enable?: string; readonly disable?: string; readonly reset?: true };

// The change that the options ask for, or undefined when they ask for none.
const changeOf = (opts: ConfigOptions): SwitchChange | undefined => {
  if (opts.enable === undefined && opts.disable === undefined && opts.reset !== true) return undefined;
  return {
    ...(opts.reset === true ? { reset: true } : {}),
    ...(opts.enable === undefined ? {} : { enable: opts.enable }),
    ...(opts.disable === undefined ? {} : { disable: opts.disable }),
  };
};

// The list, with `saved` after the numbered list of a terminal.
type ConfigAnswer = Result<SwitchListing & { readonly saved?: boolean }, SwitchChangeFailure>;

const answerOf = async (deps: ConfigShellDeps, opts: ConfigOptions): Promise<ConfigAnswer> => {
  const change = changeOf(opts);
  if (change !== undefined) return changeSwitches(deps.switches, change);
  // Only a person at a terminal, who gave no option, gets the questions.
  const asks = opts.list !== true && deps.terminal?.interactive === true;
  return asks ? runConfigSession(deps.switches, deps.terminal) : listSwitches(deps.switches);
};

/** Adds `config` to a CLI. */
export const addConfigCommand = (program: Command, output: CliOutput, deps: ConfigShellDeps): void => {
  program
    .command('config')
    .description(
      'Show or change which write commands are on. Each command that changes Microsoft 365 is off until you turn it on here. With no option on a terminal, it shows a numbered list that you change and save. With no option and no terminal, it prints the list as --list does.'
    )
    .option('--list', 'Print each command with its group, its effect, its state (on or off) and where the state comes from (file, environment or default). It changes nothing.')
    .option('--enable <names>', `Turn commands on: ${VALUES_HELP}.`)
    .option('--disable <names>', 'Turn commands off: the same values as --enable. With --enable in the same call, --enable is done first.')
    .option('--reset', 'Turn each command off. With --enable in the same call, only the names of --enable are on after it.')
    .action(async (opts: ConfigOptions) => {
      const result = await answerOf(deps, opts);
      if (result.ok) {
        output.print(result.value);
        return;
      }
      output.fail(result.error.message, result.error.code, result.error.source);
    });
};
