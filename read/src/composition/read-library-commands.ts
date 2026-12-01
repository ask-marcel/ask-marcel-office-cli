/*
 * The registry of the library entry: the read commands, with the bin names of
 * the three packages in the texts that a program reads (the message of an
 * error, the meta, the `note` of an answer). The bin and the MCP server keep
 * the registry with the placeholders, and fill them when they print.
 */
import { withFilledNames } from '@ask-marcel/office-core/use-cases/commands/filled-commands.ts';
import { commands } from './read-commands.ts';
import { SINGLE_PACKAGE_NAMES } from './single-package-names.ts';

export const libraryCommands = withFilledNames(commands, SINGLE_PACKAGE_NAMES);
