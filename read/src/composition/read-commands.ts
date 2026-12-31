import { homedir } from 'node:os';
import { createBunFileSystem } from '@ask-marcel/office-core/infra/filesystem-bun.ts';
import { createNodeFileSystem } from '@ask-marcel/office-core/infra/filesystem-node.ts';
import { CONVERTERS } from '../infra/converters.ts';
import { createTranscriptConsent } from '../infra/transcript-consent-file.ts';
import { createReadCommands } from '../use-cases/commands/index.ts';

/*
 * The read registry, built once for the composition root, the library entry and
 * the single package (ADR 0004): the one place that hands the commands their
 * converters, and the word of the user about meeting transcripts.
 */
const disk = typeof globalThis.Bun === 'undefined' ? createNodeFileSystem() : createBunFileSystem();
const consent = createTranscriptConsent(homedir, disk);

export const commands = createReadCommands(CONVERTERS, consent);
