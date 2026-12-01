/*
 * The reader that the local commands take (`convert-local-file-to-markdown`,
 * `extract-local-file-images`): the bytes of one file on the disk of the
 * program, read with the file API of the runtime that loads the library. It
 * has no function that writes or deletes. Its own module with no logger, so the
 * library bundle carries no winston.
 */
import { createBunFileSystem } from '@ask-marcel/office-core/infra/filesystem-bun.ts';
import { createNodeFileSystem } from '@ask-marcel/office-core/infra/filesystem-node.ts';
import type { ReadOnlyFileSystem } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';

/** The file reader for `executeLocal(reader, params)` of a local command. */
export const createLocalFileReader = (): ReadOnlyFileSystem => {
  const { readBytes } = typeof globalThis.Bun === 'undefined' ? createNodeFileSystem() : createBunFileSystem();
  return { readBytes };
};
