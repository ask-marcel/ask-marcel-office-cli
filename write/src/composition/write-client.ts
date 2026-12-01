/*
 * The library helper of the write package: the write graph, signed by the
 * tier variables, else by the token helper of the auth package. Its own module
 * with no logger, so the library bundle carries no winston.
 */
import type { TokenSourceOptions } from '@ask-marcel/office-core/composition/token-source.ts';
import type { WriteGraph } from '@ask-marcel/office-core/infra/write-graph.ts';
import { createWriteGraph } from '@ask-marcel/office-core/infra/write-graph.ts';
import { createEnvThenHelperTokenSource } from './write-token-source.ts';

/** The write graph of the library. `interactive: false` is for a program with no person: no browser, and an error for a token that the helper cannot renew alone. */
export const createWriteClient = (options: TokenSourceOptions = {}): WriteGraph => createWriteGraph(createEnvThenHelperTokenSource(options));
