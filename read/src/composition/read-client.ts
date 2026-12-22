/*
 * The library helper of the read package: the read graph, signed by the tier
 * variables, else by the token helper of the auth package. Its own module
 * with no logger, so the library bundle carries no winston.
 */
import type { TokenSourceOptions } from '@ask-marcel/office-core/composition/token-source.ts';
import type { ReadGraph } from '@ask-marcel/office-core/infra/read-graph.ts';
import { createReadGraph } from '@ask-marcel/office-core/infra/read-graph.ts';
import { buildReadSharePointTokenSource, createEnvThenHelperTokenSource } from './read-token-source.ts';

/** The read graph of the library. `interactive: false` is for a program with no person: no browser, and an error for a token that the helper cannot renew alone. */
export const createReadClient = (options: TokenSourceOptions = {}): ReadGraph =>
  createReadGraph(createEnvThenHelperTokenSource(options), undefined, buildReadSharePointTokenSource(options));
