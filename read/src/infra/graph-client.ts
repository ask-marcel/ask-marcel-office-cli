import type { SharePointTokenSource } from '@ask-marcel/office-core/use-cases/ports/sharepoint-token-source.ts';
import type { TokenSource } from '@ask-marcel/office-core/use-cases/ports/token-source.ts';
import type { FetchFn, GraphError } from '@ask-marcel/office-core/infra/graph-request.ts';
import type { ReadGraph } from '@ask-marcel/office-core/infra/read-graph.ts';
import { createReadGraph } from '@ask-marcel/office-core/infra/read-graph.ts';

/*
 * The read package's client: the read graph, for the composition root. Read
 * holds the read commands only, so its client has no write member (no
 * put, patch, delete or upload session, and a POST that reaches only the two
 * query endpoints). The write commands and the write graph are in
 * @ask-marcel/office-write (docs/plans/2026-10-01-package-split.md, D9).
 */
type GraphClient = ReadGraph;

// Every bearer comes from the token source, which knows the tiers; the read
// graph only signs requests with them. The SharePoint reader needs a source of
// its own, one token for each host.
const createTokenSourceGraphClient = (tokens: TokenSource, fetchFn: FetchFn = globalThis.fetch, sharePointTokens?: SharePointTokenSource): GraphClient =>
  createReadGraph(tokens, fetchFn, sharePointTokens);

export { createTokenSourceGraphClient };
export type { FetchFn, GraphClient, GraphError };
