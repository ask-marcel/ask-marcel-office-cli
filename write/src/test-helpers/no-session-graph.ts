import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { fakeWriteGraph } from '@ask-marcel/office-core/test-helpers/write-graph-fake.ts';

/*
 * A write graph with no session, for the tests of a refusal that must come
 * before the token step: each call fails as the token step fails, and `calls`
 * holds the name of each one. A refusal that comes first leaves `calls` empty.
 */

/** The error of each call of the graph with no session. */
export const NO_SESSION: GraphError = { type: 'auth_failed', message: 'No session. Sign in first.' };

const GRAPH_METHODS = ['get', 'getBinary', 'fetchUrl', 'post', 'patch', 'put', 'delete', 'uploadAttachment'] as const;

export const graphWithNoSession = (): { graph: WriteGraph; calls: string[] } => {
  const calls: string[] = [];
  const refusals = GRAPH_METHODS.map((name) => [
    name,
    async () => {
      calls.push(name);
      return err(NO_SESSION);
    },
  ]);
  return { calls, graph: fakeWriteGraph(Object.fromEntries(refusals) as Partial<WriteGraph>) };
};

const FORM = 'An address has one "@", no space, and a dot in the part after the "@", for example alice@example.com.';

/** The error that a run shows for the bad address at `position` (from 1) of the list of `option`. */
export const recipientRefusal = (option: string, position: number): { source: string; code: string; message: string } => ({
  source: 'validation',
  code: 'invalid_recipient',
  message: `${option}: address ${position} is not a mail address. ${FORM}`,
});
