import type { GraphError } from '../domain/graph-error.ts';
import type { Result } from '../domain/result.ts';
import { err, ok } from '../domain/result.ts';
import type { LongActionOptions } from '../use-cases/ports/graph.ts';
import type { FetchFn, GraphRequestCore } from './graph-request.ts';
import { apiErrorFrom, isAllowedFetchUrlHost, wrapNetworkError } from './graph-request.ts';
import { REQUEST_TIMEOUT_MS, requestTarget } from './network-error.ts';

/*
 * A long action of Graph (the copy of a drive item): Graph accepts the POST
 * with 202 and puts a monitor URL in `Location`. The monitor needs no token:
 * Microsoft documents it as short-lived and unique to the caller. So the poll
 * sends no token, and only to a host on the Microsoft allow-list. The poll
 * waits 1 s, then twice as long each time up to 5 s, until 60 s.
 */

/** The time source of the poll: a test moves it forward with no real delay. */
export type WaitClock = {
  readonly now: () => number;
  readonly wait: (ms: number) => Promise<void>;
};

export const SYSTEM_CLOCK: WaitClock = {
  now: () => Date.now(),
  wait: async (ms) => new Promise((resolve) => setTimeout(resolve, ms)),
};

const DEADLINE_MS = 60_000;
const FIRST_WAIT_MS = 1000;
const LONGEST_WAIT_MS = 5000;

type MonitorAnswer = {
  readonly status?: unknown;
  readonly error?: { readonly code?: unknown; readonly message?: unknown };
};

const monitorHost = (url: string): string | undefined => {
  try {
    return new URL(url).host;
  } catch {
    return undefined;
  }
};

const failureOf = (answer: MonitorAnswer): GraphError => {
  const code = typeof answer.error?.code === 'string' ? { code: answer.error.code } : {};
  const message = typeof answer.error?.message === 'string' ? answer.error.message : 'Graph stopped the action with no reason.';
  return { type: 'api_error', status: 500, message, ...code };
};

const pollOnce = async (fetchFn: FetchFn, monitor: string): Promise<Result<MonitorAnswer, GraphError>> => {
  try {
    const res = await fetchFn(monitor, {
      method: 'GET',
      signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
    });
    if (!res.ok) return err(await apiErrorFrom(res, monitor));
    return ok((await res.json()) as MonitorAnswer);
  } catch (e: unknown) {
    return err(wrapNetworkError(e, 'GET', `${requestTarget(monitor)} (monitor)`, 'json'));
  }
};

const stillRunning = (monitor: string): GraphError => ({
  type: 'api_error',
  status: 504,
  code: 'long_action_still_running',
  message: `Graph did not complete the action in ${DEADLINE_MS / 1000} s. It continues on the server. Its monitor is ${monitor}.`,
});

const poll = async (fetchFn: FetchFn, clock: WaitClock, monitor: string): Promise<Result<unknown, GraphError>> => {
  const deadline = clock.now() + DEADLINE_MS;
  let next = FIRST_WAIT_MS;
  while (clock.now() < deadline) {
    await clock.wait(Math.min(next, deadline - clock.now()));
    next = Math.min(next * 2, LONGEST_WAIT_MS);
    const answer = await pollOnce(fetchFn, monitor);
    if (!answer.ok) return answer;
    if (answer.value.status === 'completed') return answer;
    if (answer.value.status === 'failed') return err(failureOf(answer.value));
  }
  return err(stillRunning(monitor));
};

const locationOf = async (res: Response): Promise<unknown> => res.headers.get('location');

/** What a long action needs: the signed request core, the unsigned fetch of the monitor, and the clock. */
export type LongActionDeps = {
  readonly core: GraphRequestCore;
  readonly fetchFn: FetchFn;
  readonly clock: WaitClock;
};

/** POST the action, then poll its monitor: the answer of the monitor when the action completes. */
export const runLongAction = async (deps: LongActionDeps, path: string, body: unknown, options?: LongActionOptions): Promise<Result<unknown, GraphError>> => {
  const accepted = await deps.core.json('basic', 'POST', path, {
    body,
    readBody: locationOf,
  });
  if (!accepted.ok) return accepted;
  options?.onAccepted?.();
  const monitor = accepted.value;
  if (typeof monitor !== 'string')
    return err({
      type: 'api_error',
      status: 502,
      message: 'Graph accepted the action but gave no monitor URL.',
    });
  const host = monitorHost(monitor);
  if (host === undefined || !isAllowedFetchUrlHost(host)) {
    return err({
      type: 'network_error',
      message: `The monitor URL host ${host ?? monitor} is not in the Microsoft allow-list.`,
    });
  }
  return poll(deps.fetchFn, deps.clock, monitor);
};
