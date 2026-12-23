/**
 * The one error shape of every Graph call: the read graph, the write graph and the commands built on them.
 * `hint` is the next step when the command knows it. The message stays the words of Microsoft.
 */
export type GraphError =
  | { type: 'api_error'; status: number; message: string; code?: string; retryAfterSeconds?: number; hint?: string }
  | { type: 'auth_failed'; message: string; code?: string; hint?: string }
  | { type: 'network_error'; message: string; code?: string; hint?: string }
  | { type: 'validation_error'; message: string; code?: string; hint?: string };
