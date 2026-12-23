/*
 * Format an unknown thrown value into a human-readable string.
 *
 * Replaces `String(err)` in catch blocks. `String(obj)` returns
 * "[object Object]" for plain-object throws and loses the message
 * entirely (SonarJS S6551).
 *
 * Use this in EVERY `catch (e)` block in src/infra/** and in any
 * pure-domain native-API fallback. Safe on any input.
 *
 * See skills/atelier/references/workflow.md (SonarJS table, S6551).
 */

export const formatError = (err: unknown): string => {
  if (err instanceof Error) return err.message;
  // `null` is an object here too: its JSON and its String() are the same text.
  if (typeof err === 'object') {
    try {
      return JSON.stringify(err);
    } catch {
      return '[unstringifiable error]';
    }
  }
  return String(err);
};
