import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { withoutRetryAdvice } from '@ask-marcel/office-core/domain/retry-advice.ts';
import type { WriteCommand } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';

/*
 * The commands that create something, and what to do when the answer of
 * Microsoft to the request that creates it is lost. The item can be there, so
 * the error must not say "retry once": a new try can make a second one. Its hint
 * names the command that shows if the item is there.
 */

/** For each command that creates something, the read command that shows it. */
export const LOOK_FIRST: Readonly<Record<string, string>> = {
  'create-mail-draft': 'find-mail-drafts',
  'create-reply-draft': 'find-mail-drafts',
  'create-forward-draft': 'find-mail-drafts',
  'create-mail-folder': 'list-mail-folders',
  'add-mail-draft-attachment': 'list-mail-attachments',
  'create-todo-list': 'list-todo-task-lists',
  'create-todo-task': 'list-todo-tasks',
  'move-todo-task': 'list-todo-tasks',
  'apply-todo-ops': 'list-todo-tasks',
  'add-todo-task-step': 'get-todo-task',
  'add-todo-linked-resource': 'list-todo-linked-resources',
  'add-todo-task-attachment': 'list-todo-task-attachments',
  'create-calendar-draft': 'list-calendar-view',
  'add-calendar-draft-attachment': 'list-calendar-event-attachments',
  'create-planner-bucket': 'list-plan-buckets',
  'create-planner-task': 'list-plan-tasks',
  'copy-drive-item': 'list-folder-files',
};

// The codes of a server error (5xx) whose outcome is known. Nothing was made: no
// room left, the name is there already, or an action that Microsoft does not have.
// Or the copy goes on, and copy-drive-item says itself where to look for it.
const STILL_RUNNING = 'long_action_still_running';
const OUTCOME_KNOWN: ReadonlySet<string> = new Set(['quotaLimitReached', 'ErrorQuotaExceeded', 'nameAlreadyExists', 'notSupported', STILL_RUNNING]);

// No answer came, or the server failed (each 5xx, also an empty 502 of a gateway):
// Microsoft can have made the item before that. A 4xx is a refusal.
const canBeDone = (error: GraphError): boolean =>
  error.type === 'network_error' || (error.type === 'api_error' && error.status >= 500 && (error.code === undefined || !OUTCOME_KNOWN.has(error.code)));

const advised = (error: GraphError, known: string, look: string): GraphError => ({
  ...error,
  message: withoutRetryAdvice(error.message),
  hint: `${known} Look with \`${look}\` before you try again: a new try can make the same thing a second time.`,
});

const lookFirst = (error: GraphError, look: string): GraphError => (canBeDone(error) ? advised(error, 'It is not known if Microsoft made the change.', look) : error);

// Microsoft accepted a long action (a copy) and then something failed: the action
// itself, or the question how far it is, also with a 4xx. All or a part can be there.
const lookAfterAccepted = (error: GraphError, look: string): GraphError =>
  error.code === STILL_RUNNING ? error : advised(error, 'Microsoft accepted the request before this error, so all or a part of it can be there.', look);

// The three requests that create something. A PATCH or a DELETE can run twice.
const lookingGraph = (graph: WriteGraph, look: string): WriteGraph => {
  const told = async <T>(asked: Promise<Result<T, GraphError>>): Promise<Result<T, GraphError>> => {
    const answer = await asked;
    return answer.ok ? answer : err(lookFirst(answer.error, look));
  };
  return {
    ...graph,
    post: async (path, body) => told(graph.post(path, body)),
    postAndWait: async (path, body) => {
      let accepted = false;
      const onAccepted = (): void => {
        accepted = true;
      };
      const answer = await graph.postAndWait(path, body, { onAccepted });
      if (answer.ok) return answer;
      return err(accepted ? lookAfterAccepted(answer.error, look) : lookFirst(answer.error, look));
    },
    uploadAttachment: async (target, file) => told(graph.uploadAttachment(target, file)),
  };
};

/** The command `name`, whose errors say to look first when it creates something. */
export const withLookFirst = (name: string, command: WriteCommand): WriteCommand => {
  const look = LOOK_FIRST[name];
  if (look === undefined) return command;
  const { plan } = command;
  return {
    ...command,
    execute: async (graph, params, files) => command.execute(lookingGraph(graph, look), params, files),
    ...(plan === undefined
      ? {}
      : {
          plan: async (reads, params, files) => {
            const planned = await plan(reads, params, files);
            return planned.ok ? ok({ ...planned.value, apply: async (graph, notes) => planned.value.apply(lookingGraph(graph, look), notes) }) : planned;
          },
        }),
  };
};
