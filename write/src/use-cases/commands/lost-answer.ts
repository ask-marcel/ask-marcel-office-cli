import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { withoutRetryAdvice } from '@ask-marcel/office-core/domain/retry-advice.ts';
import type { WriteCommand } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';

/*
 * The commands that create something, and what to do when the answer of
 * Microsoft to the request that creates it is lost. The item can be there, so
 * the error must not say "retry once": a new try can make a second one. It names
 * the command that shows if the item is there.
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
  'create-drive-folder': 'list-folder-files',
  'copy-drive-item': 'list-folder-files',
};

// No answer came: a network failure, a gateway that waited too long (504), or an
// error with no text (`UnknownError`). Any other error is an answer: Graph says
// what it refused.
const canBeDone = (error: GraphError): boolean => error.type === 'network_error' || (error.type === 'api_error' && (error.status === 504 || error.code === 'UnknownError'));

const lookFirst = (error: GraphError, look: string): GraphError => {
  if (!canBeDone(error)) return error;
  const message = withoutRetryAdvice(error.message);
  const end = `It is not known if Microsoft made the change. Look with \`${look}\` before you try again: a new try can make the same thing a second time.`;
  return { ...error, message: `${message}${message.endsWith('.') ? '' : '.'} ${end}` };
};

// The three requests that create something. A PATCH or a DELETE can run twice.
const lookingGraph = (graph: WriteGraph, look: string): WriteGraph => {
  const told = async <T>(asked: Promise<Result<T, GraphError>>): Promise<Result<T, GraphError>> => {
    const answer = await asked;
    return answer.ok ? answer : err(lookFirst(answer.error, look));
  };
  return {
    ...graph,
    post: async (path, body) => told(graph.post(path, body)),
    postAndWait: async (path, body) => told(graph.postAndWait(path, body)),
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
            return planned.ok ? ok({ ...planned.value, apply: async (graph) => planned.value.apply(lookingGraph(graph, look)) }) : planned;
          },
        }),
  };
};
