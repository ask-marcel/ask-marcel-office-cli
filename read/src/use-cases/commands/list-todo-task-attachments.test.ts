import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { fakeGraphClient } from '@ask-marcel/office-core/test-helpers/graph-client-fake.ts';
import type { GraphClient } from '../../infra/graph-client.ts';
import { commands } from '../../composition/read-commands.ts';

const command = commands['list-todo-task-attachments'];
if (!command) throw new Error('list-todo-task-attachments is not registered');

const TASK = { todoTaskListId: 'tl1', todoTaskId: 't1' };

const REPORT = {
  '@odata.type': '#microsoft.graph.taskFileAttachment',
  id: 'AAMkAttach1=',
  name: 'report.pdf',
  size: 4096,
  contentType: 'application/pdf',
  lastModifiedDateTime: '2026-11-20T09:00:00Z',
};

const NOTES = { id: 'AAMkAttach2=', name: 'notes.txt' };

// A Graph whose answer to each GET is `answer`; `paths` holds the path of each call.
const graphThatAnswers = (answer: Result<unknown, GraphError>): { graph: GraphClient; paths: string[] } => {
  const paths: string[] = [];
  const graph = fakeGraphClient({
    get: async (path) => {
      paths.push(path);
      return answer;
    },
  });
  return { graph, paths };
};

const INCOMPLETE: Array<{ missing: string; params: Record<string, string> }> = [
  { missing: 'the task', params: { todoTaskListId: 'tl1' } },
  { missing: 'the list', params: { todoTaskId: 't1' } },
  { missing: 'a list id with text', params: { todoTaskListId: '', todoTaskId: 't1' } },
];

describe('listing the file attachments of a To Do task', () => {
  // A read of the task with an expand of its attachments returns no `attachments`
  // field (live proof 2026-11-26), so this list is the one source of an attachment id.
  it('gives the id, the name, the size, the content type and the last change of each attachment, from one read of the task', async () => {
    const { graph, paths } = graphThatAnswers(ok({ value: [REPORT] }));

    const result = await command.execute(graph, TASK);

    expect(result).toEqual(ok({ value: [REPORT] }));
    expect(paths).toEqual(['/me/todo/lists/tl1/tasks/t1/attachments']);
  });

  it('never gives the bytes of a file: it drops contentBytes when Graph returns it, and keeps the other fields', async () => {
    const { graph } = graphThatAnswers(ok({ value: [{ ...REPORT, contentBytes: 'JVBERi0xLjcK' }, NOTES] }));

    const result = await command.execute(graph, TASK);

    expect(result).toEqual(ok({ value: [REPORT, NOTES] }));
    expect(JSON.stringify(result)).not.toContain('contentBytes');
  });

  it('keeps the page cursor of Graph next to the attachments', async () => {
    const page = { '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/todo/lists/tl1/tasks/t1/attachments?$skip=10', value: [REPORT] };
    const { graph } = graphThatAnswers(ok(page));

    expect(await command.execute(graph, TASK)).toEqual(ok(page));
  });

  it('gives an answer that is not a list of attachments as Graph gave it', async () => {
    const { graph } = graphThatAnswers(ok({ value: 'no list', contentBytes: 'kept: this is not an attachment' }));

    expect(await command.execute(graph, TASK)).toEqual(ok({ value: 'no list', contentBytes: 'kept: this is not an attachment' }));
  });

  it('gives an entry that is not an object as Graph gave it', async () => {
    const { graph } = graphThatAnswers(ok({ value: [null, 'text', REPORT] }));

    expect(await command.execute(graph, TASK)).toEqual(ok({ value: [null, 'text', REPORT] }));
  });

  it('gives the refusal of Graph when the task does not exist', async () => {
    const notFound: GraphError = { type: 'api_error', status: 404, code: 'ErrorItemNotFound', message: 'The specified object was not found in the store.' };
    const { graph } = graphThatAnswers(err(notFound));

    expect(await command.execute(graph, TASK)).toEqual(err(notFound));
  });

  it.each(INCOMPLETE)('refuses a call that does not name $missing, before any read', async ({ params }) => {
    const { graph, paths } = graphThatAnswers(ok({ value: [] }));

    const result = await command.execute(graph, params);

    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.type).toBe('validation_error');
    expect(paths).toEqual([]);
  });

  // Graph says only that the list takes "some" OData parameters, and no live run proved one.
  it.each([{ flag: 'top' }, { flag: 'select' }, { flag: 'expand' }, { flag: 'filter' }])('refuses --$flag, which no live run proved on this list', async ({ flag }) => {
    const { graph, paths } = graphThatAnswers(ok({ value: [] }));

    const result = await command.execute(graph, { ...TASK, [flag]: '1' });

    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toMatchObject({ type: 'validation_error', code: 'unknown_parameter' });
    expect(paths).toEqual([]);
  });

  it('is a read command of the tasks category that takes the two ids of get-todo-task and nothing else', () => {
    expect(command.meta).toMatchObject({
      category: 'tasks',
      effect: 'read',
      graphMethod: 'GET',
      graphPathTemplate: '/me/todo/lists/{todo-task-list-id}/tasks/{todo-task-id}/attachments',
      scopesRequired: ['Tasks.Read'],
    });
    expect(command.meta.options.map((option) => [option.name, option.key, option.required])).toEqual([
      ['todo-task-list-id', 'todoTaskListId', true],
      ['todo-task-id', 'todoTaskId', true],
    ]);
  });

  it('says in its docs that the id it gives is the one remove-todo-task-attachment takes, and that it gives no bytes', () => {
    expect(command.meta.summary).toContain('remove-todo-task-attachment');
    expect(command.meta.responseShape).toContain('`id`, `name`, `size`, `contentType`, `lastModifiedDateTime`');
    expect(command.meta.responseShape).toContain('no `contentBytes`');
  });
});
