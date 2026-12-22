import { z } from 'zod';
import { buildListCommand } from '@ask-marcel/office-core/use-cases/commands/build-command.ts';
import type { ReadCommand, ReadCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { odataQueryOptions } from '@ask-marcel/office-core/use-cases/commands/odata-query.ts';
import { keepTop, TOP_IGNORED_SHAPE, TOP_IGNORED_SUMMARY } from './client-side-top.ts';

const baseSchema = z.object({}).strict();
const { execute: list, schema } = buildListCommand(() => '/me/planner/tasks', baseSchema);

// `list` refuses a bad --top before the Graph call, so the cut reads a --top that the schema accepted.
const execute: ReadCommand['execute'] = async (graph, params) => keepTop(await list(graph, params), params['top']);

const meta: ReadCommandMeta = {
  summary: `List every Microsoft Planner task assigned to or owned by the signed-in user, across all plans. A task with no assignee can be absent: for each task of one plan, with or without an assignee, use \`list-plan-tasks\`. ${TOP_IGNORED_SUMMARY}`,
  category: 'tasks',
  graphMethod: 'GET',
  graphPathTemplate: '/me/planner/tasks',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/planneruser-list-tasks',
  options: [...odataQueryOptions],
  example: '{read-bin} list-planner-tasks',
  responseShape: `collection of Microsoft Graph \`plannerTask\` resources under \`value[]\`. ${TOP_IGNORED_SHAPE}`,
  pagination: true,
  effect: 'read',
  scopesRequired: ['Tasks.Read'],
};

export { execute, meta, schema };
