import { z } from 'zod';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import type { ReadCommand, ReadCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { formatZodError } from '@ask-marcel/office-core/use-cases/commands/format-zod-error.ts';
import { appendOData, odataQueryOptions, odataQuerySchema } from '@ask-marcel/office-core/use-cases/commands/odata-query.ts';
import { keepTop, TOP_IGNORED_SHAPE, TOP_IGNORED_SUMMARY } from './client-side-top.ts';

// Hardcoded `$filter=percentComplete ne 100` in the path means a user-supplied
// `--filter` would cause Graph to receive two `$filter` query params. Audit
// accept --filter at the schema layer so we can return a
// helpful "use list-planner-tasks instead" error rather than Commander's
// generic "unknown option".
const schema = z.object({}).extend(odataQuerySchema.shape);

const execute: ReadCommand['execute'] = async (graph, params) => {
  const parsed = schema.safeParse(params);
  if (!parsed.success) return err({ type: 'validation_error', message: formatZodError(parsed.error) });
  if (parsed.data.filter !== undefined) {
    return err({
      type: 'validation_error',
      message:
        '--filter is not supported on list-incomplete-planner-tasks: the path already pins `$filter=percentComplete ne 100` and Graph rejects two $filter query params. To combine with your own filter, call `list-planner-tasks --filter "percentComplete ne 100 and <your-predicate>"` instead (single $filter, AND your predicate yourself).',
    });
  }
  const path = appendOData('/me/planner/tasks?$filter=percentComplete ne 100', parsed.data);
  return keepTop(await graph.get(path), parsed.data.top);
};

const meta: ReadCommandMeta = {
  summary: `List every incomplete Microsoft Planner task assigned to or owned by the signed-in user, across every plan. Accepts the OData passthrough flags top/skip/select/orderby/expand. The filter passthrough is intentionally omitted — the path already pins a \`$filter\` for the completion-percent predicate, and Graph rejects two \`$filter\` query params. If you supply \`--filter\` anyway, the CLI returns a clear pointer to \`list-planner-tasks\`. ${TOP_IGNORED_SUMMARY}`,
  category: 'tasks',
  graphMethod: 'GET',
  graphPathTemplate: '/me/planner/tasks?$filter=percentComplete ne 100',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/planneruser-list-tasks',
  options: [...odataQueryOptions],
  example: '{read-bin} list-incomplete-planner-tasks --top 25',
  responseShape: `collection of Microsoft Graph \`plannerTask\` resources under \`value[]\` where \`percentComplete < 100\`. ${TOP_IGNORED_SHAPE}`,
  pagination: true,
  effect: 'read',
  scopesRequired: ['Tasks.Read'],
};

export { execute, meta, schema };
