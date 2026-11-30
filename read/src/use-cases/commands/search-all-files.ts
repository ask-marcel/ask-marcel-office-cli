import { z } from 'zod';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { ReadCommand, ReadCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { searchDriveItems } from './drive-item-search.ts';
import { formatZodError } from '@ask-marcel/office-core/use-cases/commands/format-zod-error.ts';

/**
 * Search EVERY file the signed-in user can access — their personal OneDrive, files
 * shared with them, and every SharePoint and Teams (channel) document library they
 * can open — via the Microsoft Search index.
 * `search-my-documents` (`GET /me/drive/search`) sees only the personal OneDrive;
 * `search-onedrive-files` needs a specific `--drive-id`; `microsoft-search-query`
 * reaches everything but bundles mail/calendar/people/sites into the same result.
 * This command is the files-only, all-drives slice: it issues `POST /search/query`
 * with `entityTypes: ['driveItem']` and deep-pages `from`/`size` (200 per page —
 * Microsoft's recommended driveItem page size) following the index's own
 * `moreResultsAvailable` flag until it has `--top` files (default 100, QA
 * 2026-11-26 R-2: with no limit a common word gave 4,880 files and 6 MB), the
 * index is exhausted, or the ceiling of 25×200 = 5000 is reached. `truncated:
 * true` with a `note` says that the index has more. Hits are deduped by `hitId` (driveItem ids are only
 * unique within a drive, so `hitId` is the cross-drive key; falls back to
 * `resource.id`). The index is security-trimmed, so it returns files across sites
 * the user can open even without membership.
 */

const MAX_PAGES = 25; // runaway guard: 25 × 200 = 5000 files, the maximum of --top.
const TOP_MAX = 5000;
const TOP_DEFAULT = 100;
const TOP_RULE = `must be a whole number from 1 to ${TOP_MAX}`;

const MORE_NOTE = `The index has more files than this answer. Give a larger \`--top\` (the maximum is ${TOP_MAX}) or a narrower \`--query\`.`;

const topField = z.string().refine((value) => /^[1-9]\d*$/.test(value) && Number.parseInt(value, 10) <= TOP_MAX, TOP_RULE);

const schema = z.object({ query: z.string().min(1), top: topField.optional() });

const execute: ReadCommand['execute'] = async (graph, params) => {
  const parsed = schema.safeParse(params);
  if (!parsed.success) return err({ type: 'validation_error', message: formatZodError(parsed.error) });
  const top = parsed.data.top === undefined ? TOP_DEFAULT : Number.parseInt(parsed.data.top, 10);
  const sweep = await searchDriveItems(graph, parsed.data.query, MAX_PAGES, top);
  if (!sweep.ok) return sweep;
  const { value, truncated } = sweep.value;
  return ok({ value, count: value.length, ...(truncated ? { truncated: true, note: MORE_NOTE } : {}) });
};

const meta: ReadCommandMeta = {
  summary:
    'Search EVERY file the signed-in user can access — their personal OneDrive, files shared with them, and every SharePoint and Teams (channel) document library they can open — for a free-text query. Unlike `search-my-documents` (personal OneDrive only) or `search-onedrive-files` (one drive by id), this reaches across all accessible drives via the security-trimmed Microsoft Search index; unlike `microsoft-search-query` it returns FILES ONLY (`entityTypes: ["driveItem"]`), not mail/calendar/people/sites. It answers the first files that the index gives, up to `--top` (1 to 5000, default 100): it pages `POST /search/query` with `from`/`size` (200 per page) and stops when it has `--top` files or when the index has no more. When the index has more files than the answer, the answer has `truncated: true` and a `note` that tells you to give a larger `--top` or a narrower `--query`. Hits are deduped by `hitId`. Each returned `driveItem` carries `id` + `parentReference.driveId`, the pair `download-drive-item-content` / `download-drive-item-as-markdown` need to open it.',
  category: 'drive',
  graphMethod: 'POST',
  graphPathTemplate: '/search/query',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/search-query',
  scopesRequired: ['Files.Read', 'Sites.Read.All'],
  options: [
    {
      name: 'query',
      key: 'query',
      required: true,
      description:
        'KQL / free-text search query. Matches filename, content, and metadata across every drive the user can access. Add `filetype:` to narrow (e.g. `q1 budget filetype:xlsx`), or field operators like `filename:`. Free text works everywhere.',
    },
    {
      name: 'top',
      key: 'top',
      required: false,
      description:
        'The maximum number of files in the answer: a whole number from 1 to 5000 (default 100). The command stops paging when it has this many files. When the index has more, the answer has `truncated: true` and a `note`.',
    },
  ],
  example: "{read-bin} search-all-files --query 'q1 budget filetype:xlsx' --top 50",
  bodyTemplate:
    "{ requests: [{ entityTypes: ['driveItem'], query: { queryString: '{query}' }, from: <page*200>, size: 200 }] } — re-issued per page, advancing `from` by 200 until the answer has `--top` files, `moreResultsAvailable` is false or the 25-page ceiling is hit",
  responseShape:
    '`{ value: [<Microsoft Graph driveItem resource: { id, name, webUrl, parentReference: { driveId }, size, … }>], count, truncated?: true, note?: string }`. `value[]` is deduped by `hitId` across pages and holds `--top` files at most (default 100); `count` is the number of distinct files returned. `truncated: true` means that the index has more files than the answer (the answer has `--top` files, or a later page failed): the `note` tells you to give a larger `--top` (5000 at most) or a narrower `--query`. With no `truncated`, the answer holds each file that matches.',
  effect: 'read',
};

export { execute, meta, schema };
