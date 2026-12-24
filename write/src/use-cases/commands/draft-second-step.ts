import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { withoutRetryAdvice } from '@ask-marcel/office-core/domain/retry-advice.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { insertCommentAboveQuote, plainTextBodyAsHtml } from './draft-comment-splicer.ts';
import { slimDraftResult } from './draft-response.ts';
import { takeBackDraft } from './draft-runs.ts';
import type { TakenBack } from './draft-runs.ts';

/*
 * The second step of create-reply-draft and create-forward-draft. Graph makes
 * the draft with one request; an HTML comment, a subject or a cc list then goes
 * into it with a second one. A failure of the second step must not leave an
 * unfinished draft behind with no word of it: an agent that tries again would
 * make a second draft. So the command takes its own new draft back when it is
 * sure that nothing changed it. When not, the error names the draft, says what is
 * known of it, and gives the next step.
 */

/** A draft that Graph has just made. */
export type NewDraft = { readonly id: string };

export const isUnsentDraft = (value: unknown): value is NewDraft =>
  typeof value === 'object' && value !== null && 'id' in value && typeof value.id === 'string' && 'isDraft' in value && value.isDraft === true;

const draftBodySchema = z.object({ body: z.object({ contentType: z.string(), content: z.string() }) });

type DraftBody = z.infer<typeof draftBodySchema>['body'];

// Graph returns the freshly minted draft's body on the create response, so the
// common case costs no extra call. It is not contractually guaranteed, so fall
// back to reading it back rather than guessing at the scaffolding.
const readDraftBody = async (graph: WriteGraph, created: NewDraft): Promise<Result<DraftBody, GraphError>> => {
  const inline = draftBodySchema.safeParse(created);
  if (inline.success) return ok(inline.data.body);
  const fetched = await graph.get(`/me/messages/${created.id}?$select=body`);
  if (!fetched.ok) return fetched;
  const parsed = draftBodySchema.safeParse(fetched.value);
  if (parsed.success) return ok(parsed.data.body);
  return err({ type: 'api_error', status: 500, code: 'draft_body_unreadable', message: 'The body of the new draft could not be read, so your text was not written into it.' });
};

// The comment goes into the draft's own body, above the quote. The quote rides
// along inside `content`, so this PATCH is the sanctioned kind: never PATCH body
// WITHOUT the quote in it. The other fields merge into the same call.
const writeHtmlComment = async (graph: WriteGraph, created: NewDraft, comment: string, extra: Record<string, unknown>): Promise<Result<unknown, GraphError>> => {
  const body = await readDraftBody(graph, created);
  if (!body.ok) return body;
  const { contentType, content } = body.value;
  const html = contentType.toLowerCase() === 'html' ? content : plainTextBodyAsHtml(content);
  return graph.patch(`/me/messages/${created.id}`, { body: { contentType: 'HTML', content: insertCommentAboveQuote(html, comment).html }, ...extra });
};

const deleteIt = (id: string): string => `\`delete-mail-draft --message-id ${id}\`, or delete it in Outlook.`;

// The end of the error: what became of the draft, and what to do before a new
// try. Only a draft that is surely unfinished is one to delete without a question.
const ENDS: Readonly<Record<TakenBack, (id: string) => string>> = {
  deleted: () => 'The unfinished draft of this call was moved to Deleted Items, so a new try makes no second draft.',
  changed: (id) =>
    `The draft ${id} of this call changed after it was made: it can be complete, or a person edited or sent it. Read it with \`get-mail-message --message-id ${id}\`, and ask before you delete it. A new try would make a second draft.`,
  missing: (id) =>
    `The draft ${id} of this call is not there any more: it can be moved or deleted. This call deleted nothing. Look with \`find-mail-drafts\` before a new try, which can make a second draft.`,
  unchecked: (id) =>
    `The draft ${id} of this call could not be checked, so it can still be in Drafts, unfinished or complete. A new try would make a second draft. Read it with \`get-mail-message --message-id ${id}\`, and ask before you delete it. Delete it only when it is unfinished: ${deleteIt(id)}`,
  'not-deleted': (id) => `The draft ${id} of this call is unfinished, and it could not be deleted. A new try would make a second draft, so delete this one first: ${deleteIt(id)}`,
};

const sentence = (text: string): string => (text.endsWith('.') ? text : `${text}.`);

/**
 * Finishes a draft that Graph has just made: `htmlComment` goes above its quote,
 * and `extra` (subject, cc) into its fields. With neither, the draft is complete.
 */
export const finishNewDraft = async (
  graph: WriteGraph,
  created: NewDraft,
  { htmlComment, extra }: { readonly htmlComment: string | undefined; readonly extra: Record<string, unknown> }
): Promise<Result<unknown, GraphError>> => {
  if (htmlComment === undefined && Object.keys(extra).length === 0) return slimDraftResult(ok(created));
  // Without an HTML comment the PATCH has no `body`, which holds the text and the quote.
  const finished = htmlComment === undefined ? await graph.patch(`/me/messages/${created.id}`, extra) : await writeHtmlComment(graph, created, htmlComment, extra);
  if (finished.ok) return slimDraftResult(finished);
  const end = ENDS[await takeBackDraft(graph, created)](created.id);
  return err({ ...finished.error, message: `${sentence(withoutRetryAdvice(finished.error.message))} ${end}` });
};
