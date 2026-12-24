import { z } from 'zod';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { WriteCommand, WriteCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { boundaryMarkerRefusal, commentCarriesQuoteBoundary } from './draft-comment-splicer.ts';
import { finishNewDraft, isUnsentDraft } from './draft-second-step.ts';
import type { NewDraft } from './draft-second-step.ts';
import { BODY_FILE_FIELD, bodyFileOption, createBodyFileExecute, createBodyFilePlan } from './draft-body-file.ts';
import type { BodyFileSpec } from './draft-body-file.ts';
import { createDraftPlan, DRAFT_CREATE_UNDO } from './draft-runs.ts';
import type { DraftTarget } from './draft-runs.ts';
import { formatZodError } from '@ask-marcel/office-core/use-cases/commands/format-zod-error.ts';

// The params after --body-file is read: the reply text is in comment.
const textSchema = z.object({
  replyToMessageId: z.string().min(1),
  comment: z.string().min(1),
  subject: z.string().optional(),
  replyAll: z.enum(['true', 'false']).optional(),
  bodyContentType: z.enum(['Text', 'HTML']).optional(),
});

const schema = textSchema.extend({ comment: textSchema.shape.comment.optional(), bodyFile: BODY_FILE_FIELD });

const BODY: BodyFileSpec = { key: 'comment', required: true, exclusive: ['comment'] };

const createUnsentDraft = async (graph: WriteGraph, replyToMessageId: string, action: string, comment: string): Promise<Result<NewDraft, GraphError>> => {
  const created = await graph.post(`/me/messages/${replyToMessageId}/${action}`, { comment });
  if (!created.ok) return created;

  // Defense in depth: both reply actions are documented to return an UNSENT
  // draft. If Graph ever hands back anything else, stop before writing into it.
  if (!isUnsentDraft(created.value)) {
    return err({
      type: 'api_error',
      status: 500,
      code: 'not_an_unsent_draft',
      message: `${action} did not return an unsent draft for message ${replyToMessageId} - refusing to patch. Inspect the message id and retry.`,
    });
  }
  return ok(created.value);
};

type CheckedReply = z.infer<typeof textSchema> & { readonly action: 'createReply' | 'createReplyAll' };

// The checks before any write, which the dry-run makes too.
const checkReply = (params: Record<string, string>): Result<CheckedReply, GraphError> => {
  const parsed = textSchema.safeParse(params);
  if (!parsed.success) return err({ type: 'validation_error', message: formatZodError(parsed.error) });
  // A reply that carries a boundary marker of its own would be kept verbatim by
  // the splice, and the NEXT `update-mail-draft --comment` edit would cut the
  // draft AT the pasted marker, silently dropping everything below it. Refuse
  // before creating anything, so there is no orphan draft to clean up.
  if (parsed.data.bodyContentType === 'HTML' && commentCarriesQuoteBoundary(parsed.data.comment)) {
    return err({ type: 'validation_error', message: boundaryMarkerRefusal('--comment') });
  }
  // Reply-all stays the default: dropping recipients is a deliberate act, so it
  // takes an explicit `false`. Anything else (absent, or `true`) replies to all.
  return ok({ ...parsed.data, action: parsed.data.replyAll === 'false' ? 'createReply' : 'createReplyAll' });
};

const textExecute: WriteCommand['execute'] = async (graph, params) => {
  const checked = checkReply(params);
  if (!checked.ok) return checked;
  const { replyToMessageId, comment, subject, bodyContentType, action } = checked.value;
  const asHtml = bodyContentType === 'HTML';

  // Graph mints the threaded draft (inherited recipients, RE: subject, quoted
  // history) in one call. On the Text path the reply travels via `comment`,
  // never a body PATCH: PATCHing `body` with freshly built HTML replaces the
  // whole draft body and drops the quoted thread (fixed 2026-07-13). The HTML
  // path posts an EMPTY comment (Graph HTML-escapes what `comment` carries) and
  // splices the markup in below, keeping the quote inside the body it patches.
  const created = await createUnsentDraft(graph, replyToMessageId, action, asHtml ? '' : comment);
  if (!created.ok) return created;

  return finishNewDraft(graph, created.value, { htmlComment: asHtml ? comment : undefined, extra: subject ? { subject } : {} });
};

// What the reply is made from: the dry-run shows it, and a run records it.
const target = (params: Record<string, string>): Result<DraftTarget, GraphError> => {
  const checked = checkReply(params);
  if (!checked.ok) return checked;
  const { replyToMessageId, action } = checked.value;
  return ok({ target: `/me/messages/${replyToMessageId}/${action}`, before: { messageId: replyToMessageId } });
};

const execute = createBodyFileExecute(textExecute, BODY);

const plan = createBodyFilePlan(createDraftPlan({ action: 'create-reply-draft', target, execute: textExecute }), BODY);

const meta: WriteCommandMeta = {
  summary:
    'Create an UNSENT reply draft threaded on an existing message. POST /me/messages/{id}/createReplyAll mints the draft (inherited recipients, RE: subject, quoted history) with your reply text placed above the quote, in one call. Reply-all by default - dropping recipients is a deliberate act, so pass --reply-all false to reply to the sender only, which switches the action to createReply. The draft is saved in Drafts and can be reviewed, edited, and sent from any Outlook client; the CLI still cannot send.',
  category: 'mail',
  graphMethod: 'POST',
  graphPathTemplate: '/me/messages/{reply-to-message-id}/createReplyAll, or /createReply when {reply-all} is false (+ optional body-free PATCH for subject)',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/message-createreplyall',
  options: [
    {
      name: 'reply-to-message-id',
      key: 'replyToMessageId',
      required: true,
      description: 'The message being replied to. Source from list-mail-folder-messages or search-mail-messages.',
      argumentHint: { kind: 'idOrName' },
    },
    {
      name: 'comment',
      key: 'comment',
      required: false,
      description:
        "Give it or --body-file. The reply text, placed above the quoted history. Named for Graph's own createReply payload field, and the same word update-mail-draft uses for the same role. Plain text by default; pass --body-content-type HTML to send it as markup.",
    },
    {
      name: 'body-content-type',
      key: 'bodyContentType',
      required: false,
      description:
        "Format of --comment (or of the text of --body-file): Text (default) or HTML. Text is handed to Graph as the reply comment, which HTML-escapes it, so markup shows as literal characters. HTML instead creates the draft with an empty comment and splices your markup in at the TOP of the body — above Graph's reply separator (the `<hr>` line) and the quoted thread, so your reply leads the body content — leaving the quoted thread and its styles byte-identical. A plain-text thread gives an HTML draft, with its quoted text kept. Rejected when your markup itself contains a quote boundary marker (a pasted reply chain).",
      argumentHint: { kind: 'magicValue', values: ['Text', 'HTML'] },
    },
    {
      name: 'subject',
      key: 'subject',
      required: false,
      description: 'Optional subject override. Omit to keep the inherited "RE: ..." subject.',
    },
    {
      name: 'reply-all',
      key: 'replyAll',
      required: false,
      description:
        'Who the draft replies to. Defaults to true (everyone on the thread: sender + To + Cc, via createReplyAll). Pass `false` to reply to the sender only, via createReply. Only an explicit `false` narrows the recipients - anything else keeps reply-all.',
      argumentHint: { kind: 'magicValue', values: ['true', 'false'] },
    },
    bodyFileOption('--comment'),
  ],
  example: '{write-bin} create-reply-draft --reply-to-message-id "AAMkAD..." --comment "Confirmed for Contoso, aligned with the group choice."',
  bodyTemplate:
    "Text: POST { comment: '{comment}' (or the text of {body-file}) } then optional PATCH { subject?: '{subject}' }. HTML ({body-content-type}): POST { comment: '' } then ONE PATCH { body: { contentType: 'HTML', content: <'{comment}' spliced at the top of the body, above Graph's <hr> separator and the quote> }, subject?: '{subject}' }",
  effect: 'draft',
  undo: DRAFT_CREATE_UNDO,
  scopesRequired: ['Mail.ReadWrite'],
  responseShape:
    "A confirmation of the write, NOT the whole message: `{ id, subject, toRecipients, ccRecipients, bccRecipients, importance, bodyPreview, isDraft, webLink, conversationId }` (only the fields Graph returned; `{ ok: true }` when Graph answers 204). The `body` is deliberately omitted — you just wrote it, and echoing a long thread's quoted history back cost ~174 KB of context per call. Read the full body with `get-mail-message --message-id <the returned id>` when you actually need it; `bodyPreview` is Graph's ~255-char summary, enough to confirm WHICH draft answered. The `id` is the draft — refine it with `update-mail-draft`, or open Outlook Drafts to review and send. Dedup caveat: a `conversationId` `$filter` on the Drafts folder is not a reliable 'does a draft already exist on this thread' check. Reply and forward drafts do not always inherit the inbound message's `conversationId` (one thread can split across several), and Graph `$filter` on Drafts is not read-your-writes consistent, so a just-created draft can be missed. To find existing drafts, use the `find-mail-drafts` command, which scans recent drafts and matches client-side on subject and recipients; to revise a draft this session created, reuse the returned `id`.",
};

export { execute, meta, plan, schema };
