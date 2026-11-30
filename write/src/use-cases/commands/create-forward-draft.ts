import { z } from 'zod';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { WriteCommand, WriteCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { boundaryMarkerRefusal, commentCarriesQuoteBoundary, insertCommentAboveQuote } from './draft-comment-splicer.ts';
import { slimDraftResult } from './draft-response.ts';
import { BODY_FILE_FIELD, bodyFileOption, createBodyFileExecute, createBodyFilePlan } from './draft-body-file.ts';
import type { BodyFileSpec } from './draft-body-file.ts';
import { createDraftPlan, DRAFT_CREATE_UNDO } from './draft-runs.ts';
import type { DraftTarget } from './draft-runs.ts';
import { formatZodError } from '@ask-marcel/office-core/use-cases/commands/format-zod-error.ts';
import { ADDRESS_RULE, parseRecipients, refuseRecipients } from './parse-recipients.ts';

// The params after --body-file is read: the comment text is in comment.
const textSchema = z.object({
  forwardMessageId: z.string().min(1),
  toRecipients: z.string().min(1),
  ccRecipients: z.string().optional(),
  comment: z.string().min(1),
  subject: z.string().optional(),
  bodyContentType: z.enum(['Text', 'HTML']).optional(),
});

const schema = textSchema.extend({ comment: textSchema.shape.comment.optional(), bodyFile: BODY_FILE_FIELD });

const BODY: BodyFileSpec = { key: 'comment', required: true, exclusive: ['comment'] };

const isUnsentDraft = (value: unknown): value is { id: string } =>
  typeof value === 'object' && value !== null && 'id' in value && typeof value.id === 'string' && 'isDraft' in value && value.isDraft === true;

const draftBodySchema = z.object({ body: z.object({ contentType: z.string(), content: z.string() }) });

type DraftBody = z.infer<typeof draftBodySchema>['body'];

// Mirrors create-reply-draft's reader: the body normally rides back on the
// create response, so the common case costs no extra call. Duplicated rather
// than shared while there are only two of them (Rule of Three).
const readDraftBody = async (graph: WriteGraph, created: unknown, draftId: string): Promise<Result<DraftBody, GraphError>> => {
  const inline = draftBodySchema.safeParse(created);
  if (inline.success) return ok(inline.data.body);
  const fetched = await graph.get(`/me/messages/${draftId}?$select=body`);
  if (!fetched.ok) return fetched;
  const parsed = draftBodySchema.safeParse(fetched.value);
  if (!parsed.success) {
    return err({
      type: 'api_error',
      status: 500,
      code: 'draft_body_unreadable',
      message: `Draft ${draftId} was created but its body could not be read back, so the comment was never written into it. The draft exists - review it in Outlook Drafts, or revise it with \`update-mail-draft --message-id ${draftId}\` in comment mode (see \`{bin} docs update-mail-draft\`).`,
    });
  }
  return ok(parsed.data.body);
};

// The fields besides the body that the caller set: cc and the subject override.
const extraFields = (ccRecipients: string | undefined, subject: string | undefined): Record<string, unknown> => {
  const patch: Record<string, unknown> = {};
  if (ccRecipients) patch.ccRecipients = parseRecipients(ccRecipients);
  if (subject) patch.subject = subject;
  return patch;
};

// The HTML path: the comment is spliced into the draft's own body, above the quote.
const spliceHtmlComment = async (graph: WriteGraph, created: { id: string }, comment: string, extra: Record<string, unknown>): Promise<Result<unknown, GraphError>> => {
  const draftId = created.id;
  const draftBody = await readDraftBody(graph, created, draftId);
  if (!draftBody.ok) return draftBody;

  // A text-bodied original cannot take HTML: splicing markup in would show it as
  // literal characters, and converting the body to HTML would rewrite the quote.
  if (draftBody.value.contentType.toLowerCase() !== 'html') {
    return err({
      type: 'validation_error',
      message: `The forwarded draft's body is ${draftBody.value.contentType}, not HTML, so HTML cannot be placed above the quoted original without rewriting it. Draft ${draftId} was already created - revise it with \`update-mail-draft --message-id ${draftId}\` in comment mode, or delete it in Outlook Drafts and retry without --body-content-type HTML.`,
    });
  }

  // The quote rides along inside `content`, so this PATCH is the sanctioned kind:
  // never PATCH body WITHOUT the quote in it. Cc and subject merge into the same
  // call rather than costing a second round trip.
  const spliced = insertCommentAboveQuote(draftBody.value.content, comment);
  return slimDraftResult(await graph.patch(`/me/messages/${draftId}`, { body: { contentType: 'HTML', content: spliced.html }, ...extra }));
};

// The checks before any write, which the dry-run makes too.
const checkForward = (params: Record<string, string>): Result<z.infer<typeof textSchema>, GraphError> => {
  const parsed = textSchema.safeParse(params);
  if (!parsed.success)
    return err({
      type: 'validation_error',
      message: formatZodError(parsed.error),
    });
  // A comment carrying a boundary marker of its own would be kept verbatim by the
  // splice, and the NEXT `update-mail-draft --comment` edit would cut the draft AT
  // the pasted marker, dropping the forwarded original below it. Refuse before
  // creating anything, so there is no orphan draft to clean up.
  if (parsed.data.bodyContentType === 'HTML' && commentCarriesQuoteBoundary(parsed.data.comment)) {
    return err({ type: 'validation_error', message: boundaryMarkerRefusal('--comment') });
  }
  // Graph does not check a recipient address, so a text with no "@" would become a recipient of the draft.
  const refusal = refuseRecipients(parsed.data);
  return refusal === undefined ? ok(parsed.data) : err(refusal);
};

const textExecute: WriteCommand['execute'] = async (graph, params) => {
  const checked = checkForward(params);
  if (!checked.ok) return checked;
  const { forwardMessageId, toRecipients, ccRecipients, comment, subject, bodyContentType } = checked.value;

  const asHtml = bodyContentType === 'HTML';

  // Graph's createForward mints the draft in one call. On the Text path the
  // comment travels via `comment`, never a body PATCH: PATCHing `body` with
  // freshly built HTML replaces the whole draft body and drops the entire
  // forwarded original (it did - fixed 2026-07-13 after a live smoke). The HTML
  // path posts an EMPTY comment (Graph HTML-escapes what `comment` carries) and
  // splices the markup in below, keeping the quote inside the body it patches.
  const created = await graph.post(`/me/messages/${forwardMessageId}/createForward`, {
    comment: asHtml ? '' : comment,
    toRecipients: parseRecipients(toRecipients),
  });
  if (!created.ok) return created;

  // Defense in depth: createForward is documented to return an UNSENT draft.
  // If Graph ever hands back anything else, stop before writing into it.
  if (!isUnsentDraft(created.value)) {
    return err({
      type: 'api_error',
      status: 500,
      code: 'not_an_unsent_draft',
      message: `createForward did not return an unsent draft for message ${forwardMessageId} - refusing to patch. Inspect the message id and retry.`,
    });
  }

  const extra = extraFields(ccRecipients, subject);
  if (asHtml) return spliceHtmlComment(graph, created.value, comment, extra);

  // Text path, unchanged: optional cc / subject override PATCHes ONLY those -
  // never `body`, which carries the comment + quoted original. Nothing to set ->
  // the draft is already complete, return it as-is.
  if (Object.keys(extra).length === 0) return slimDraftResult(created);
  return slimDraftResult(await graph.patch(`/me/messages/${created.value.id}`, extra));
};

// What the forward is made from: the dry-run shows it, and a run records it.
const target = (params: Record<string, string>): Result<DraftTarget, GraphError> => {
  const checked = checkForward(params);
  if (!checked.ok) return checked;
  const { forwardMessageId } = checked.value;
  return ok({ target: `/me/messages/${forwardMessageId}/createForward`, before: { messageId: forwardMessageId } });
};

const execute = createBodyFileExecute(textExecute, BODY);

const plan = createBodyFilePlan(createDraftPlan({ action: 'create-forward-draft', target, execute: textExecute }), BODY);

const meta: WriteCommandMeta = {
  summary:
    'Create an UNSENT forward draft of an existing message. POST /me/messages/{id}/createForward mints the draft (FW: subject, quoted original) with your comment placed above the quote and the recipients set, in one call. Redirects a thread to the right owner without leaving the CLI. The draft is saved in Drafts and can be reviewed, edited, and sent from any Outlook client; the CLI still cannot send.',
  category: 'mail',
  graphMethod: 'POST',
  graphPathTemplate: '/me/messages/{forward-message-id}/createForward (+ optional body-free PATCH for cc / subject)',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/message-createforward',
  options: [
    {
      name: 'forward-message-id',
      key: 'forwardMessageId',
      required: true,
      description: 'The message being forwarded. Source from list-mail-folder-messages or search-mail-messages.',
      argumentHint: { kind: 'idOrName' },
    },
    {
      name: 'to-recipients',
      key: 'toRecipients',
      required: true,
      description: `Comma-separated list of recipient email addresses to forward to (e.g. "alice@example.com,bob@example.com"). Required: a forward without a recipient is not actionable. ${ADDRESS_RULE}`,
    },
    {
      name: 'cc-recipients',
      key: 'ccRecipients',
      required: false,
      description: `Comma-separated list of CC recipient email addresses. ${ADDRESS_RULE}`,
    },
    {
      name: 'comment',
      key: 'comment',
      required: false,
      description:
        "Give it or --body-file. The comment text, placed above the quoted forwarded message. Named for Graph's own createForward payload field, and the same word update-mail-draft uses for the same role. Plain text by default; pass --body-content-type HTML to send it as markup.",
    },
    {
      name: 'subject',
      key: 'subject',
      required: false,
      description: 'Optional subject override. Omit to keep the inherited "FW: ..." subject.',
    },
    {
      name: 'body-content-type',
      key: 'bodyContentType',
      required: false,
      description:
        "Format of --comment (or of the text of --body-file): Text (default) or HTML. Text is handed to Graph as the forward comment, which HTML-escapes it, so markup shows as literal characters. HTML instead creates the draft with an empty comment and splices your markup in at the TOP of the body — above Graph's separator (the `<hr>` line) and the forwarded original, so your comment leads the body content — leaving the original and its styles byte-identical. Rejected when your markup itself contains a quote boundary marker (a pasted reply chain), and when the original is a plain-text message.",
      argumentHint: { kind: 'magicValue', values: ['Text', 'HTML'] },
    },
    bodyFileOption('--comment'),
  ],
  example: '{write-bin} create-forward-draft --forward-message-id "AAMkAD..." --to-recipients "bob@example.com" --comment "Bob owns this now, forwarding for your action."',
  bodyTemplate:
    "Text: POST { comment: '{comment}' (or the text of {body-file}), toRecipients: '{to-recipients}' } then optional PATCH { ccRecipients?: '{cc-recipients}', subject?: '{subject}' }. HTML ({body-content-type}): POST { comment: '', toRecipients: '{to-recipients}' } then ONE PATCH { body: { contentType: 'HTML', content: <'{comment}' spliced at the top of the body, above Graph's <hr> separator and the quote> }, ccRecipients?: '{cc-recipients}', subject?: '{subject}' }",
  effect: 'draft',
  undo: DRAFT_CREATE_UNDO,
  scopesRequired: ['Mail.ReadWrite'],
  responseShape:
    "A confirmation of the write, NOT the whole message: `{ id, subject, toRecipients, ccRecipients, bccRecipients, importance, bodyPreview, isDraft, webLink, conversationId }` (only the fields Graph returned; `{ ok: true }` when Graph answers 204). The `body` is deliberately omitted — you just wrote it, and echoing a long thread's quoted history back cost ~174 KB of context per call. Read the full body with `get-mail-message --id <the returned id>` when you actually need it; `bodyPreview` is Graph's ~255-char summary, enough to confirm WHICH draft answered. The `id` is the draft — refine it with `update-mail-draft`, or open Outlook Drafts to review and send. Dedup caveat: a `conversationId` `$filter` on the Drafts folder is not a reliable 'does a draft already exist on this thread' check. Reply and forward drafts do not always inherit the inbound message's `conversationId` (one thread can split across several), and Graph `$filter` on Drafts is not read-your-writes consistent, so a just-created draft can be missed. To find existing drafts, use the `find-mail-drafts` command, which scans recent drafts and matches client-side on subject and recipients; to revise a draft this session created, reuse the returned `id`.",
};

export { execute, meta, plan, schema };
