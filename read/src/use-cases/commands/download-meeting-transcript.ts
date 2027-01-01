import type { ReadCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';

/*
 * The command over the transcript of a recording (meeting-transcript.ts):
 * its options and its docs.
 */

const meta: ReadCommandMeta = {
  summary:
    'Download the transcript of a Teams meeting, with the name of each speaker, from the recording of the meeting. Give the link of the recording (`--url`), or its `--drive-id` and `--item-id`. The answer is markdown, `**<speaker>** (00:03:12): <text>`, with a new paragraph each time the speaker changes, and about each minute when one speaker talks on. The names are those of Teams: people who share one microphone in a room can all have one name. `--format vtt` and `--format json` give the content as SharePoint sends it (the vtt form can have no speaker names). A meeting that was not recorded has no file, so this command cannot read its transcript. When the recording has more than one transcript (translations), the command takes the earliest one, and the `note` lists the languages; `--language` takes another. Before the first use, the person must confirm one time that the company allows apps to read meeting transcripts (`--company-allows-apps yes`): an AI agent asks the person first, and never confirms it by itself. Each time, the command first checks that you can edit the recording and that its normal download works. When one of them is a no or is not clear, it stops and gives nothing: ask the organizer. It needs the `sharepoint` token, which the auth package gets with no browser. Best-effort: the SharePoint route is the one the Microsoft web player uses, and Microsoft does not document it.',
  category: 'drive',
  graphMethod: 'GET',
  graphPathTemplate:
    '/shares/(u!<base64url> of {url})/driveItem or /drives/{drive-id}/items/{item-id}, its /content (one byte), then on the SharePoint host of the file /<site>/_api/web/lists(<list>)/items(<item>)/effectiveBasePermissions, /_api/v2.1/drives/<drive>/items/<item>/media/transcripts and .../<transcript in {language}>/streamContent; with --company-allows-apps {company-allows-apps}, /me only',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/shares-get',
  options: [
    {
      name: 'url',
      key: 'url',
      required: false,
      description:
        'The link of the recording: the `.mp4` link in the chat of the meeting (`list-teams-chat-messages` gives it), a "Copy link" sharing link, the address of the Stream page, or a Teams recap link that names the file. Do not give it with `--drive-id` or `--item-id`.',
    },
    {
      name: 'drive-id',
      key: 'driveId',
      required: false,
      description: 'The drive of the recording file. Give it with `--item-id`, in the place of `--url`. `resolve-drive-share-link` returns both.',
    },
    { name: 'item-id', key: 'itemId', required: false, description: 'The driveItem id of the recording file. Give it with `--drive-id`.' },
    {
      name: 'format',
      key: 'format',
      required: false,
      description: '`markdown` (default), `vtt` or `json`. The last two are the content as SharePoint sends it.',
      argumentHint: { kind: 'magicValue', values: ['markdown', 'vtt', 'json'] },
    },
    {
      name: 'language',
      key: 'language',
      required: false,
      description:
        'The language of the transcript to take, as a tag: `fr-FR`, or `fr` when one transcript only is in French. An error lists the languages when none fits, or more than one.',
    },
    {
      name: 'company-allows-apps',
      key: 'companyAllowsApps',
      required: false,
      description:
        'Give it alone, also without an output path. `yes` saves, for the account that is signed in, that your company allows apps to read meeting transcripts; `no` takes it back. Only the person can know this: the IT of the company sees it in the Teams admin center (Meetings > Meeting settings > Transcript API access), and by default it is off. An AI agent asks the person first, and passes `yes` only after the person said so in the chat. It writes one small file on this computer, `~/.ask-marcel/transcript-access.json`, and nothing in Microsoft 365.',
      argumentHint: { kind: 'magicValue', values: ['yes', 'no'] },
    },
  ],
  example: "{read-bin} download-meeting-transcript --url 'https://contoso-my.sharepoint.com/personal/alex_contoso_com/Documents/Recordings/Weekly%20sync.mp4'",
  responseShape:
    '`{ contentType, size, text, note? }`: `text/markdown`, `text/vtt` or `application/json`. `size` is in bytes. `note` lists the languages when there is more than one transcript, and says when a time could not be read. `--output-path` saves the text. With `--company-allows-apps`: `{ companyAllowsApps, file? }`. Error codes: `transcript_access_not_confirmed` (ask the person), `transcript_download_not_allowed` (ask the organizer; do not try another way), `no_transcript`, `transcript_not_found`, `transcript_access_denied`, `sharepoint_redirect_refused`, `transcript_language_not_found`, `transcript_unreadable`, `transcript_holds_a_secret`, `not_a_recording`, `not_a_recording_link`, `recording_link_without_file`, `recording_in_partner_tenant`.',
  effect: 'read',
  scopesRequired: ['Files.Read.All', 'User.Read'],
  producesBytes: true,
  stability: 'experimental',
};

export { createExecuteWithConsent, schema } from './meeting-transcript.ts';
export { meta };
