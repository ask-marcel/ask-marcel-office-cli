import type { ReadCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';

/*
 * The command over the transcript of a recording (meeting-transcript.ts):
 * its options and its docs.
 */

const meta: ReadCommandMeta = {
  summary:
    'Download the transcript of a Teams meeting, with the name of each speaker, from the recording of the meeting. Give the link of the recording (`--url`), or its `--drive-id` and `--item-id`. The answer is markdown, one paragraph each time the speaker changes: `**<speaker>** (00:03:12): <text>`. `--format vtt` and `--format json` give the content as SharePoint sends it (the vtt form can have no speaker names). A meeting that was not recorded has no file, so this command cannot read its transcript. When the recording has more than one transcript (translations), the command takes the earliest one, and the `note` lists the languages; `--language` takes another. It needs the `sharepoint` token, which the auth package gets with no browser. Best-effort: the SharePoint route is the one the Microsoft web player uses, and Microsoft does not document it.',
  category: 'drive',
  graphMethod: 'GET',
  graphPathTemplate:
    '/shares/(u!<base64url> of {url})/driveItem or /drives/{drive-id}/items/{item-id}, then on the SharePoint host of the file /_api/v2.1/drives/<drive>/items/<item>/media/transcripts and .../<transcript in {language}>/streamContent',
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
  ],
  example: "{read-bin} download-meeting-transcript --url 'https://contoso-my.sharepoint.com/personal/alex_contoso_com/Documents/Recordings/Weekly%20sync.mp4'",
  responseShape:
    '`{ contentType, size, text, note? }`: `text/markdown`, `text/vtt` or `application/json`. `size` is in bytes. `note` lists the languages when there is more than one transcript, and says when a time could not be read. `--output-path` saves the text. Error codes: `no_transcript`, `transcript_not_found`, `transcript_access_denied`, `transcript_language_not_found`, `transcript_unreadable`, `transcript_holds_a_secret`, `not_a_recording`, `not_a_recording_link`, `recording_link_without_file`, `recording_in_partner_tenant`.',
  effect: 'read',
  scopesRequired: ['Files.Read.All'],
  producesBytes: true,
  stability: 'experimental',
};

export { execute, schema } from './meeting-transcript.ts';
export { meta };
