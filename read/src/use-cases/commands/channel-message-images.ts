import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { nonEmpty } from './channel-message-html.ts';
import type { ChannelMessage } from './channel-message-html.ts';
import type { MissingPart } from './missing-part.ts';

/**
 * Pasted images in a channel message are `<img src="https://graph.microsoft.com/v1.0/teams/.../hostedContents/{id}/$value">`,
 * readable only with the bearer. The renderer embeds them on request, the
 * way `convert-mail-to-markdown` embeds `cid:` images: image/* only, 2 MB or
 * less, anything else left to a placeholder.
 */

const HOSTED_IMAGE_SIZE_LIMIT_BYTES = 2_000_000;
const GRAPH_ORIGIN = /^https:\/\/graph\.microsoft\.com\/(?:v1\.0|beta)/;
const IMG_TAG = /<img\b([^>]*)>/gi;
const SRC_ATTR = /\bsrc\s*=\s*(?:"([^"]*)"|'([^']*)')/i;

/** Every distinct hosted-image URL across the posts and their inlined replies, in order of appearance. */
// The `src` of each `<img>` tag of one body, in order.
const imageSources = (html: string): ReadonlyArray<string> =>
  Array.from(html.matchAll(IMG_TAG), (tag) => {
    const match = tag[1] === undefined ? null : SRC_ATTR.exec(tag[1]);
    return match === null ? undefined : (match[1] ?? match[2]);
  }).filter((src): src is string => src !== undefined);

const hostedImageSources = (messages: ReadonlyArray<ChannelMessage>): ReadonlyArray<string> => {
  const found: string[] = [];
  const visit = (m: ChannelMessage): void => {
    for (const src of imageSources(m.body?.content ?? '')) {
      if (src.includes('/hostedContents/') && !found.includes(src)) found.push(src);
    }
    if (m.replies !== undefined) for (const r of m.replies) visit(r);
  };
  for (const m of messages) visit(m);
  return found;
};

// The address without its query and its fragment, which can hold a temporary key.
const nameOf = (src: string): string => {
  const end = src.search(/[?#]/);
  return end === -1 ? src : src.slice(0, end);
};

// One hosted image as a data URI, or why it is not one. An address outside Graph is never asked.
const fetchHostedImage = async (graph: ReadGraph, src: string): Promise<string | MissingPart> => {
  if (!GRAPH_ORIGIN.test(src)) return { part: 'picture', reason: 'not-found', name: nameOf(src) };
  const fetched = await graph.getBinary(src.replace(GRAPH_ORIGIN, ''));
  if (!fetched.ok) return { part: 'picture', reason: 'refused', name: nameOf(src), error: fetched.error };
  const body = fetched.value as { readonly contentType?: string; readonly size?: number; readonly base64?: string };
  // An answer without bytes or without a kind says nothing about the picture, so it is no final reason.
  if (!nonEmpty(body.base64) || !nonEmpty(body.contentType)) return { part: 'picture', reason: 'refused', name: nameOf(src) };
  if (!body.contentType.toLowerCase().startsWith('image/')) return { part: 'picture', reason: 'not-a-picture', name: nameOf(src) };
  if ((body.size ?? 0) > HOSTED_IMAGE_SIZE_LIMIT_BYTES) return { part: 'picture', reason: 'too-large', name: nameOf(src) };
  return `data:${body.contentType};base64,${body.base64}`;
};

/**
 * Fetches each hosted image through Graph; only `image/*` bodies at or under 2 MB become data URIs.
 * Each image that does not is added to `missing`, with the reason.
 */
const fetchHostedImages = async (graph: ReadGraph, sources: ReadonlyArray<string>, missing: MissingPart[] = []): Promise<ReadonlyMap<string, string>> => {
  const images = new Map<string, string>();
  for (const src of sources) {
    const image = await fetchHostedImage(graph, src);
    if (typeof image === 'string') images.set(src, image);
    else missing.push(image);
  }
  return images;
};

export { fetchHostedImages, hostedImageSources };
