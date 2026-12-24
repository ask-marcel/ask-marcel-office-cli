import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { ChannelMessage } from './channel-message-html.ts';
import { relativeGraphPath } from './channel-message-page.ts';
import type { MissingPart } from './missing-part.ts';

/**
 * The replies of a channel post, page after page. Graph gives fifty a page, and a transcript gets the first of them
 * with the post, with a link when there are more. Ten pages are read for one post, then the walk stops.
 */

const MAX_REPLY_PAGES = 10;

type RepliesWalk = { readonly replies: ReadonlyArray<ChannelMessage>; readonly missing: ReadonlyArray<MissingPart> };

/** Reads the replies from `first` on. What came stays when a page is refused, and the walk says why it stopped. */
const walkReplies = async (graph: ReadGraph, first: string): Promise<RepliesWalk> => {
  const replies: ChannelMessage[] = [];
  let path: string | undefined = first;
  let pages = 0;
  while (path !== undefined) {
    if (pages === MAX_REPLY_PAGES) return { replies, missing: [{ part: 'replies', reason: 'limit', read: replies.length }] };
    const page = await graph.get(path);
    if (!page.ok) return { replies, missing: [{ part: 'replies', reason: 'refused', read: replies.length, error: page.error }] };
    pages += 1;
    const body = page.value as { readonly value?: ReadonlyArray<ChannelMessage>; readonly '@odata.nextLink'?: string };
    replies.push(...(body.value ?? []));
    path = relativeGraphPath(body['@odata.nextLink']);
  }
  return { replies, missing: [] };
};

// The replies that came with the post, then the others. A page can repeat a reply that is there already.
const withoutRepeats = (replies: ReadonlyArray<ChannelMessage>): ReadonlyArray<ChannelMessage> => {
  const ids = new Set<string>();
  return replies.filter(({ id }) => {
    if (id === undefined) return true;
    if (ids.has(id)) return false;
    ids.add(id);
    return true;
  });
};

/** The posts of a page with every reply: a post that came with a link to more of them gets those too. */
const withAllReplies = async (graph: ReadGraph, posts: ReadonlyArray<ChannelMessage>, missing: MissingPart[]): Promise<ReadonlyArray<ChannelMessage>> => {
  const whole: ChannelMessage[] = [];
  for (const post of posts) {
    const next = relativeGraphPath(post['replies@odata.nextLink']);
    if (next === undefined) {
      whole.push(post);
      continue;
    }
    const walked = await walkReplies(graph, next);
    const replies = withoutRepeats([...(post.replies ?? []), ...walked.replies]);
    missing.push(...walked.missing.map((part) => ({ ...part, name: post.id, read: replies.length })));
    whole.push({ ...post, replies });
  }
  return whole;
};

export { MAX_REPLY_PAGES, walkReplies, withAllReplies };
