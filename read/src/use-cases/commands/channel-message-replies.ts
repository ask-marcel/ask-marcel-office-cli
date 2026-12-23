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

/** The posts of a page with every reply: a post that came with a link to more of them gets those too. */
const withAllReplies = async (graph: ReadGraph, posts: ReadonlyArray<ChannelMessage>, missing: MissingPart[]): Promise<ReadonlyArray<ChannelMessage>> => {
  const whole: ChannelMessage[] = [];
  for (const post of posts) {
    const next = relativeGraphPath(post['replies@odata.nextLink']);
    const inlined = post.replies ?? [];
    const walked = next === undefined ? { replies: [], missing: [] } : await walkReplies(graph, next);
    missing.push(...walked.missing.map((part) => ({ ...part, name: post.id, read: inlined.length + walked.replies.length })));
    whole.push(next === undefined ? post : { ...post, replies: [...inlined, ...walked.replies] });
  }
  return whole;
};

export { MAX_REPLY_PAGES, walkReplies, withAllReplies };
