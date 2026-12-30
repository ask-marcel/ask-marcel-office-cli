/**
 * How much work an HTML text is for turndown, from one pass over its tags and
 * before anything is parsed. The parser and turndown walk the tree again for each
 * level, so the work grows with the number of the tags times their depth. An
 * ordinary mail of 3 MB with 30 levels of tables is about 6 million. Above
 * MAX_WORK (some seconds) the caller shows plain text, because no timer can stop
 * the conversion once it runs.
 */

const MAX_WORK = 50_000_000;

// The parser, the rules and the texts of one tag, counted in levels.
const WORK_OF_A_TAG = 100;

// Elements without an end tag, and those that the next one of their kind closes, such as
// `<a name="part">`: they do not add up, so they make no depth of their own.
const NO_DEPTH: ReadonlySet<string> = new Set(
  'a area base br col colgroup dd dt embed hr img input link li meta nobr option p param source tbody td tfoot th thead tr track wbr body head html'.split(' ')
);

// The parser opens each of these again in each later paragraph, until its end tag comes. Not `a`: only one is open.
const FORMATS: ReadonlySet<string> = new Set('b big code em font i s small strike strong tt u'.split(' '));

// The parser keeps three open formats that are written the same way, not more.
const SAME_FORMATS = 3;

const NAME = /^\/?([a-z][^\s/>]*)/i;

/** The tags of an HTML text, each without its `<` and `>`. What stands in a comment is none. */
const tagsOf = function* (html: string): Generator<string> {
  let at = html.indexOf('<');
  while (at !== -1) {
    const isComment = html.startsWith('<!--', at);
    const end = html.indexOf(isComment ? '-->' : '>', at + 1);
    if (end === -1) return;
    if (!isComment) yield html.slice(at + 1, end);
    at = html.indexOf('<', end);
  }
};

type Counts = { readonly of: (key: string) => number; readonly add: (key: string, by: number) => void; readonly all: () => ReadonlyArray<number> };

const createCounts = (): Counts => {
  const counts = new Map<string, number>();
  const of = (key: string): number => counts.get(key) ?? 0;
  return { of, add: (key, by) => counts.set(key, of(key) + by), all: () => [...counts.values()] };
};

type SeenTags = { readonly start: (name: string, tag: string) => void; readonly end: (name: string) => void; readonly count: () => number };

// The depth. An end tag closes all that was opened after its own start tag. One with no start tag closes nothing.
const createOpenTags = (): SeenTags => {
  const names: string[] = [];
  const counts = createCounts();
  return {
    count: () => names.length,
    start: (name, tag) => {
      if (NO_DEPTH.has(name) || tag.endsWith('/')) return;
      names.push(name);
      counts.add(name, 1);
    },
    end: (name) => {
      if (counts.of(name) === 0) return;
      const first = names.lastIndexOf(name);
      for (const closed of names.splice(first)) counts.add(closed, -1);
    },
  };
};

// The formats that no end tag takes back.
const createOpenFormats = (): SeenTags => {
  const open = new Map<string, string[]>();
  const written = createCounts();
  return {
    count: () => written.all().reduce((total, times) => total + Math.min(times, SAME_FORMATS), 0),
    start: (name, tag) => {
      if (!FORMATS.has(name)) return;
      const tags = open.get(name);
      if (tags === undefined) open.set(name, [tag]);
      else tags.push(tag);
      written.add(tag, 1);
    },
    end: (name) => {
      const tag = open.get(name)?.pop();
      if (tag !== undefined) written.add(tag, -1);
    },
  };
};

/** `max` is for a test. */
const isTooMuchWork = (html: string, max: number = MAX_WORK): boolean => {
  const open = createOpenTags();
  const formats = createOpenFormats();
  let work = 0;
  let tags = 0;
  for (const tag of tagsOf(html)) {
    const name = NAME.exec(tag)?.[1]?.toLowerCase();
    if (name === undefined) continue;
    for (const seen of [open, formats]) {
      if (tag.startsWith('/')) seen.end(name);
      else seen.start(name, tag);
    }
    tags += 1;
    work += WORK_OF_A_TAG + open.count();
    if (work > max) return true;
  }
  return work + (tags * formats.count() ** 2) / 3 > max;
};

export { isTooMuchWork };
