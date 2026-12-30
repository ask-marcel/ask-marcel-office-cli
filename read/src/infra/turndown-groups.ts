import type TurndownService from 'turndown';

/*
 * Turndown joins the text of the children of a node one after the other, and
 * reads the end of the whole text so far for each of them. So 40,000 paragraphs
 * side by side cost 40,000 copies of the text (11 s for 2 MB). Here a node with
 * many children shows them to turndown in groups, each joined on its own first.
 * The joined text is the same, because the join of turndown only counts the line
 * breaks at each seam.
 */

type TreeNode = { readonly nodeName: string; readonly childNodes: ArrayLike<unknown> };
type Rule = { readonly replacement: (content: string, node: unknown, options: unknown) => string };
type RuleSet = { forNode: (node: TreeNode) => Rule };

const GROUP_FROM = 100;

// The element around the whole page, because turndown asks for no rule for its own root.
const PAGE = 'X-PAGE';

const inPage = (html: string): string => `<x-page>${html}</x-page>`;

const asItIs: Rule = { replacement: (content) => content };

const groupsOf = (parent: TreeNode, groups: WeakSet<object>): ReadonlyArray<object> => {
  const children = Array.from(parent.childNodes);
  const size = Math.ceil(Math.sqrt(children.length));
  return Array.from({ length: Math.ceil(children.length / size) }, (_, i) => {
    // What turndown reads of an element: a block that is not blank gets no space of its own.
    const group = { nodeType: 1, nodeName: 'DIV', textContent: PAGE, parentNode: parent, childNodes: children.slice(i * size, (i + 1) * size) };
    groups.add(group);
    return group;
  });
};

const groupLongLists = (td: TurndownService): void => {
  const { rules } = td as unknown as { readonly rules: RuleSet };
  const ruleOf = rules.forNode.bind(rules);
  const groups = new WeakSet<object>();
  rules.forNode = (node) => {
    if (groups.has(node)) return asItIs;
    const isPage = node.nodeName === PAGE;
    if (isPage) Object.assign(node, { flankingWhitespace: { leading: '', trailing: '' } });
    const rule = isPage ? asItIs : ruleOf(node);
    // The rule of a cell looks for its place among the children of the row.
    if (node.childNodes.length <= GROUP_FROM || node.nodeName === 'TR') return rule;
    Object.defineProperty(node, 'childNodes', { value: groupsOf(node, groups), configurable: true });
    return {
      replacement: (content, element, options) => {
        Reflect.deleteProperty(node, 'childNodes');
        return rule.replacement(content, element, options);
      },
    };
  };
};

export { groupLongLists, inPage };
