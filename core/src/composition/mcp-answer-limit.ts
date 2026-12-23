import type { RenderContext } from '../presenter/render-to-string.ts';

/*
 * The size of one MCP message. A client closes the connection above its own
 * limit (10 MB in the SDK), and the agent then loses the server. A converted
 * text has its own, smaller limit and goes to a file (INLINE_TEXT_LIMIT); JSON
 * has no file to go to, so the only remedy is to ask for less.
 */
const MESSAGE_LIMIT = 8_000_000;

const remedy = ({ supportsSelect, supportsTop }: RenderContext): string => {
  const levers = [...(supportsSelect ? ['`select` in `params` (fewer fields)'] : []), ...(supportsTop ? ['`top` (fewer items)'] : [])];
  return levers.length === 0 ? 'a smaller range, or fewer items for each page' : `give ${levers.join(', or ')}`;
};

/** The refusal of an answer that is too large for one message, or undefined. The size is that of the JSON text on the wire. */
export const largeAnswerMessage = (answer: string, context: RenderContext): string | undefined => {
  const bytes = new TextEncoder().encode(JSON.stringify(answer)).length;
  if (bytes <= MESSAGE_LIMIT) return undefined;
  return `${context.commandName} returned ${(bytes / 1e6).toFixed(1)} MB, more than the limit of 8 MB for one answer. Ask for less: ${remedy(context)}.`;
};
