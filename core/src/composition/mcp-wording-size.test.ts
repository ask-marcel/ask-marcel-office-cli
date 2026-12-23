import { expect, it } from 'bun:test';
import { mcpText } from './mcp-wording.ts';

// An MCP server has no stdout that the client reads (review, 2026-12-23).
it('says that a payload is too large for one answer, and names no stdout', () => {
  const cli =
    '--output-path: get-widget-file returned a ~3.0 MB inline payload — too large to print to stdout (it would flood the context). Re-run with `--output-path <file>` to write the bytes to disk; the envelope then carries `savedTo` instead of `base64`.';
  expect(mcpText(cli)).toBe(
    '`outputPath`: get-widget-file returned a ~3.0 MB inline payload — too large for one answer (it would flood the context). Re-run with `outputPath` to write the bytes to disk; the envelope then carries `savedTo` instead of `base64`.'
  );
});
