/*
 * The MCP server of the write package: the core gateway (`mcp-shell.ts`) given
 * the write package (`write-package.ts`), on the write graph alone. It has
 * three tools: list-commands, get-command-docs and run-write-command. With the
 * run journal (`runs`, write-runs.ts), each draft command gets a run id, and
 * the server adds `undo` (read-only) and `undo-apply` (destructive). The
 * switches (`switches`, write-switches.ts) are required: a command that changes
 * the tenant runs only when it is on (ADR 0006), and the undo tools are not
 * behind that gate. The bin imports this module dynamically, so a plain command
 * never loads the SDK.
 */
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import type { McpShellDeps } from '@ask-marcel/office-core/composition/mcp-shell.ts';
import { buildMcpShell } from '@ask-marcel/office-core/composition/mcp-shell.ts';
import { addUndoTools } from '@ask-marcel/office-core/composition/undo-shells.ts';
import type { WriteGraph } from '@ask-marcel/office-core/infra/write-graph.ts';
import { undoHandlers } from '../use-cases/commands/write-commands.ts';
import type { SwitchDeps } from '../use-cases/switches/read-switches.ts';
import { commandPackage } from './write-package.ts';
import { createWriteGate } from './write-switches.ts';

type BuildWriteMcpServerDeps = Omit<McpShellDeps<WriteGraph>, 'commandPackage' | 'addTools' | 'gate'> & { readonly switches: SwitchDeps };

const buildWriteMcpServer = (deps: BuildWriteMcpServerDeps): McpServer => {
  const { runs, graph, switches, ...shell } = deps;
  const gated = { ...shell, graph, commandPackage, gate: createWriteGate(switches) };
  if (runs === undefined) return buildMcpShell(gated);
  return buildMcpShell({ ...gated, runs, addTools: (server) => addUndoTools(server, { runs, graph, handlers: undoHandlers }) });
};

export { buildWriteMcpServer };
export type { BuildWriteMcpServerDeps };
