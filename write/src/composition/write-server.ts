/*
 * The MCP server of the write package: the core gateway (`mcp-shell.ts`) given
 * the write package (`write-package.ts`), on the write graph alone. It has
 * three tools: list-commands, get-command-docs and run-write-command. With the
 * run journal (`runs`, write-runs.ts), each draft command gets a run id, and
 * the server adds `undo` (read-only) and `undo-apply` (destructive). The
 * switches (`switches`, write-switches.ts) are required: a command that changes
 * the tenant runs only when it is on (ADR 0006), and the undo tools are not
 * behind that gate. The tool `config` shows and changes the switches, and
 * list-commands ends with the count of the commands that are on
 * (config-shells.ts). The bin imports this module dynamically, so a plain command
 * never loads the SDK.
 */
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import type { McpShellDeps } from '@ask-marcel/office-core/composition/mcp-shell.ts';
import { buildMcpShell } from '@ask-marcel/office-core/composition/mcp-shell.ts';
import { addUndoTools } from '@ask-marcel/office-core/composition/undo-shells.ts';
import type { WriteGraph } from '@ask-marcel/office-core/infra/write-graph.ts';
import { withNamedErrors } from '@ask-marcel/office-core/use-cases/commands/named-graph.ts';
import { undoHandlers } from '../use-cases/commands/write-commands.ts';
import type { SwitchDeps } from '../use-cases/switches/read-switches.ts';
import { addConfigTool, switchNote } from './config-shells.ts';
import { commandPackage } from './write-package.ts';
import { createWriteGate } from './write-switches.ts';

type BuildWriteMcpServerDeps = Omit<McpShellDeps<WriteGraph>, 'commandPackage' | 'addTools' | 'gate' | 'listNote'> & { readonly switches: SwitchDeps };

const buildWriteMcpServer = (deps: BuildWriteMcpServerDeps): McpServer => {
  const { runs, graph, switches, ...shell } = deps;
  const addTools = (server: McpServer): void => {
    addConfigTool(server, switches);
    if (runs !== undefined) addUndoTools(server, { runs, graph: withNamedErrors(graph, commandPackage), handlers: undoHandlers });
  };
  const gated = { ...shell, graph, commandPackage, gate: createWriteGate(switches), listNote: async () => switchNote(switches), addTools };
  return buildMcpShell(runs === undefined ? gated : { ...gated, runs });
};

export { buildWriteMcpServer };
export type { BuildWriteMcpServerDeps };
