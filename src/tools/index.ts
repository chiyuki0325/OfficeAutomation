import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { register as registerListWorkspace } from "./list-workspace.js";
import { register as registerOpenDocument } from "./open-document.js";
import { register as registerReadPage } from "./export-xml.js";
import { register as registerRunScript } from "./run-script.js";
import { register as registerUndo } from "./undo.js";
import { register as registerRedo } from "./redo.js";

export function registerAllTools(server: McpServer, workspace: string): void {
  registerListWorkspace(server, workspace);
  registerOpenDocument(server, workspace);
  registerReadPage(server, workspace);
  registerRunScript(server, workspace);
  registerUndo(server, workspace);
  registerRedo(server, workspace);
}
