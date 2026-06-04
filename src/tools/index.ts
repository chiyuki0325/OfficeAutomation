import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { register as registerListWorkspace } from "./list-workspace.js";
import { register as registerOpenDocument } from "./open-document.js";
import { register as registerExportXml } from "./export-xml.js";

export function registerAllTools(server: McpServer, workspace: string): void {
  registerListWorkspace(server, workspace);
  registerOpenDocument(server, workspace);
  registerExportXml(server, workspace);
}
