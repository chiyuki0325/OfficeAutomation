import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { register as registerPageScreenshot } from "./page-screenshot.js";
import { register as registerPrompts } from "./prompts.js";

export function registerAllResources(server: McpServer, workspace: string): void {
  registerPageScreenshot(server, workspace);
  registerPrompts(server, workspace);
}
