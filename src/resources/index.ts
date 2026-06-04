import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { register as registerPageScreenshot } from "./page-screenshot.js";
import { register as registerPrompts } from "./prompts.js";

export async function registerAllResources(server: McpServer, workspace: string): Promise<void> {
  registerPageScreenshot(server, workspace);
  await registerPrompts(server, workspace);
}
