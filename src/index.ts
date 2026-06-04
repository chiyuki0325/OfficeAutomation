#!/usr/bin/env node

import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { z } from "zod";

// Create server instance
const server = new McpServer({
  name: "office-automation",
  version: "1.0.0",
});

// TODO: Register Office automation tools here
// Example:
// server.registerTool("open_word", { ... }, async () => { ... });

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error("Office Automation MCP Server running on stdio");
}

main().catch((error) => {
  console.error("Fatal error in main():", error);
  process.exit(1);
});
