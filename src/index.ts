#!/usr/bin/env node

import { createServer } from "node:http";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { SSEServerTransport } from "@modelcontextprotocol/sdk/server/sse.js";
import { parseArgs } from "./args.js";
import { registerAllTools } from "./tools/index.js";
import { registerAllResources } from "./resources/index.js";

const args = await parseArgs(process.argv);
console.error(`Workspace: ${args.workspace}`);
console.error(`Listen:   ${args.host}:${args.port}`);

async function createServerInstance(): Promise<McpServer> {
  const server = new McpServer({
    name: "office-automation",
    version: "1.0.0",
  });
  registerAllTools(server, args.workspace);
  await registerAllResources(server, args.workspace);
  return server;
}

// --- SSE HTTP server ---
const activeTransports = new Map<string, SSEServerTransport>();

const httpServer = createServer(async (req, res) => {
  const url = new URL(req.url ?? "/", `http://${req.headers.host}`);

  if (req.method === "GET" && url.pathname === "/sse") {
    const transport = new SSEServerTransport("/messages", res);
    activeTransports.set(transport.sessionId, transport);
    transport.onclose = () => activeTransports.delete(transport.sessionId);
    const server = await createServerInstance();
    await server.connect(transport);
    return;
  }

  if (req.method === "POST" && url.pathname === "/messages") {
    const sessionId = url.searchParams.get("sessionId");
    if (!sessionId) {
      res.writeHead(400).end("Missing sessionId");
      return;
    }
    const transport = activeTransports.get(sessionId);
    if (!transport) {
      res.writeHead(404).end("Session not found");
      return;
    }
    await transport.handlePostMessage(req, res);
    return;
  }

  res.writeHead(404).end("Not Found");
});

httpServer.listen(args.port, args.host, () => {
  console.error(`MCP SSE server listening on http://${args.host}:${args.port}/sse`);
});
