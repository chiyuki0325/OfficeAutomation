#!/usr/bin/env node

import { createServer } from "node:http";
import { readdir } from "node:fs/promises";
import { join, relative } from "node:path";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { SSEServerTransport } from "@modelcontextprotocol/sdk/server/sse.js";
import { parseArgs } from "./args.js";

const args = await parseArgs(process.argv);
console.error(`Workspace: ${args.workspace}`);
console.error(`Listen:   ${args.host}:${args.port}`);

// --- MCP server ---
const server = new McpServer({
  name: "office-automation",
  version: "1.0.0",
});

server.tool(
  "ListWorkspace",
  "List all files in the workspace directory recursively",
  {},
  async () => {
    const files: string[] = [];

    async function walk(dir: string) {
      const entries = await readdir(dir, { withFileTypes: true });
      for (const entry of entries) {
        const full = join(dir, entry.name);
        if (entry.isDirectory()) {
          await walk(full);
        } else {
          files.push(relative(args.workspace, full));
        }
      }
    }

    await walk(args.workspace);
    files.sort();

    return {
      content: [
        {
          type: "text" as const,
          text: files.length > 0 ? files.join("\n") : "(empty workspace)",
        },
      ],
    };
  }
);

// --- SSE HTTP server ---
const activeTransports = new Map<string, SSEServerTransport>();

const httpServer = createServer(async (req, res) => {
  const url = new URL(req.url ?? "/", `http://${req.headers.host}`);

  if (req.method === "GET" && url.pathname === "/sse") {
    const transport = new SSEServerTransport("/messages", res);
    activeTransports.set(transport.sessionId, transport);
    transport.onclose = () => activeTransports.delete(transport.sessionId);
    await server.connect(transport);
    await transport.start();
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
