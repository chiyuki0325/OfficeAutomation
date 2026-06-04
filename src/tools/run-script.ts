import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { documentManager } from "../documents.js";

export function register(server: McpServer, _workspace: string): void {
  server.tool(
    "RunScript",
    "Run custom JavaScript with access to doc (Word COM object) and bench (per-document storage)",
    {
      document: z.string().describe("Document ID (from OpenDocument)"),
      script: z.string().describe("JavaScript code to execute. Available variables: doc, bench"),
    },
    async ({ document: docId, script }) => {
      const doc = documentManager.get(docId);
      if (!doc) {
        return {
          content: [{ type: "text" as const, text: `Error: document "${docId}" not found. Use OpenDocument first.` }],
          isError: true,
        };
      }

      const bench = documentManager.getBench(docId);
      if (!bench) {
        return {
          content: [{ type: "text" as const, text: `Error: bench not found for "${docId}"` }],
          isError: true,
        };
      }

      try {
        const fn = new Function("doc", "bench", script);
        const result = await fn(doc, bench);

        return {
          content: [{
            type: "text" as const,
            text: result !== undefined ? JSON.stringify(result, null, 2) : "(no return value)",
          }],
        };
      } catch (err) {
        return {
          content: [{ type: "text" as const, text: `Script error: ${err}` }],
          isError: true,
        };
      }
    }
  );
}
