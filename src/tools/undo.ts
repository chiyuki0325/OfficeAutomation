import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { documentManager } from "../documents.js";

export function register(server: McpServer, _workspace: string): void {
  server.tool(
    "Undo",
    "Undo the last action on a document",
    {
      document: z.string().describe("Document ID (from OpenDocument)"),
    },
    async ({ document: docId }) => {
      const doc = documentManager.get(docId);
      if (!doc) {
        return {
          content: [{ type: "text" as const, text: `Error: document "${docId}" not found.` }],
          isError: true,
        };
      }

      const entry = documentManager.popUndo(docId);
      if (!entry) {
        return {
          content: [{ type: "text" as const, text: "Nothing to undo." }],
        };
      }

      try {
        doc.Undo();
        documentManager.pushRedo(docId, entry);

        return {
          content: [{
            type: "text" as const,
            text: JSON.stringify({ undone: entry.intent, timestamp: entry.timestamp }),
          }],
        };
      } catch (err) {
        // Restore undo entry on failure
        documentManager.pushUndo(docId, entry.intent);
        return {
          content: [{ type: "text" as const, text: `Undo error: ${err}` }],
          isError: true,
        };
      }
    }
  );
}
