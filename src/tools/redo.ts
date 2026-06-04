import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { documentManager } from "../documents.js";

export function register(server: McpServer, _workspace: string): void {
  server.tool(
    "Redo",
    "Redo the last undone action on a document",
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

      const entry = documentManager.popRedo(docId);
      if (!entry) {
        return {
          content: [{ type: "text" as const, text: "Nothing to redo." }],
        };
      }

      try {
        doc.Redo();
        documentManager.pushUndo(docId, entry.intent);

        return {
          content: [{
            type: "text" as const,
            text: JSON.stringify({ redone: entry.intent, timestamp: entry.timestamp }),
          }],
        };
      } catch (err) {
        // Restore redo entry on failure
        documentManager.pushRedo(docId, entry);
        return {
          content: [{ type: "text" as const, text: `Redo error: ${err}` }],
          isError: true,
        };
      }
    }
  );
}
