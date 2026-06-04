import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { documentManager } from "../documents.js";

export function register(server: McpServer, _workspace: string): void {
  server.tool(
    "RunScript",
    "Run custom JavaScript with access to doc (Word COM) and bench (per-document storage). Records undo.",
    {
      document: z.string().describe("Document ID (from OpenDocument)"),
      intent: z.string().describe("Human-readable description of what this script does"),
      script: z.string().describe("JavaScript code. Variables: doc, bench"),
    },
    async ({ document: docId, intent, script }) => {
      const doc = documentManager.get(docId);
      if (!doc) {
        return {
          content: [{ type: "text" as const, text: `Error: document "${docId}" not found.` }],
          isError: true,
        };
      }

      // Concurrency check
      if (!documentManager.lock(docId)) {
        return {
          content: [{ type: "text" as const, text: `Error: another script is running on "${docId}".` }],
          isError: true,
        };
      }

      const bench = documentManager.getBench(docId)!;

      try {
        // Edge case: if already recording, end it first
        try {
          if (doc.UndoRecord?.IsRecordingCustomRecord) {
            doc.UndoRecord.EndCustomRecord();
          }
        } catch { /* ignore if API not available */ }

        // Start custom undo record
        try {
          doc.UndoRecord.StartCustomRecord(intent);
        } catch { /* ignore if API not available */ }

        // Execute script
        const fn = new Function("doc", "bench", script);
        const result = await fn(doc, bench);

        // End custom undo record
        try {
          doc.UndoRecord.EndCustomRecord();
        } catch { /* ignore if API not available */ }

        // Push to undo stack
        documentManager.pushUndo(docId, intent);

        return {
          content: [{
            type: "text" as const,
            text: result !== undefined ? JSON.stringify(result, null, 2) : "(no return value)",
          }],
        };
      } catch (err) {
        // Try to end recording on error
        try {
          doc.UndoRecord?.EndCustomRecord?.();
        } catch { /* ignore */ }

        return {
          content: [{ type: "text" as const, text: `Script error: ${err}` }],
          isError: true,
        };
      } finally {
        documentManager.unlock(docId);
      }
    }
  );
}
