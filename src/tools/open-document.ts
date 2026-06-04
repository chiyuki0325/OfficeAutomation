import { join, basename, extname } from "node:path";
import { stat } from "node:fs/promises";
import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { documentManager } from "../documents.js";
import { generateDocId } from "../doc-id.js";

// winax sets global.ActiveXObject when imported
declare const ActiveXObject: {
  new (id: string, options?: Record<string, unknown>): any;
};

export function register(server: McpServer, workspace: string): void {
  server.tool(
    "OpenDocument",
    "Open a Word document and store its reference. Returns structured data with document ID.",
    { path: z.string().describe("Relative path to the document within the workspace") },
    async ({ path: relPath }) => {
      const absPath = join(workspace, relPath);

      // Validate file exists
      try {
        const s = await stat(absPath);
        if (s.isDirectory()) {
          return {
            content: [{ type: "text" as const, text: `Error: ${relPath} is a directory, not a file` }],
            isError: true,
          };
        }
      } catch {
        return {
          content: [{ type: "text" as const, text: `Error: file not found: ${relPath}` }],
          isError: true,
        };
      }

      // Derive document name and ID
      const name = basename(relPath, extname(relPath));
      const id = generateDocId(name);

      if (documentManager.has(id)) {
        return {
          content: [{ type: "text" as const, text: `Document "${name}" (id: ${id}) is already open` }],
        };
      }

      try {
        // Import winax to register global.ActiveXObject
        await import("winax");
        const word = new ActiveXObject("Word.Application", { activate: false });
        word.Visible = true;
        const doc = word.Documents.Open(absPath);
        documentManager.add(id, name, doc);

        return {
          content: [{
            type: "text" as const,
            text: JSON.stringify({ id, name, path: relPath }, null, 2),
          }],
        };
      } catch (err) {
        return {
          content: [{ type: "text" as const, text: `Error opening document: ${err}` }],
          isError: true,
        };
      }
    }
  );
}
