import { join, basename, extname } from "node:path";
import { stat } from "node:fs/promises";
import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { documentManager } from "../documents.js";

// winax sets global.ActiveXObject when imported
declare const ActiveXObject: {
  new (id: string, options?: Record<string, unknown>): any;
};

export function register(server: McpServer, workspace: string): void {
  server.tool(
    "OpenDocument",
    "Open a Word document and store its reference by name",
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

      // Derive document name from filename (without extension)
      const name = basename(relPath, extname(relPath));

      if (documentManager.has(name)) {
        return {
          content: [{ type: "text" as const, text: `Document "${name}" is already open` }],
        };
      }

      try {
        // Import winax to register global.ActiveXObject
        await import("winax");
        const word = new ActiveXObject("Word.Application", { activate: false });
        word.Visible = false;
        const doc = word.Documents.Open(absPath);
        documentManager.add(name, doc);

        return {
          content: [{ type: "text" as const, text: `Opened document "${name}" from ${relPath}` }],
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
