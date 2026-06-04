import { readdir } from "node:fs/promises";
import { join, relative } from "node:path";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";

export function register(server: McpServer, workspace: string): void {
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
            files.push(relative(workspace, full));
          }
        }
      }

      await walk(workspace);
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
}
