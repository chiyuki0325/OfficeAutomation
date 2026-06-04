import { readdir, readFile } from "node:fs/promises";
import { join } from "node:path";
import { ResourceTemplate } from "@modelcontextprotocol/sdk/server/mcp.js";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";

export function register(server: McpServer, workspace: string): void {
  const promptsDir = join(workspace, "prompts");

  server.resource(
    "prompts",
    new ResourceTemplate("prompt://{filename}", {
      list: async () => {
        try {
          const entries = await readdir(promptsDir, { withFileTypes: true });
          const mdFiles = entries
            .filter((e) => e.isFile() && e.name.endsWith(".md"))
            .map((e) => ({
              uri: `prompt://${e.name}`,
              name: e.name,
              description: `Prompt: ${e.name}`,
            }));
          return { resources: mdFiles };
        } catch {
          return { resources: [] };
        }
      },
    }),
    async (uri, { filename }) => {
      const name = filename as string;
      const filePath = join(promptsDir, name);

      if (!name.endsWith(".md")) {
        throw new Error(`Only .md files are supported, got: ${name}`);
      }

      try {
        const content = await readFile(filePath, "utf-8");
        return {
          contents: [
            {
              uri: uri.href,
              text: content,
              mimeType: "text/markdown",
            },
          ],
        };
      } catch {
        throw new Error(`Prompt file not found: ${name}`);
      }
    }
  );
}
