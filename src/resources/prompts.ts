import { readdir, readFile } from "node:fs/promises";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";

const __dirname = dirname(fileURLToPath(import.meta.url));
const projectRoot = join(__dirname, "..", "..");

export async function register(server: McpServer, _workspace: string): Promise<void> {
  const promptsDir = join(projectRoot, "prompts");

  let entries;
  try {
    entries = await readdir(promptsDir, { withFileTypes: true });
  } catch {
    return;
  }

  const mdFiles = entries.filter((e) => e.isFile() && e.name.endsWith(".md"));

  for (const file of mdFiles) {
    const name = file.name;
    const filePath = join(promptsDir, name);
    const uri = `prompt://${name}`;

    server.resource(name, uri, async (readUri) => {
      const content = await readFile(filePath, "utf-8");
      return {
        contents: [
          {
            uri: readUri.href,
            text: content,
            mimeType: "text/markdown",
          },
        ],
      };
    });
  }
}
