import { readFile, unlink, mkdir } from "node:fs/promises";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { Poppler } from "node-poppler";
import { ResourceTemplate } from "@modelcontextprotocol/sdk/server/mcp.js";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { documentManager } from "../documents.js";

// Word constants
const wdFormatPDF = 17;

// Global ActiveXObject from winax
declare const ActiveXObject: {
  new (id: string, options?: Record<string, unknown>): any;
};

export function register(server: McpServer, _workspace: string): void {
  server.resource(
    "page-screenshot",
    new ResourceTemplate("screenshot://{document}/{pages}", {
      list: undefined,
    }),
    async (uri, { document: docName, pages }) => {
      const doc = documentManager.get(docName as string);
      if (!doc) {
        throw new Error(`Document "${docName}" not found. Use OpenDocument first.`);
      }

      // Parse page range "1-3" or "2"
      const pageStr = pages as string;
      let fromPage: number;
      let toPage: number;

      if (pageStr.includes("-")) {
        const [from, to] = pageStr.split("-").map(Number);
        fromPage = from;
        toPage = to;
      } else {
        fromPage = Number(pageStr);
        toPage = fromPage;
      }

      if (!Number.isFinite(fromPage) || !Number.isFinite(toPage) || fromPage < 1 || toPage < fromPage) {
        throw new Error(`Invalid page range: ${pageStr}`);
      }

      // Export to temp PDF
      const tempDir = join(tmpdir(), "office-automation");
      await mkdir(tempDir, { recursive: true });

      const timestamp = Date.now();
      const pdfPath = join(tempDir, `${docName}-${timestamp}.pdf`);
      const outputPrefix = join(tempDir, `${docName}-${timestamp}`);

      try {
        // Export Word doc to PDF
        doc.SaveAs2(pdfPath, wdFormatPDF);

        // Convert PDF pages to PNG
        const poppler = new Poppler();
        const options = {
          firstPageToConvert: fromPage,
          lastPageToConvert: toPage,
          pngFile: true,
          resolutionXYAxis: 150,
        };

        await poppler.pdfToCairo(pdfPath, outputPrefix, options);

        // Read generated PNG files
        const contents: Array<{ uri: string; blob: string; mimeType: string }> = [];

        for (let page = fromPage; page <= toPage; page++) {
          // poppler outputs as {prefix}-{page}.png
          const pngPath = `${outputPrefix}-${String(page).padStart(1, "0")}.png`;

          try {
            const data = await readFile(pngPath);
            contents.push({
              uri: uri.href,
              blob: data.toString("base64"),
              mimeType: "image/png",
            });
          } catch {
            // Page might not exist
          }
        }

        if (contents.length === 0) {
          throw new Error(`No pages generated for range ${pageStr}`);
        }

        return { contents };
      } finally {
        // Cleanup temp files
        await unlink(pdfPath).catch(() => {});
        for (let page = fromPage; page <= toPage; page++) {
          const pngPath = `${outputPrefix}-${String(page).padStart(1, "0")}.png`;
          await unlink(pngPath).catch(() => {});
        }
      }
    }
  );
}
