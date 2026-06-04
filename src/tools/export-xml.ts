import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { documentManager } from "../documents.js";

// Word constants
const wdActiveEndPageNumber = 3;
const wdFirstCharacterColumnNumber = 9;
const wdHeadingLevel1 = 1;
const wdHeadingLevel9 = 9;

interface ParagraphInfo {
  index: number;
  page: number;
  text: string;
  outlineLevel: number; // 0 = body text, 1-9 = heading
  column: number;
}

function escapeXml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function buildXmlTree(paragraphs: ParagraphInfo[]): string {
  const lines: string[] = [];
  lines.push('<?xml version="1.0" encoding="utf-8"?>');
  lines.push("<document>");

  // Track heading stack for nesting
  const stack: { level: number; indent: string }[] = [];
  let indent = "  ";

  for (const para of paragraphs) {
    const level = para.outlineLevel;
    const text = escapeXml(para.text.trim());

    // Close headings of equal or deeper level
    while (stack.length > 0 && stack[stack.length - 1].level >= level) {
      stack.pop();
      indent = stack.length > 0 ? "  ".repeat(stack.length + 1) : "  ";
      lines.push(`${indent}</heading>`);
    }

    if (level >= wdHeadingLevel1 && level <= wdHeadingLevel9) {
      // Heading element
      lines.push(`${indent}<heading para="${para.index}" page="${para.page}" level="${level}">${text}`);
      stack.push({ level, indent });
      indent = "  ".repeat(stack.length + 1);
    } else {
      // Body paragraph
      lines.push(`${indent}<para index="${para.index}" page="${para.page}">${text}</para>`);
    }
  }

  // Close any remaining open headings
  while (stack.length > 0) {
    stack.pop();
    indent = stack.length > 0 ? "  ".repeat(stack.length + 1) : "  ";
    lines.push(`${indent}</heading>`);
  }

  lines.push("</document>");
  return lines.join("\n");
}

export function register(server: McpServer, _workspace: string): void {
  server.tool(
    "ExportXml",
    "Export document structure as XML tree with paragraph numbers, filtered by page range",
    {
      document: z.string().describe("Name of the opened document"),
      fromPage: z.number().int().min(1).describe("Start page number (inclusive)"),
      toPage: z.number().int().min(1).describe("End page number (inclusive)"),
    },
    async ({ document: docName, fromPage, toPage }) => {
      const doc = documentManager.get(docName);
      if (!doc) {
        return {
          content: [{ type: "text" as const, text: `Error: document "${docName}" not found. Use OpenDocument first.` }],
          isError: true,
        };
      }

      if (fromPage > toPage) {
        return {
          content: [{ type: "text" as const, text: "Error: fromPage must be <= toPage" }],
          isError: true,
        };
      }

      try {
        const paragraphs = doc.Paragraphs;
        const count = paragraphs.Count;
        const result: ParagraphInfo[] = [];

        for (let i = 1; i <= count; i++) {
          const para = paragraphs.Item(i);
          const range = para.Range;
          const page = range.Information(wdActiveEndPageNumber);

          // Skip paragraphs outside page range
          if (page < fromPage) continue;
          if (page > toPage) break; // Pages are ordered, safe to break

          const text = range.Text ?? "";
          if (text.trim().length === 0) continue; // Skip empty paragraphs

          const outlineLevel = para.OutlineLevel;
          const column = range.Information(wdFirstCharacterColumnNumber);

          result.push({
            index: i,
            page,
            text,
            outlineLevel,
            column,
          });
        }

        if (result.length === 0) {
          return {
            content: [{ type: "text" as const, text: `No paragraphs found on pages ${fromPage}-${toPage}` }],
          };
        }

        const xml = buildXmlTree(result);
        return {
          content: [{ type: "text" as const, text: xml }],
        };
      } catch (err) {
        return {
          content: [{ type: "text" as const, text: `Error exporting XML: ${err}` }],
          isError: true,
        };
      }
    }
  );
}
