import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { documentManager } from "../documents.js";

// Word constants
const wdActiveEndPageNumber = 3;
const wdHeadingLevel1 = 1;
const wdHeadingLevel9 = 9;
const wdInlineShapePicture = 3;
const wdInlineShapeLinkedPicture = 4;
const wdInlineShapeLinkedOLEObject = 1;
const wdInlineShapeEmbeddedOLEObject = 2;
const wdInlineShapeHorizontalLine = 7;

interface ParagraphInfo {
  index: number;
  page: number;
  text: string;
  outlineLevel: number;
}

interface InlineShapeInfo {
  index: number;
  page: number;
  type: number;
  width: number;
  height: number;
  altText: string;
}

interface TableInfo {
  index: number;
  page: number;
  rows: number;
  cols: number;
  html: string;
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function inlineShapeTypeName(type: number): string {
  switch (type) {
    case wdInlineShapeEmbeddedOLEObject: return "ole-embedded";
    case wdInlineShapeLinkedOLEObject: return "ole-linked";
    case wdInlineShapePicture: return "picture";
    case wdInlineShapeLinkedPicture: return "picture-linked";
    case wdInlineShapeHorizontalLine: return "horizontal-line";
    default: return `unknown-${type}`;
  }
}

function renderTable(table: any, index: number): TableInfo {
  const rows = table.Rows.Count;
  const cols = table.Columns.Count;
  const page = table.Range.Information(wdActiveEndPageNumber);

  const lines: string[] = [];
  lines.push(`<table index="${index}" rows="${rows}" cols="${cols}">`);

  for (let r = 1; r <= rows; r++) {
    lines.push("  <tr>");
    for (let c = 1; c <= cols; c++) {
      let cellText = "";
      try {
        cellText = table.Cell(r, c).Range.Text ?? "";
      } catch {
        // merged cells may throw
      }
      // Strip trailing \r from cell text
      cellText = cellText.replace(/\r$/, "").trim();
      lines.push(`    <td>${escapeHtml(cellText)}</td>`);
    }
    lines.push("  </tr>");
  }

  lines.push("</table>");

  return { index, page, rows, cols, html: lines.join("\n") };
}

function buildOutput(paragraphs: ParagraphInfo[], shapes: InlineShapeInfo[], tables: TableInfo[]): string {
  const lines: string[] = [];
  lines.push("<document>");

  // Group by page
  const pageParas = new Map<number, ParagraphInfo[]>();
  for (const p of paragraphs) {
    const arr = pageParas.get(p.page) ?? [];
    arr.push(p);
    pageParas.set(p.page, arr);
  }

  const pageShapes = new Map<number, InlineShapeInfo[]>();
  for (const s of shapes) {
    const arr = pageShapes.get(s.page) ?? [];
    arr.push(s);
    pageShapes.set(s.page, arr);
  }

  const pageTables = new Map<number, TableInfo[]>();
  for (const t of tables) {
    const arr = pageTables.get(t.page) ?? [];
    arr.push(t);
    pageTables.set(t.page, arr);
  }

  const allPages = new Set([...pageParas.keys(), ...pageShapes.keys(), ...pageTables.keys()]);

  let indent = "  ";
  const stack: { level: number }[] = [];

  function closeToLevel(targetLevel: number) {
    while (stack.length > 0 && stack[stack.length - 1].level >= targetLevel) {
      stack.pop();
      indent = "  ".repeat(stack.length + 1);
      lines.push(`${indent}</heading>`);
    }
  }

  for (const page of [...allPages].sort((a, b) => a - b)) {
    lines.push(`  <page number="${page}">`);
    indent = "    ";
    stack.length = 0;

    // Inline shapes
    for (const shape of pageShapes.get(page) ?? []) {
      const alt = shape.altText ? ` alt="${escapeHtml(shape.altText)}"` : "";
      lines.push(`${indent}<inlineshape index="${shape.index}" type="${inlineShapeTypeName(shape.type)}" width="${Math.round(shape.width)}" height="${Math.round(shape.height)}"${alt}/>`);
    }

    // Paragraphs
    for (const para of pageParas.get(page) ?? []) {
      const level = para.outlineLevel;
      const text = escapeHtml(para.text.trim());

      closeToLevel(level);

      if (level >= wdHeadingLevel1 && level <= wdHeadingLevel9) {
        lines.push(`${indent}<heading index="${para.index}" level="${level}">${text}`);
        stack.push({ level });
        indent = "  ".repeat(stack.length + 2);
      } else {
        lines.push(`${indent}<para index="${para.index}">${text}</para>`);
      }
    }

    // Tables (rendered as HTML)
    for (const table of pageTables.get(page) ?? []) {
      closeToLevel(0);
      // Indent table HTML
      const tableLines = table.html.split("\n");
      for (const tl of tableLines) {
        lines.push(`${indent}${tl}`);
      }
    }

    closeToLevel(0);
    lines.push("  </page>");
  }

  lines.push("</document>");
  return lines.join("\n");
}

export function register(server: McpServer, _workspace: string): void {
  server.tool(
    "ReadPage",
    "Read document pages as an XML-like tree with paragraphs, inline shapes, and tables (HTML). All indices start from 1.",
    {
      document: z.string().describe("Document ID (from OpenDocument)"),
      fromPage: z.number().int().min(1).describe("Start page number (inclusive)"),
      toPage: z.number().int().min(1).describe("End page number (inclusive)"),
    },
    async ({ document: docId, fromPage, toPage }) => {
      const doc = documentManager.get(docId);
      if (!doc) {
        return {
          content: [{ type: "text" as const, text: `Error: document "${docId}" not found. Use OpenDocument first.` }],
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
        // Paragraphs
        const paragraphs = doc.Paragraphs;
        const paraCount = paragraphs.Count;
        const result: ParagraphInfo[] = [];

        for (let i = 1; i <= paraCount; i++) {
          const para = paragraphs.Item(i);
          const range = para.Range;
          const page = range.Information(wdActiveEndPageNumber);

          if (page < fromPage) continue;
          if (page > toPage) break;

          const text = range.Text ?? "";
          if (text.trim().length === 0) continue;

          result.push({ index: i, page, text, outlineLevel: para.OutlineLevel });
        }

        // Inline shapes
        const inlineShapes = doc.InlineShapes;
        const shapeCount = inlineShapes.Count;
        const shapes: InlineShapeInfo[] = [];

        for (let i = 1; i <= shapeCount; i++) {
          const shape = inlineShapes.Item(i);
          const page = shape.Range.Information(wdActiveEndPageNumber);

          if (page < fromPage) continue;
          if (page > toPage) break;

          shapes.push({
            index: i,
            page,
            type: shape.Type,
            width: shape.Width,
            height: shape.Height,
            altText: shape.AlternativeText ?? "",
          });
        }

        // Tables
        const tables = doc.Tables;
        const tableCount = tables.Count;
        const tableResult: TableInfo[] = [];

        for (let i = 1; i <= tableCount; i++) {
          const table = tables.Item(i);
          const page = table.Range.Information(wdActiveEndPageNumber);

          if (page < fromPage) continue;
          if (page > toPage) break;

          tableResult.push(renderTable(table, i));
        }

        if (result.length === 0 && shapes.length === 0 && tableResult.length === 0) {
          return {
            content: [{ type: "text" as const, text: `No content found on pages ${fromPage}-${toPage}` }],
          };
        }

        // Update read window with paragraph indices
        const readWindow = documentManager.getReadWindow(docId);
        if (readWindow) {
          readWindow.addBatch(result.map((p) => p.index));
        }

        const output = buildOutput(result, shapes, tableResult);
        return {
          content: [{ type: "text" as const, text: output }],
        };
      } catch (err) {
        return {
          content: [{ type: "text" as const, text: `Error reading pages: ${err}` }],
          isError: true,
        };
      }
    }
  );
}
