"""ReadPage tool — read document pages as an XML-like tree."""

from __future__ import annotations

import html as html_mod
from dataclasses import dataclass

from mcp.server.fastmcp import FastMCP

from ..documents import document_manager

# Word constants
WD_ACTIVE_END_PAGE_NUMBER = 3
WD_HEADING_LEVEL_1 = 1
WD_HEADING_LEVEL_9 = 9
WD_INLINE_SHAPE_PICTURE = 3
WD_INLINE_SHAPE_LINKED_PICTURE = 4
WD_INLINE_SHAPE_LINKED_OLE_OBJECT = 1
WD_INLINE_SHAPE_EMBEDDED_OLE_OBJECT = 2
WD_INLINE_SHAPE_HORIZONTAL_LINE = 7


@dataclass
class ParagraphInfo:
    index: int
    page: int
    text: str
    outline_level: int


@dataclass
class InlineShapeInfo:
    index: int
    page: int
    type: int
    width: float
    height: float
    alt_text: str


@dataclass
class TableInfo:
    index: int
    page: int
    rows: int
    cols: int
    html: str


def inline_shape_type_name(type_val: int) -> str:
    return {
        WD_INLINE_SHAPE_EMBEDDED_OLE_OBJECT: "ole-embedded",
        WD_INLINE_SHAPE_LINKED_OLE_OBJECT: "ole-linked",
        WD_INLINE_SHAPE_PICTURE: "picture",
        WD_INLINE_SHAPE_LINKED_PICTURE: "picture-linked",
        WD_INLINE_SHAPE_HORIZONTAL_LINE: "horizontal-line",
    }.get(type_val, f"unknown-{type_val}")


def render_table(table, index: int) -> TableInfo:
    rows = table.Rows.Count
    cols = table.Columns.Count
    page = table.Range.Information(WD_ACTIVE_END_PAGE_NUMBER)

    lines: list[str] = []
    lines.append(f'<table index="{index}" rows="{rows}" cols="{cols}">')

    for r in range(1, rows + 1):
        lines.append("  <tr>")
        for c in range(1, cols + 1):
            cell_text = ""
            try:
                cell_text = table.Cell(r, c).Range.Text or ""
            except Exception:
                pass  # merged cells may throw
            cell_text = cell_text.replace("\r\x07", "").strip()
            lines.append(f"    <td>{html_mod.escape(cell_text)}</td>")
        lines.append("  </tr>")

    lines.append("</table>")
    return TableInfo(index=index, page=page, rows=rows, cols=cols, html="\n".join(lines))


def build_output(
    paragraphs: list[ParagraphInfo],
    shapes: list[InlineShapeInfo],
    tables: list[TableInfo],
) -> str:
    lines: list[str] = ["<document>"]

    # Group by page
    page_paras: dict[int, list[ParagraphInfo]] = {}
    for p in paragraphs:
        page_paras.setdefault(p.page, []).append(p)

    page_shapes: dict[int, list[InlineShapeInfo]] = {}
    for s in shapes:
        page_shapes.setdefault(s.page, []).append(s)

    page_tables: dict[int, list[TableInfo]] = {}
    for t in tables:
        page_tables.setdefault(t.page, []).append(t)

    all_pages = sorted(set(page_paras) | set(page_shapes) | set(page_tables))

    indent = "  "
    stack: list[int] = []

    def close_to_level(target_level: int) -> None:
        nonlocal indent
        while stack and stack[-1] >= target_level:
            stack.pop()
            indent = "  " * (len(stack) + 1)
            lines.append(f"{indent}</heading>")

    for page in all_pages:
        lines.append(f'  <page number="{page}">')
        indent = "    "
        stack.clear()

        # Inline shapes
        for shape in page_shapes.get(page, []):
            alt = f' alt="{html_mod.escape(shape.alt_text)}"' if shape.alt_text else ""
            lines.append(
                f'{indent}<inlineshape index="{shape.index}" '
                f'type="{inline_shape_type_name(shape.type)}" '
                f'width="{round(shape.width)}" height="{round(shape.height)}"{alt}/>'
            )

        # Paragraphs
        for para in page_paras.get(page, []):
            level = para.outline_level
            text = html_mod.escape(para.text.strip())

            close_to_level(level)

            if WD_HEADING_LEVEL_1 <= level <= WD_HEADING_LEVEL_9:
                lines.append(f'{indent}<heading index="{para.index}" level="{level}">{text}')
                stack.append(level)
                indent = "  " * (len(stack) + 2)
            else:
                lines.append(f'{indent}<para index="{para.index}">{text}</para>')

        # Tables
        for table in page_tables.get(page, []):
            close_to_level(0)
            for tl in table.html.split("\n"):
                lines.append(f"{indent}{tl}")

        close_to_level(0)
        lines.append("  </page>")

    lines.append("</document>")
    return "\n".join(lines)


def register(mcp: FastMCP, _workspace: str) -> None:
    @mcp.tool()
    def read_page(document: str, from_page: int, to_page: int) -> str:
        """Read document pages as an XML-like tree with paragraphs, inline shapes, and tables.

        Args:
            document: Document ID (from OpenDocument).
            from_page: Start page number (inclusive), starting from 1.
            to_page: End page number (inclusive), starting from 1.
        """
        doc = document_manager.get(document)
        if not doc:
            return f'Error: document "{document}" not found. Use OpenDocument first.'

        if from_page > to_page:
            return "Error: from_page must be <= to_page"

        # Freeze screen to avoid flickering
        app = doc.Application
        prev_screen_updating = app.ScreenUpdating
        app.ScreenUpdating = False

        try:
            # Paragraphs
            paragraphs = doc.Paragraphs
            para_count = paragraphs.Count
            result: list[ParagraphInfo] = []

            for i in range(1, para_count + 1):
                para = paragraphs.Item(i)
                rng = para.Range
                page = rng.Information(WD_ACTIVE_END_PAGE_NUMBER)

                if page < from_page:
                    continue
                if page > to_page:
                    break

                text = rng.Text or ""
                if not text.strip():
                    continue

                result.append(ParagraphInfo(
                    index=i, page=page, text=text, outline_level=para.OutlineLevel
                ))

            # Inline shapes
            inline_shapes = doc.InlineShapes
            shape_count = inline_shapes.Count
            shapes: list[InlineShapeInfo] = []

            for i in range(1, shape_count + 1):
                shape = inline_shapes.Item(i)
                page = shape.Range.Information(WD_ACTIVE_END_PAGE_NUMBER)

                if page < from_page:
                    continue
                if page > to_page:
                    break

                shapes.append(InlineShapeInfo(
                    index=i, page=page, type=shape.Type,
                    width=shape.Width, height=shape.Height,
                    alt_text=shape.AlternativeText or "",
                ))

            # Tables
            tables = doc.Tables
            table_count = tables.Count
            table_result: list[TableInfo] = []

            for i in range(1, table_count + 1):
                table = tables.Item(i)
                page = table.Range.Information(WD_ACTIVE_END_PAGE_NUMBER)

                if page < from_page:
                    continue
                if page > to_page:
                    break

                table_result.append(render_table(table, i))

            if not result and not shapes and not table_result:
                return f"No content found on pages {from_page}-{to_page}"

            # Update read window
            read_window = document_manager.get_read_window(document)
            if read_window:
                read_window.add_batch([p.index for p in result])

            return build_output(result, shapes, table_result)

        except Exception as err:
            return f"Error reading pages: {err}"

        finally:
            app.ScreenUpdating = prev_screen_updating
