"""ReadPage tool — read document pages as an XML-like tree."""

from __future__ import annotations

import html as html_mod
from collections import Counter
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

WD_COLOR_AUTOMATIC = 0
WD_ALIGN_PARAGRAPH_LEFT = 0
WD_ALIGN_PARAGRAPH_CENTER = 1
WD_ALIGN_PARAGRAPH_RIGHT = 2
WD_ALIGN_PARAGRAPH_JUSTIFY = 3

_ALIGN_NAMES = {
    WD_ALIGN_PARAGRAPH_LEFT: "left",
    WD_ALIGN_PARAGRAPH_CENTER: "center",
    WD_ALIGN_PARAGRAPH_RIGHT: "right",
    WD_ALIGN_PARAGRAPH_JUSTIFY: "justify",
}


@dataclass
class ParagraphInfo:
    index: int
    page: int
    text: str
    outline_level: int
    align: str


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


def color_to_hex(val: int) -> str:
    """Convert Word BGR color int to #RRGGBB hex string."""
    r = val & 0xFF
    g = (val >> 8) & 0xFF
    b = (val >> 16) & 0xFF
    return f"#{r:02X}{g:02X}{b:02X}"


def render_run_text(
    text: str,
    bold: bool,
    italic: bool,
    underline: bool,
    subscript: bool,
    superscript: bool,
    color: str = "",
) -> str:
    """Wrap run text in inline formatting tags."""
    escaped = html_mod.escape(text)
    if color:
        escaped = f'<color="{color}">{escaped}</color>'
    if superscript:
        escaped = f"<sup>{escaped}</sup>"
    if subscript:
        escaped = f"<sub>{escaped}</sub>"
    if underline:
        escaped = f"<u>{escaped}</u>"
    if italic:
        escaped = f"<i>{escaped}</i>"
    if bold:
        escaped = f"<b>{escaped}</b>"
    return escaped


def render_paragraph(para) -> str:
    """Render a paragraph's runs with inline formatting tags (<b>, <i>, <u>, <a>)."""
    rng = para.Range
    runs = rng.Runs
    run_count = runs.Count

    if run_count <= 1:
        # Single run — just check formatting on the whole range
        text = (rng.Text or "").replace("\r", "").replace("\x07", "")
        if not text:
            return ""
        font = rng.Font
        bold = bool(font.Bold)
        italic = bool(font.Italic)
        underline = bool(font.Underline)
        subscript = bool(font.Subscript)
        superscript = bool(font.Superscript)
        color_val = int(font.Color)
        color = color_to_hex(color_val) if color_val != WD_COLOR_AUTOMATIC else ""
        # Check hyperlink on the paragraph range
        hyperlinks = rng.Hyperlinks
        result = render_run_text(text, bold, italic, underline, subscript, superscript, color)
        if hyperlinks.Count >= 1:
            href = hyperlinks.Item(1).Address or ""
            if href:
                result = f'<a href="{html_mod.escape(href)}">{result}</a>'
        return result

    # Multi-run: collect hyperlink spans {start, end, href}
    hyperlinks = rng.Hyperlinks
    hl_spans: list[tuple[int, int, str]] = []
    for hi in range(1, hyperlinks.Count + 1):
        hl = hyperlinks.Item(hi)
        href = hl.Address or ""
        if href:
            hl_spans.append((hl.Range.Start, hl.Range.End, href))
    hl_spans.sort(key=lambda s: s[0])

    parts: list[str] = []
    for ri in range(1, run_count + 1):
        run = runs.Item(ri)
        run_rng = run.Range
        text = (run_rng.Text or "").replace("\r", "").replace("\x07", "")
        if not text:
            continue
        font = run_rng.Font
        color_val = int(font.Color)
        color = color_to_hex(color_val) if color_val != WD_COLOR_AUTOMATIC else ""
        rendered = render_run_text(
            text,
            bold=bool(font.Bold),
            italic=bool(font.Italic),
            underline=bool(font.Underline),
            subscript=bool(font.Subscript),
            superscript=bool(font.Superscript),
            color=color,
        )
        # Wrap with hyperlink if this run falls within a link span
        for start, end, href in hl_spans:
            if run_rng.Start >= start and run_rng.End <= end:
                rendered = f'<a href="{html_mod.escape(href)}">{rendered}</a>'
                break
        parts.append(rendered)

    return "".join(parts)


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
        page_paras_list = page_paras.get(page, [])
        # Determine majority alignment for this page
        align_counts = Counter(p.align for p in page_paras_list if p.align)
        page_align = align_counts.most_common(1)[0][0] if align_counts else ""
        align_attr = f' align="{page_align}"' if page_align else ""
        lines.append(f'  <page number="{page}"{align_attr}>')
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
        for para in page_paras_list:
            level = para.outline_level
            # text already contains escaped content + inline tags from render_paragraph
            text = para.text.strip()
            # Only emit align when it differs from the page majority
            align_attr = ""
            if para.align and para.align != page_align:
                align_attr = f' align="{para.align}"'

            close_to_level(level)

            if WD_HEADING_LEVEL_1 <= level <= WD_HEADING_LEVEL_9:
                lines.append(f'{indent}<heading index="{para.index}" level="{level}"{align_attr}>{text}')
                stack.append(level)
                indent = "  " * (len(stack) + 2)
            else:
                lines.append(f'{indent}<para index="{para.index}"{align_attr}>{text}</para>')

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
                try:
                    para = paragraphs.Item(i)
                    rng = para.Range
                    page = rng.Information(WD_ACTIVE_END_PAGE_NUMBER)

                    if page < from_page:
                        continue
                    if page > to_page:
                        break

                    try:
                        text = render_paragraph(para)
                    except Exception:
                        # Fallback: plain text for paragraphs with special content (OLE, etc.)
                        text = (para.Range.Text or "").replace("\r", "").replace("\x07", "")
                    if not text.strip():
                        continue

                    align_val = int(para.ParagraphFormat.Alignment)
                    align = _ALIGN_NAMES.get(align_val, "")

                    result.append(ParagraphInfo(
                        index=i, page=page, text=text, outline_level=para.OutlineLevel,
                        align=align,
                    ))
                except Exception:
                    continue  # Skip paragraphs with inaccessible properties

            # Inline shapes
            inline_shapes = doc.InlineShapes
            shape_count = inline_shapes.Count
            shapes: list[InlineShapeInfo] = []

            for i in range(1, shape_count + 1):
                try:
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
                except Exception:
                    continue

            # Tables
            tables = doc.Tables
            table_count = tables.Count
            table_result: list[TableInfo] = []

            for i in range(1, table_count + 1):
                try:
                    table = tables.Item(i)
                    page = table.Range.Information(WD_ACTIVE_END_PAGE_NUMBER)

                    if page < from_page:
                        continue
                    if page > to_page:
                        break

                    table_result.append(render_table(table, i))
                except Exception:
                    continue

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
