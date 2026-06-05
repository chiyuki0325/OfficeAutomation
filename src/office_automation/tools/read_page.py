"""ReadPage tool — read document pages via OpenXML."""

from __future__ import annotations

import base64
import html as html_mod
import xml.etree.ElementTree as ET
from collections import Counter
from dataclasses import dataclass, field

from mcp.server.fastmcp import FastMCP

from ..documents import document_manager

# Inline shapes registry: {doc_id: {rId: (content_type, data)}}
_inline_shapes: dict[str, dict[str, tuple[str, bytes]]] = {}

# Word COM constants
WD_ACTIVE_END_PAGE_NUMBER = 3

# OpenXML namespaces
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pkg": "http://schemas.microsoft.com/office/2006/xmlPackage",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "v": "urn:schemas-microsoft-com:vml",
}


# ---------------------------------------------------------------------------
# Data structures
# ---------------------------------------------------------------------------

@dataclass
class RunInfo:
    text: str
    bold: bool = False
    italic: bool = False
    underline: bool = False
    subscript: bool = False
    superscript: bool = False
    color: str = ""


@dataclass
class ParagraphInfo:
    index: int
    page: int
    runs: list[RunInfo]
    outline_level: int  # -1 = body text, 0-8 = heading 1-9
    align: str = ""
    hyperlinks: dict[int, str] = field(default_factory=dict)  # run_index -> url
    inline_shapes: list[InlineShapeInfo] = field(default_factory=list)


@dataclass
class TableInfo:
    index: int
    page: int
    rows: int
    cols: int
    cells: list[list[str]]  # cells[row][col]


@dataclass
class InlineShapeInfo:
    """An inline image within a paragraph run."""
    run_index: int  # index within paragraph's run list
    rid: str
    width: int = 0
    height: int = 0


# ---------------------------------------------------------------------------
# Flat OPC parsing helpers
# ---------------------------------------------------------------------------

@dataclass
class FlatOpc:
    """Parsed Flat OPC package."""
    xml_parts: dict[str, ET.Element] = field(default_factory=dict)
    binary_parts: dict[str, tuple[str, bytes]] = field(default_factory=dict)  # name -> (content_type, data)


def parse_flat_opc(xml_str: str) -> FlatOpc:
    """Parse Flat OPC XML into XML parts and binary parts."""
    root = ET.fromstring(xml_str)
    result = FlatOpc()
    pkg_ns = NS["pkg"]
    for part_el in root.findall("pkg:part", NS):
        name = part_el.get(f"{{{pkg_ns}}}name", "")
        content_type = part_el.get(f"{{{pkg_ns}}}contentType", "")

        xml_data = part_el.find("pkg:xmlData", NS)
        if xml_data is not None:
            child = xml_data[0]
            result.xml_parts[name] = child
        else:
            bin_data = part_el.find("pkg:binaryData", NS)
            if bin_data is not None and bin_data.text:
                result.binary_parts[name] = (content_type, base64.b64decode(bin_data.text))
    return result


def resolve_heading_levels(styles_el: ET.Element) -> dict[str, int]:
    """Build styleId -> outlineLevel mapping from styles.xml.

    Returns dict where value is 0-based (0 = heading 1, 8 = heading 9).
    Body text styles are not included.
    """
    result: dict[str, int] = {}
    for style in styles_el.findall("w:style", NS):
        style_id = style.get(f"{{{NS['w']}}}styleId", "")
        ppr = style.find("w:pPr", NS)
        if ppr is not None:
            ol = ppr.find("w:outlineLvl", NS)
            if ol is not None:
                val = ol.get(f"{{{NS['w']}}}val")
                if val is not None:
                    result[style_id] = int(val)
    return result


def resolve_hyperlinks(parts: dict[str, ET.Element]) -> dict[str, str]:
    """Build rId -> URL mapping from document.xml.rels."""
    rels_el = parts.get("/word/_rels/document.xml.rels")
    if rels_el is None:
        return {}
    result: dict[str, str] = {}
    for rel in rels_el.findall("Relationship", NS["rel"]):
        rid = rel.get("Id", "")
        target = rel.get("Target", "")
        rel_type = rel.get("Type", "")
        if "hyperlink" in rel_type and target:
            result[rid] = target
    return result


# ---------------------------------------------------------------------------
# Run rendering
# ---------------------------------------------------------------------------

def color_to_hex(val: str) -> str:
    """Convert OpenXML hex color (RRGGBB) to #RRGGBB."""
    if not val or val == "auto":
        return ""
    return f"#{val}"


def render_run_text(text: str, run: RunInfo) -> str:
    """Wrap run text in inline formatting tags."""
    escaped = html_mod.escape(text)
    if run.color:
        escaped = f'<color="{run.color}">{escaped}</color>'
    if run.superscript:
        escaped = f"<sup>{escaped}</sup>"
    if run.subscript:
        escaped = f"<sub>{escaped}</sub>"
    if run.underline:
        escaped = f"<u>{escaped}</u>"
    if run.italic:
        escaped = f"<i>{escaped}</i>"
    if run.bold:
        escaped = f"<b>{escaped}</b>"
    return escaped


# ---------------------------------------------------------------------------
# Paragraph parsing from OpenXML
# ---------------------------------------------------------------------------

def _get_text(rpr: ET.Element | None, tag: str) -> str | None:
    """Get text content of a child element under rPr."""
    if rpr is None:
        return None
    el = rpr.find(f"w:{tag}", NS)
    if el is not None:
        return el.get(f"{{{NS['w']}}}val")
    return None


def _get_bool(rpr: ET.Element | None, tag: str) -> bool:
    """Get boolean value of a child element under rPr."""
    if rpr is None:
        return False
    el = rpr.find(f"w:{tag}", NS)
    if el is not None:
        val = el.get(f"{{{NS['w']}}}val", "true")
        return val.lower() != "false"
    return False


def _extract_image_from_run(r_el: ET.Element) -> InlineShapeInfo | None:
    """Extract inline image info from a w:r element (w:drawing or w:pict)."""
    # DrawingML (modern)
    drawing = r_el.find("w:drawing", NS)
    if drawing is not None:
        # Try wp:inline first, then wp:anchor
        for wp_tag in ("wp:inline", "wp:anchor"):
            wp = drawing.find(wp_tag, NS)
            if wp is not None:
                # Get extent (size in EMU)
                extent = wp.find("wp:extent", NS)
                width = int(extent.get("cx", "0")) // 914400 if extent is not None else 0
                height = int(extent.get("cy", "0")) // 914400 if extent is not None else 0

                # Get rId from a:blip
                blip = wp.find(".//a:blip", NS)
                if blip is not None:
                    rid = blip.get(f"{{{NS['r']}}}embed", "")
                    if rid:
                        return InlineShapeInfo(run_index=-1, rid=rid, width=width, height=height)

    # VML (legacy)
    pict = r_el.find("w:pict", NS)
    if pict is not None:
        imagedata = pict.find(".//v:imagedata", NS)
        if imagedata is not None:
            rid = imagedata.get(f"{{{NS['r']}}}id", "")
            if rid:
                return InlineShapeInfo(run_index=-1, rid=rid)

    return None


def _resolve_media_parts(parts: FlatOpc) -> dict[str, str]:
    """Build rId -> media part name mapping from rels."""
    rels_el = parts.xml_parts.get("/word/_rels/document.xml.rels")
    if rels_el is None:
        return {}
    result: dict[str, str] = {}
    for rel in rels_el.findall("Relationship", NS["rel"]):
        rid = rel.get("Id", "")
        target = rel.get("Target", "")
        rel_type = rel.get("Type", "")
        if "image" in rel_type and target:
            # Target is relative like "media/image1.png"
            part_name = f"/word/{target}" if not target.startswith("/") else target
            result[rid] = part_name
    return result


def parse_paragraph(
    p_el: ET.Element,
    para_index: int,
    page: int,
    heading_levels: dict[str, int],
    hyperlinks: dict[str, str],
) -> ParagraphInfo | None:
    """Parse a w:p element into ParagraphInfo."""
    ppr = p_el.find("w:pPr", NS)

    # Determine outline level
    outline_level = -1  # body text
    if ppr is not None:
        # Check direct outline level
        ol = ppr.find("w:outlineLvl", NS)
        if ol is not None:
            val = ol.get(f"{{{NS['w']}}}val")
            if val is not None:
                outline_level = int(val)
        else:
            # Check via style
            pstyle = ppr.find("w:pStyle", NS)
            if pstyle is not None:
                style_id = pstyle.get(f"{{{NS['w']}}}val", "")
                outline_level = heading_levels.get(style_id, -1)

    # Determine alignment
    align = ""
    if ppr is not None:
        jc = ppr.find("w:jc", NS)
        if jc is not None:
            val = jc.get(f"{{{NS['w']}}}val", "")
            align = val  # "left", "center", "right", "both"

    # Collect paragraph-level rPr for default formatting
    para_rpr = None
    if ppr is not None:
        para_rpr = ppr.find("w:rPr", NS)

    # Parse runs and hyperlinks
    runs: list[RunInfo] = []
    para_hyperlinks: dict[int, str] = {}  # run_index -> url
    para_shapes: list[InlineShapeInfo] = []

    for child in p_el:
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag

        if tag == "r":
            # Check for inline image first
            shape = _extract_image_from_run(child)
            if shape is not None:
                shape.run_index = len(runs)
                para_shapes.append(shape)
                # Still parse text if present (rare but possible)
                run = _parse_run(child, para_rpr)
                if run.text:
                    runs.append(run)
            else:
                run = _parse_run(child, para_rpr)
                if run.text:
                    runs.append(run)

        elif tag == "hyperlink":
            # hyperlink contains runs; resolve rId to URL
            rid_el = child.get(f"{{{NS['r']}}}id", "")
            url = hyperlinks.get(rid_el, "")
            for r_el in child.findall("w:r", NS):
                shape = _extract_image_from_run(r_el)
                if shape is not None:
                    shape.run_index = len(runs)
                    para_shapes.append(shape)
                run = _parse_run(r_el, para_rpr)
                if run.text:
                    idx = len(runs)
                    runs.append(run)
                    if url:
                        para_hyperlinks[idx] = url

    if not runs and not para_shapes:
        return None

    return ParagraphInfo(
        index=para_index,
        page=page,
        runs=runs,
        outline_level=outline_level,
        align=align,
        hyperlinks=para_hyperlinks,
        inline_shapes=para_shapes,
    )


def _parse_run(r_el: ET.Element, para_rpr: ET.Element | None) -> RunInfo:
    """Parse a w:r element into RunInfo."""
    rpr = r_el.find("w:rPr", NS)

    # Merge: run-level rPr overrides paragraph-level rPr
    def _bool(tag: str) -> bool:
        if rpr is not None and rpr.find(f"w:{tag}", NS) is not None:
            return _get_bool(rpr, tag)
        return _get_bool(para_rpr, tag)

    def _text(tag: str) -> str | None:
        if rpr is not None:
            v = _get_text(rpr, tag)
            if v is not None:
                return v
        return _get_text(para_rpr, tag)

    # Color
    color_val = _text("color") or ""

    # Subscript/superscript
    vert_align = _text("vertAlign") or ""
    subscript = vert_align == "subscript"
    superscript = vert_align == "superscript"

    # Collect text content
    text_parts: list[str] = []
    for t_el in r_el.findall("w:t", NS):
        if t_el.text:
            text_parts.append(t_el.text)
    text = "".join(text_parts)

    return RunInfo(
        text=text,
        bold=_bool("b"),
        italic=_bool("i"),
        underline=_bool("u"),
        subscript=subscript,
        superscript=superscript,
        color=color_to_hex(color_val),
    )


# ---------------------------------------------------------------------------
# Table parsing from OpenXML
# ---------------------------------------------------------------------------

def parse_table(
    tbl_el: ET.Element,
    table_index: int,
    page: int,
) -> TableInfo:
    """Parse a w:tbl element into TableInfo."""
    rows_el = tbl_el.findall("w:tr", NS)
    cells: list[list[str]] = []
    for tr in rows_el:
        row_cells: list[str] = []
        for tc in tr.findall("w:tc", NS):
            # Collect all text in the cell
            cell_text_parts: list[str] = []
            for p in tc.findall(".//w:p", NS):
                for r in p.findall(".//w:r", NS):
                    for t in r.findall("w:t", NS):
                        if t.text:
                            cell_text_parts.append(t.text)
                cell_text_parts.append(" ")  # separate paragraphs
            cell_text = "".join(cell_text_parts).strip()
            row_cells.append(cell_text)
        cells.append(row_cells)

    max_cols = max((len(r) for r in cells), default=0)
    return TableInfo(
        index=table_index,
        page=page,
        rows=len(cells),
        cols=max_cols,
        cells=cells,
    )


# ---------------------------------------------------------------------------
# Page boundary detection via COM
# ---------------------------------------------------------------------------

def find_page_boundaries(doc, from_page: int, to_page: int) -> list[tuple[int, int, int, int]]:
    """Find (page, char_start, char_end, start_para_index) for each target page.

    Iterates paragraphs and probes page numbers via COM.
    start_para_index is the 1-based index of the first paragraph on that page.
    """
    paragraphs = doc.Paragraphs
    para_count = paragraphs.Count

    pages: list[tuple[int, int, int, int]] = []
    current_page = -1
    current_start = -1
    current_end = -1
    current_para_start = -1

    for i in range(1, para_count + 1):
        rng = paragraphs.Item(i).Range
        page = rng.Information(WD_ACTIVE_END_PAGE_NUMBER)

        if page < from_page:
            continue
        if page > to_page:
            break

        if page != current_page:
            if current_page >= from_page:
                pages.append((current_page, current_start, current_end, current_para_start))
            current_page = page
            current_start = rng.Start
            current_para_start = i
        current_end = rng.End

    if current_page >= from_page:
        pages.append((current_page, current_start, current_end, current_para_start))

    return pages


# ---------------------------------------------------------------------------
# Output rendering
# ---------------------------------------------------------------------------

def render_paragraph_html(para: ParagraphInfo) -> str:
    """Render paragraph runs with inline formatting, hyperlinks, and images."""
    # Build run_index -> shapes mapping
    shapes_by_run: dict[int, list[InlineShapeInfo]] = {}
    for shape in para.inline_shapes:
        shapes_by_run.setdefault(shape.run_index, []).append(shape)

    parts: list[str] = []
    max_idx = max(len(para.runs), *(s.run_index + 1 for s in para.inline_shapes) if para.inline_shapes else [0])

    for i in range(max_idx):
        # Emit images at this position
        for shape in shapes_by_run.get(i, []):
            attrs = f'rid="{shape.rid}"'
            if shape.width:
                attrs += f' width="{shape.width}"'
            if shape.height:
                attrs += f' height="{shape.height}"'
            parts.append(f"<img {attrs}/>")

        # Emit run text if present
        if i < len(para.runs):
            run = para.runs[i]
            rendered = render_run_text(run.text, run)
            if i in para.hyperlinks:
                href = html_mod.escape(para.hyperlinks[i])
                rendered = f'<a href="{href}">{rendered}</a>'
            parts.append(rendered)

    # Trailing images after last run
    for shape in shapes_by_run.get(max_idx, []):
        attrs = f'rid="{shape.rid}"'
        if shape.width:
            attrs += f' width="{shape.width}"'
        if shape.height:
            attrs += f' height="{shape.height}"'
        parts.append(f"<img {attrs}/>")

    return "".join(parts)


def build_output(
    pages: list[tuple[int, list[ParagraphInfo], list[TableInfo]]],
) -> str:
    """Build the final XML-like output from parsed page data."""
    lines: list[str] = ["<document>"]

    indent = "  "
    stack: list[int] = []

    def close_to_level(target_level: int) -> None:
        nonlocal indent
        while stack and stack[-1] >= target_level:
            stack.pop()
            indent = "  " * (len(stack) + 1)
            lines.append(f"{indent}</heading>")

    for page_num, paragraphs, tables in pages:
        if not paragraphs and not tables:
            continue

        # Majority alignment for this page
        align_counts = Counter(p.align for p in paragraphs if p.align)
        page_align = align_counts.most_common(1)[0][0] if align_counts else ""
        align_attr = f' align="{page_align}"' if page_align else ""
        lines.append(f'  <page number="{page_num}"{align_attr}>')
        indent = "    "
        stack.clear()

        # Paragraphs
        for para in paragraphs:
            level = para.outline_level
            text = render_paragraph_html(para).strip()
            if not text:
                continue

            align_attr = ""
            if para.align and para.align != page_align:
                align_attr = f' align="{para.align}"'

            close_to_level(level)

            if 0 <= level <= 8:
                display_level = level + 1  # 0-based to 1-based
                lines.append(
                    f'{indent}<heading index="{para.index}" '
                    f'level="{display_level}"{align_attr}>{text}'
                )
                stack.append(level)
                indent = "  " * (len(stack) + 2)
            else:
                lines.append(
                    f'{indent}<para index="{para.index}"{align_attr}>{text}</para>'
                )

        # Tables
        for table in tables:
            close_to_level(0)
            lines.append(
                f'{indent}<table index="{table.index}" '
                f'rows="{table.rows}" cols="{table.cols}">'
            )
            for row in table.cells:
                lines.append(f"{indent}  <tr>")
                for cell in row:
                    lines.append(f"{indent}    <td>{html_mod.escape(cell)}</td>")
                lines.append(f"{indent}  </tr>")
            lines.append(f"{indent}</table>")

        close_to_level(0)
        lines.append("  </page>")

    lines.append("</document>")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Tool registration
# ---------------------------------------------------------------------------

def register(mcp: FastMCP, _workspace: str) -> None:
    @mcp.resource("inline-shape://{document}/{rid}", mime_type="image/png")
    def inline_shape(document: str, rid: str) -> bytes:
        """Get an inline shape (image) by its rId from the read_page cache.

        Args:
            document: Document ID (from OpenDocument).
            rid: Relationship ID of the image (e.g. "rId7").
        """
        doc_shapes = _inline_shapes.get(document)
        if not doc_shapes or rid not in doc_shapes:
            raise ValueError(f'Image "{rid}" not found for document "{document}". Run read_page first.')
        _content_type, data = doc_shapes[rid]
        return data

    @mcp.tool()
    def read_page(document: str, from_page: int, to_page: int) -> str:
        """Read document pages as an XML-like tree with paragraphs and tables.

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

        try:
            # Step 1: Find page boundaries via COM
            page_boundaries = find_page_boundaries(doc, from_page, to_page)
            if not page_boundaries:
                return f"No content found on pages {from_page}-{to_page}"

            # Step 2: Export OpenXML per page and parse
            all_pages: list[tuple[int, list[ParagraphInfo], list[TableInfo]]] = []

            # Ensure registry slot for this document
            if document not in _inline_shapes:
                _inline_shapes[document] = {}

            for page_num, char_start, char_end, start_para_idx in page_boundaries:
                page_range = doc.Range(char_start, char_end)
                xml_str = page_range.WordOpenXML

                # Parse Flat OPC
                opc = parse_flat_opc(xml_str)

                # Resolve style/hyperlink/media maps
                styles_el = opc.xml_parts.get("/word/styles.xml")
                heading_levels = resolve_heading_levels(styles_el) if styles_el else {}

                hyperlinks = resolve_hyperlinks(opc.xml_parts)

                media_map = _resolve_media_parts(opc)  # rId -> part_name

                # Register images into the inline shapes cache
                for rid, part_name in media_map.items():
                    if rid not in _inline_shapes[document] and part_name in opc.binary_parts:
                        content_type, data = opc.binary_parts[part_name]
                        _inline_shapes[document][rid] = (content_type, data)

                # Parse document body
                doc_el = opc.xml_parts.get("/word/document.xml")
                if doc_el is None:
                    continue

                body = doc_el.find("w:body", NS)
                if body is None:
                    continue

                paragraphs: list[ParagraphInfo] = []
                tables: list[TableInfo] = []
                para_idx = start_para_idx - 1  # will increment before use
                tbl_idx = 0

                for child in body:
                    tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag

                    if tag == "p":
                        para_idx += 1
                        parsed = parse_paragraph(
                            child, para_idx, page_num, heading_levels, hyperlinks,
                        )
                        if parsed:
                            paragraphs.append(parsed)

                    elif tag == "tbl":
                        tbl_idx += 1
                        tables.append(parse_table(child, tbl_idx, page_num))

                all_pages.append((page_num, paragraphs, tables))

            if not all(pars for _, pars, _ in all_pages) and not all(tbls for _, _, tbls in all_pages):
                return f"No content found on pages {from_page}-{to_page}"

            # Step 3: Build output
            return build_output(all_pages)

        except Exception as err:
            import traceback
            return f"Error reading pages: {err}\n{traceback.format_exc()}"
