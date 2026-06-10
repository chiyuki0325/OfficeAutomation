"""ReadPage tool — read document pages via OpenXML (COM interop + MCP registration)."""

from __future__ import annotations

from mcp.server.fastmcp import FastMCP

from ..documents import document_manager
from ..xml import (
    StyleRegistry,
    _resolve_media_parts,
    build_output,
    parse_flat_opc,
    parse_paragraph,
    parse_table,
    resolve_heading_levels,
    resolve_hyperlinks,
)
from ..xml.constants import NS
from ..xml.types import ParagraphInfo, TableInfo

# Inline shapes registry: {doc_id: {rId: (content_type, data)}}
_inline_shapes: dict[str, dict[str, tuple[str, bytes]]] = {}

# Word COM constants
WD_ACTIVE_END_PAGE_NUMBER = 3


# ---------------------------------------------------------------------------
# Page boundary detection via COM
# ---------------------------------------------------------------------------


def find_page_boundaries(
    doc, from_page: int, to_page: int
) -> list[tuple[int, int, int, int]]:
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
                pages.append(
                    (current_page, current_start, current_end, current_para_start)
                )
            current_page = page
            current_start = rng.Start
            current_para_start = i
        current_end = rng.End

    if current_page >= from_page:
        pages.append(
            (current_page, current_start, current_end, current_para_start)
        )

    return pages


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
            raise ValueError(
                f'Image "{rid}" not found for document "{document}". '
                "Run read_page first."
            )
        _content_type, data = doc_shapes[rid]
        return data

    @mcp.tool()
    def read_page(document: str, from_page: int, to_page: int) -> str:
        """Read document pages as an XML-like tree with paragraphs and tables.

        The <style> classes in the output (for example c1, c2) are generated
        pseudo-classes for compactly describing repeated run formatting. They
        are not Word style names and must not be passed to Word as document
        styles.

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
            style_registry = StyleRegistry()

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
                heading_levels = (
                    resolve_heading_levels(styles_el) if styles_el else {}
                )

                hyperlinks = resolve_hyperlinks(opc.xml_parts)

                media_map = _resolve_media_parts(opc)  # rId -> part_name

                # Register images into the inline shapes cache
                for rid, part_name in media_map.items():
                    if (
                        rid not in _inline_shapes[document]
                        and part_name in opc.binary_parts
                    ):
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
                    tag = (
                        child.tag.split("}")[-1]
                        if "}" in child.tag
                        else child.tag
                    )

                    if tag == "p":
                        para_idx += 1
                        parsed = parse_paragraph(
                            child,
                            para_idx,
                            page_num,
                            heading_levels,
                            hyperlinks,
                            style_registry,
                        )
                        if parsed:
                            paragraphs.append(parsed)

                    elif tag == "tbl":
                        tbl_idx += 1
                        table, para_idx = parse_table(
                            child,
                            tbl_idx,
                            page_num,
                            heading_levels,
                            hyperlinks,
                            style_registry,
                            para_idx + 1,
                        )
                        tables.append(table)

                all_pages.append((page_num, paragraphs, tables))

            # Step 3: Build output (with document ID for img src resolution)
            return build_output(all_pages, style_registry, document=document)

        except Exception as err:
            import traceback

            return f"Error reading pages: {err}\n{traceback.format_exc()}"

    @mcp.tool()
    def export_open_xml(document: str, from_page: int, to_page: int) -> str:
        """Export pages as raw OpenXML (Flat OPC) for format inspection.

        Args:
            document: Document ID (from OpenDocument).
            from_page: Start page number (inclusive), starting from 1.
            to_page: End page number (inclusive), starting from 1.

        Returns the WordOpenXML string of the specified page range.
        """
        doc = document_manager.get(document)
        if not doc:
            return f'Error: document "{document}" not found. Use OpenDocument first.'

        if from_page > to_page:
            return "Error: from_page must be <= to_page"

        try:
            # Find character boundaries for the target page range
            paragraphs = doc.Paragraphs
            para_count = paragraphs.Count
            range_start = -1
            range_end = -1

            for i in range(1, para_count + 1):
                rng = paragraphs.Item(i).Range
                page = rng.Information(WD_ACTIVE_END_PAGE_NUMBER)

                if page < from_page:
                    continue
                if page > to_page:
                    break

                if range_start == -1:
                    range_start = rng.Start
                range_end = rng.End

            if range_start == -1:
                return f"No content found on pages {from_page}-{to_page}"

            # Create a range covering the page span and export its OpenXML
            page_range = doc.Range(range_start, range_end)
            return page_range.WordOpenXML

        except Exception as err:
            import traceback

            return f"Error exporting OpenXML: {err}\n{traceback.format_exc()}"
