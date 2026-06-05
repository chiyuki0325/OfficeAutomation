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
# rPr filtering constants
# ---------------------------------------------------------------------------

# rPr child elements that do NOT affect visual rendering
_NON_RENDERING_RPR_TAGS = frozenset({"rPrChange", "ins", "del", "rStyle"})

# rPr child elements handled as semantic HTML tags (not CSS)
_SEMANTIC_RPR_TAGS = frozenset({"b", "bCs", "i", "iCs", "u", "vertAlign"})

# w:rFonts attributes that do NOT affect visual rendering
_NON_RENDERING_RFONTS_ATTRS = frozenset({"hint"})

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
    style_class: str = ""  # CSS class name; "" = inherits paragraph base


@dataclass
class ParagraphInfo:
    index: int
    page: int
    runs: list[RunInfo]
    outline_level: int  # -1 = body text, 0-8 = heading 1-9
    align: str = ""
    hyperlinks: dict[int, str] = field(default_factory=dict)  # run_index -> url
    inline_shapes: list[InlineShapeInfo] = field(default_factory=list)
    style_class: str = ""  # CSS class for the paragraph's base (majority) style


@dataclass
class CellInfo:
    """A table cell containing parsed paragraphs."""
    paragraphs: list[ParagraphInfo] = field(default_factory=list)


@dataclass
class TableInfo:
    index: int
    page: int
    rows: int
    cols: int
    cells: list[list[CellInfo]]  # cells[row][col]


@dataclass
class InlineShapeInfo:
    """An inline image within a paragraph run."""
    run_index: int  # index within paragraph's run list
    rid: str
    width: int = 0
    height: int = 0


@dataclass
class StyleRegistry:
    """Per-call CSS-like style registry. Deduplicates styles by fingerprint.

    Shared across all pages in a single read_page call — same style on
    different pages gets the same class name.
    """

    _fp_to_class: dict[frozenset, str] = field(default_factory=dict)
    _class_to_props: dict[str, dict[str, str]] = field(default_factory=dict)
    _next: int = 1

    def get_or_create(self, props: dict[str, str]) -> str:
        """Register a style by its properties dict.

        Returns a class name like 'c1', or '' if props is empty.
        """
        if not props:
            return ""
        fp = frozenset(props.items())
        existing = self._fp_to_class.get(fp)
        if existing is not None:
            return existing
        name = f"c{self._next}"
        self._next += 1
        self._fp_to_class[fp] = name
        self._class_to_props[name] = props
        return name

    def render_style_block(self) -> str:
        """Return a '<style>' block string, or '' if no styles registered."""
        if not self._class_to_props:
            return ""
        lines: list[str] = ["  <style>"]
        for name, props in sorted(
            self._class_to_props.items(),
            key=lambda kv: int(kv[0][1:]) if kv[0][1:].isdigit() else 0,
        ):
            css = "; ".join(
                f"{_camel_to_kebab(k)}: {v}"
                for k, v in sorted(props.items())
            )
            lines.append(f"    {name} {{ {css} }}")
        lines.append("  </style>")
        return "\n".join(lines)


# ---------------------------------------------------------------------------
# Property extraction
# ---------------------------------------------------------------------------


def _camel_to_kebab(name: str) -> str:
    """Convert camelCase to kebab-case.

    szCs -> sz-cs, rFonts -> r-fonts, eastAsia -> east-asia.
    Handles compound names with existing hyphens.
    """
    parts = name.split("-")
    converted = []
    for part in parts:
        result: list[str] = []
        for i, c in enumerate(part):
            if c.isupper():
                if i > 0:
                    result.append("-")
                result.append(c.lower())
            else:
                result.append(c)
        converted.append("".join(result))
    return "-".join(converted)


def _extract_rpr_props(rpr: ET.Element | None) -> dict[str, str]:
    """Extract CSS-relevant properties from a w:rPr element.

    Skips non-rendering elements, semantic elements (bold/italic/etc.),
    and non-rendering rFonts attributes (e.g. hint).
    """
    if rpr is None:
        return {}
    props: dict[str, str] = {}
    for child in rpr:
        local_tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if local_tag in _NON_RENDERING_RPR_TAGS or local_tag in _SEMANTIC_RPR_TAGS:
            continue

        if local_tag == "rFonts":
            for k, v in sorted(child.attrib.items()):
                local_attr = k.split("}")[-1] if "}" in k else k
                if local_attr in _NON_RENDERING_RFONTS_ATTRS:
                    continue
                props[f"rFonts-{local_attr}"] = f'"{v}"'
        elif local_tag == "color":
            val = child.get(f"{{{NS['w']}}}val", "")
            hex_color = color_to_hex(val)
            if hex_color:
                props["color"] = hex_color
        else:
            val = child.get(f"{{{NS['w']}}}val")
            if val is not None:
                props[local_tag] = val
            elif child.attrib:
                for k, v in sorted(child.attrib.items()):
                    local_attr = k.split("}")[-1] if "}" in k else k
                    props[f"{local_tag}-{local_attr}"] = v
            # Boolean (no val, no other attrs) → skip (would be semantic or non-rendering)
    return props


def _effective_rpr_props(
    r_el: ET.Element, para_rpr: ET.Element | None
) -> dict[str, str]:
    """Merge run-level rPr properties over paragraph-level rPr defaults."""
    run_rpr = r_el.find("w:rPr", NS)
    run_props = _extract_rpr_props(run_rpr)
    para_props = _extract_rpr_props(para_rpr)
    merged = dict(para_props)
    merged.update(run_props)
    return merged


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
    for rel in rels_el.findall(f"{{{NS['rel']}}}Relationship"):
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
    """Wrap run text in semantic formatting tags."""
    escaped = html_mod.escape(text)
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
    for rel in rels_el.findall(f"{{{NS['rel']}}}Relationship"):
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
    style_registry: StyleRegistry,
) -> ParagraphInfo | None:
    """Parse a w:p element into ParagraphInfo.

    Three-phase parsing:
    1. Collect raw runs with CSS properties and semantic formatting.
    2. Merge consecutive runs with identical (CSS fingerprint, URL, semantics).
    3. Determine majority style class as the paragraph's base.
    """
    ppr = p_el.find("w:pPr", NS)

    # Determine outline level
    outline_level = -1  # body text
    if ppr is not None:
        ol = ppr.find("w:outlineLvl", NS)
        if ol is not None:
            val = ol.get(f"{{{NS['w']}}}val")
            if val is not None:
                outline_level = int(val)
        else:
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
            align = val

    # Collect paragraph-level rPr for default formatting
    para_rpr = None
    if ppr is not None:
        para_rpr = ppr.find("w:rPr", NS)

    # ------------------------------------------------------------------
    # Phase 1 — Collect raw runs
    # ------------------------------------------------------------------
    # Each entry: (RunInfo, css_props_dict, url_or_empty)
    raw_runs: list[tuple[RunInfo, dict[str, str], str]] = []
    para_shapes: list[InlineShapeInfo] = []

    for child in p_el:
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag

        if tag == "r":
            _collect_run(child, para_rpr, "", raw_runs, para_shapes)
        elif tag == "hyperlink":
            rid_el = child.get(f"{{{NS['r']}}}id", "")
            url = hyperlinks.get(rid_el, "")
            for r_el in child.findall("w:r", NS):
                _collect_run(r_el, para_rpr, url, raw_runs, para_shapes)

    if not raw_runs and not para_shapes:
        # Empty paragraph — return with empty runs so build_output emits <br/>
        return ParagraphInfo(
            index=para_index,
            page=page,
            runs=[],
            outline_level=outline_level,
            align=align,
        )

    # ------------------------------------------------------------------
    # Phase 2 — Merge consecutive runs
    # ------------------------------------------------------------------
    merged_runs: list[RunInfo] = []
    merged_hyperlinks: dict[int, str] = {}
    old_to_new: dict[int, int] = {}

    i = 0
    new_idx = 0
    while i < len(raw_runs):
        run_info, props, url = raw_runs[i]
        fp = frozenset(props.items())

        # Collect consecutive runs with identical fingerprint + URL + semantics
        text_parts = [run_info.text]
        j = i + 1
        while j < len(raw_runs):
            rj, pj, uj = raw_runs[j]
            fp_j = frozenset(pj.items())
            if fp_j != fp:
                break
            if uj != url:
                break
            if not _same_semantics(run_info, rj):
                break
            text_parts.append(rj.text)
            j += 1

        # Register style and build merged run
        cls = style_registry.get_or_create(props)
        merged = RunInfo(
            text="".join(text_parts),
            bold=run_info.bold,
            italic=run_info.italic,
            underline=run_info.underline,
            subscript=run_info.subscript,
            superscript=run_info.superscript,
            style_class=cls,
        )
        merged_runs.append(merged)
        if url:
            merged_hyperlinks[new_idx] = url

        # Map old indices to new index
        for k in range(i, j):
            old_to_new[k] = new_idx

        new_idx += 1
        i = j

    # Remap image run_index values
    for shape in para_shapes:
        shape.run_index = old_to_new.get(shape.run_index, 0)

    # ------------------------------------------------------------------
    # Phase 3 — Determine paragraph base class
    # ------------------------------------------------------------------
    para_class = ""
    if merged_runs:
        class_counts = Counter(r.style_class for r in merged_runs if r.style_class)
        if class_counts:
            para_class = class_counts.most_common(1)[0][0]
            # Runs matching the para base don't need a span wrapper
            for r in merged_runs:
                if r.style_class == para_class:
                    r.style_class = ""

    return ParagraphInfo(
        index=para_index,
        page=page,
        runs=merged_runs,
        outline_level=outline_level,
        align=align,
        hyperlinks=merged_hyperlinks,
        inline_shapes=para_shapes,
        style_class=para_class,
    )


def _collect_run(
    r_el: ET.Element,
    para_rpr: ET.Element | None,
    url: str,
    raw_runs: list[tuple[RunInfo, dict[str, str], str]],
    para_shapes: list[InlineShapeInfo],
) -> None:
    """Collect a single w:r element into raw_runs and optionally para_shapes."""
    shape = _extract_image_from_run(r_el)
    if shape is not None:
        shape.run_index = len(raw_runs)
        para_shapes.append(shape)
    run = _parse_run(r_el, para_rpr)
    if run.text:
        props = _effective_rpr_props(r_el, para_rpr)
        raw_runs.append((run, props, url))


def _same_semantics(a: RunInfo, b: RunInfo) -> bool:
    """Check whether two RunInfo have identical semantic formatting."""
    return (
        a.bold == b.bold
        and a.italic == b.italic
        and a.underline == b.underline
        and a.subscript == b.subscript
        and a.superscript == b.superscript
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
    )


# ---------------------------------------------------------------------------
# Table parsing from OpenXML
# ---------------------------------------------------------------------------

def parse_table(
    tbl_el: ET.Element,
    table_index: int,
    page: int,
    heading_levels: dict[str, int],
    hyperlinks: dict[str, str],
    style_registry: StyleRegistry,
    start_para_index: int,
) -> tuple[TableInfo, int]:
    """Parse a w:tbl element into TableInfo.

    Each cell's w:p elements are parsed via parse_paragraph(), sharing the
    document-level style_registry.  Returns (table, next_para_index).
    """
    rows_el = tbl_el.findall("w:tr", NS)
    cells: list[list[CellInfo]] = []
    para_idx = start_para_index

    for tr in rows_el:
        row_cells: list[CellInfo] = []
        for tc in tr.findall("w:tc", NS):
            cell_paras: list[ParagraphInfo] = []
            for p in tc.findall("w:p", NS):
                para = parse_paragraph(
                    p, para_idx, page, heading_levels, hyperlinks, style_registry,
                )
                if para is not None:
                    cell_paras.append(para)
                para_idx += 1
            row_cells.append(CellInfo(paragraphs=cell_paras))
        cells.append(row_cells)

    max_cols = max((len(r) for r in cells), default=0)
    table = TableInfo(
        index=table_index,
        page=page,
        rows=len(cells),
        cols=max_cols,
        cells=cells,
    )
    return table, para_idx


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
    """Render paragraph runs with inline formatting, hyperlinks, images, and CSS span wrappers."""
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
            if run.style_class:
                rendered = f'<span class="{run.style_class}">{rendered}</span>'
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
    style_registry: StyleRegistry,
) -> str:
    """Build the final XML-like output from parsed page data."""
    lines: list[str] = ["<document>"]

    # Emit global style block
    style_block = style_registry.render_style_block()
    if style_block:
        lines.append(style_block)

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

            align_attr = ""
            if para.align and para.align != page_align:
                align_attr = f' align="{para.align}"'

            class_attr = f' class="{para.style_class}"' if para.style_class else ""

            if not text:
                # Empty paragraph → self-closing br with index
                lines.append(f'{indent}<br index="{para.index}"/>')
                continue

            close_to_level(level)

            if 0 <= level <= 8:
                display_level = level + 1  # 0-based to 1-based
                lines.append(
                    f'{indent}<heading index="{para.index}" '
                    f'level="{display_level}"{class_attr}{align_attr}>{text}'
                )
                stack.append(level)
                indent = "  " * (len(stack) + 2)
            else:
                lines.append(
                    f'{indent}<para index="{para.index}"{class_attr}{align_attr}>{text}</para>'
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
                    lines.append(f"{indent}    <td>")
                    for para in cell.paragraphs:
                        text = render_paragraph_html(para).strip()
                        class_attr = f' class="{para.style_class}"' if para.style_class else ""
                        if not text:
                            lines.append(f'{indent}      <br index="{para.index}"/>')
                        elif 0 <= para.outline_level <= 8:
                            display_level = para.outline_level + 1
                            lines.append(
                                f'{indent}      <heading index="{para.index}" '
                                f'level="{display_level}"{class_attr}>{text}'
                            )
                        else:
                            lines.append(
                                f'{indent}      <para index="{para.index}"{class_attr}>{text}</para>'
                            )
                    lines.append(f"{indent}    </td>")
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
                            style_registry,
                        )
                        if parsed:
                            paragraphs.append(parsed)

                    elif tag == "tbl":
                        tbl_idx += 1
                        table, para_idx = parse_table(
                            child, tbl_idx, page_num, heading_levels, hyperlinks,
                            style_registry, para_idx + 1,
                        )
                        tables.append(table)

                all_pages.append((page_num, paragraphs, tables))

            # Step 3: Build output
            return build_output(all_pages, style_registry)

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
