"""Run-level parsing and rendering: property extraction, images, text output."""

from __future__ import annotations

import html as html_mod
import xml.etree.ElementTree as ET

from .constants import (
    NS,
    _NON_RENDERING_RFONTS_ATTRS,
    _NON_RENDERING_RPR_TAGS,
    _SEMANTIC_RPR_TAGS,
)
from .types import InlineShapeInfo, RunInfo
from .units import half_points_to_pt, twips_to_pt


_HALF_POINT_RPR_TAGS = {"kern", "position", "sz", "szCs"}
_TWIPS_RPR_TAGS = {"spacing"}


def _render_rpr_value(tag: str, value: str) -> str:
    """Render run property values, normalizing known dimensions to points."""
    try:
        if tag in _HALF_POINT_RPR_TAGS:
            return half_points_to_pt(value)
        if tag in _TWIPS_RPR_TAGS:
            return twips_to_pt(value)
    except ValueError:
        return value
    return value


# ---------------------------------------------------------------------------
# Property extraction
# ---------------------------------------------------------------------------


def color_to_hex(val: str) -> str:
    """Convert OpenXML hex color (RRGGBB) to #RRGGBB."""
    if not val or val == "auto":
        return ""
    return f"#{val}"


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
                props[local_tag] = _render_rpr_value(local_tag, val)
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
# Internal helpers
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


# ---------------------------------------------------------------------------
# Image extraction
# ---------------------------------------------------------------------------


def _extract_image_from_run(r_el: ET.Element) -> InlineShapeInfo | None:
    """Extract inline image info from a w:r element (w:drawing or w:pict).

    Width/height are kept internally as raw EMU from wp:extent.
    Falls back to a:ext (pic:spPr/a:xfrm) when wp:extent returns zeros.
    """
    # DrawingML (modern)
    drawing = r_el.find("w:drawing", NS)
    if drawing is not None:
        # Try wp:inline first, then wp:anchor
        for wp_tag in ("wp:inline", "wp:anchor"):
            wp = drawing.find(wp_tag, NS)
            if wp is not None:
                # Get extent (size in EMU) from wp:extent
                extent = wp.find("wp:extent", NS)
                width = 0
                height = 0
                if extent is not None:
                    width = int(extent.get("cx", "0"))
                    height = int(extent.get("cy", "0"))

                # Fallback: a:ext inside pic:spPr/a:xfrm
                if width == 0 and height == 0:
                    a_ext = wp.find(".//a:ext", NS)
                    if a_ext is not None:
                        width = int(a_ext.get("cx", "0"))
                        height = int(a_ext.get("cy", "0"))

                # Get rId from a:blip
                blip = wp.find(".//a:blip", NS)
                if blip is not None:
                    rid = blip.get(f"{{{NS['r']}}}embed", "")
                    if rid:
                        return InlineShapeInfo(
                            run_index=-1, rid=rid, width=width, height=height
                        )

    # VML (legacy)
    pict = r_el.find("w:pict", NS)
    if pict is not None:
        imagedata = pict.find(".//v:imagedata", NS)
        if imagedata is not None:
            rid = imagedata.get(f"{{{NS['r']}}}id", "")
            if rid:
                return InlineShapeInfo(run_index=-1, rid=rid)

    return None


# ---------------------------------------------------------------------------
# Run parsing
# ---------------------------------------------------------------------------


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


def _same_semantics(a: RunInfo, b: RunInfo) -> bool:
    """Check whether two RunInfo have identical semantic formatting."""
    return (
        a.bold == b.bold
        and a.italic == b.italic
        and a.underline == b.underline
        and a.subscript == b.subscript
        and a.superscript == b.superscript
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


# ---------------------------------------------------------------------------
# Run text rendering
# ---------------------------------------------------------------------------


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
