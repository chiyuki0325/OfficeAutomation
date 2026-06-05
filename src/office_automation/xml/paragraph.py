"""Paragraph parsing from OpenXML."""

from __future__ import annotations

import xml.etree.ElementTree as ET
from collections import Counter

from .constants import NS
from .runs import _collect_run, _same_semantics
from .styles import StyleRegistry
from .types import InlineShapeInfo, ParagraphInfo, RunInfo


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
