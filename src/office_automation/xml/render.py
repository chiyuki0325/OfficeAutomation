"""Output rendering — converts parsed data structures to the final XML-like string."""

from __future__ import annotations

import html as html_mod
from collections import Counter

from .runs import render_run_text
from .styles import StyleRegistry
from .types import InlineShapeInfo, ParagraphInfo, TableInfo
from .units import emu_to_pt


def render_paragraph_html(para: ParagraphInfo, document: str = "") -> str:
    """Render paragraph runs with inline formatting, hyperlinks, images, and CSS span wrappers.

    When ``document`` is non-empty, img tags get a ``src`` attribute:
    ``src="inline-shape://{document}/{rid}"``.  Otherwise falls back to a ``rid``
    attribute.  Width/height are rendered as point values.
    """
    # Build run_index -> shapes mapping
    shapes_by_run: dict[int, list[InlineShapeInfo]] = {}
    for shape in para.inline_shapes:
        shapes_by_run.setdefault(shape.run_index, []).append(shape)

    def _img_attrs(shape: InlineShapeInfo) -> str:
        """Build attributes string for an <img> tag."""
        if document:
            attrs = f'src="inline-shape://{document}/{shape.rid}"'
        else:
            attrs = f'rid="{shape.rid}"'
        if shape.width:
            attrs += f' width="{emu_to_pt(shape.width)}"'
        if shape.height:
            attrs += f' height="{emu_to_pt(shape.height)}"'
        return attrs

    parts: list[str] = []
    max_idx = max(
        len(para.runs),
        *(s.run_index + 1 for s in para.inline_shapes) if para.inline_shapes else [0],
    )

    for i in range(max_idx):
        # Emit images at this position
        for shape in shapes_by_run.get(i, []):
            parts.append(f"<img {_img_attrs(shape)}/>")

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
        parts.append(f"<img {_img_attrs(shape)}/>")

    return "".join(parts)


def build_output(
    pages: list[tuple[int, list[ParagraphInfo], list[TableInfo]]],
    style_registry: StyleRegistry,
    document: str = "",
) -> str:
    """Build the final XML-like output from parsed page data.

    ``document`` is threaded through to ``render_paragraph_html`` for
    generating img ``src`` URIs.
    """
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
            text = render_paragraph_html(para, document=document).strip()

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
                        text = render_paragraph_html(para, document=document).strip()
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
