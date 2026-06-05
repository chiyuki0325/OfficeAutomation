"""Style resolution and CSS-like style registry."""

from __future__ import annotations

import xml.etree.ElementTree as ET
from dataclasses import dataclass, field

from .constants import NS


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
