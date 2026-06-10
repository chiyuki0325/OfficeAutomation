"""OpenXML document parsing and rendering (platform-independent, stdlib only).

This package extracts, parses, and renders WordprocessingML Flat OPC
documents.  It has no COM or Windows dependency — testable on any platform
with just the Python standard library.
"""

from .constants import NS
from .flat_opc import _resolve_media_parts, parse_flat_opc, resolve_hyperlinks
from .paragraph import parse_paragraph
from .render import build_output
from .styles import StyleRegistry, resolve_heading_levels
from .table import parse_table
from .types import (
    CellInfo,
    FlatOpc,
    InlineShapeInfo,
    ParagraphInfo,
    RunInfo,
    TableInfo,
)
from .units import emu_to_pt, format_pt, half_points_to_pt, twips_to_pt

__all__ = [
    # Constants
    "NS",
    # Types
    "CellInfo",
    "FlatOpc",
    "InlineShapeInfo",
    "ParagraphInfo",
    "RunInfo",
    "TableInfo",
    # Flat OPC
    "_resolve_media_parts",
    "parse_flat_opc",
    "resolve_hyperlinks",
    # Parsing
    "parse_paragraph",
    "parse_table",
    # Rendering
    "build_output",
    "emu_to_pt",
    "format_pt",
    "half_points_to_pt",
    "twips_to_pt",
    # Styles
    "StyleRegistry",
    "resolve_heading_levels",
]
