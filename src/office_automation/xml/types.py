"""Data types for parsed OpenXML documents."""

from __future__ import annotations

import xml.etree.ElementTree as ET
from dataclasses import dataclass, field


@dataclass
class RunInfo:
    """A single text run with semantic formatting and an optional style class."""

    text: str
    bold: bool = False
    italic: bool = False
    underline: bool = False
    subscript: bool = False
    superscript: bool = False
    style_class: str = ""  # CSS class name; "" = inherits paragraph base


@dataclass
class InlineShapeInfo:
    """An inline image within a paragraph run."""

    run_index: int  # index within paragraph's run list
    rid: str
    width: int = 0  # EMU internally, rendered as pt
    height: int = 0  # EMU internally, rendered as pt


@dataclass
class ParagraphInfo:
    """A parsed paragraph with runs, formatting, and inline shapes."""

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
    """A parsed table with cells."""

    index: int
    page: int
    rows: int
    cols: int
    cells: list[list[CellInfo]]  # cells[row][col]


@dataclass
class FlatOpc:
    """Parsed Flat OPC package."""

    xml_parts: dict[str, ET.Element] = field(default_factory=dict)
    binary_parts: dict[str, tuple[str, bytes]] = field(
        default_factory=dict
    )  # name -> (content_type, data)
