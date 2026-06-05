"""Table parsing from OpenXML."""

from __future__ import annotations

import xml.etree.ElementTree as ET

from .constants import NS
from .paragraph import parse_paragraph
from .styles import StyleRegistry
from .types import CellInfo, TableInfo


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
            cell_paras: list = []
            for p in tc.findall("w:p", NS):
                para = parse_paragraph(
                    p,
                    para_idx,
                    page,
                    heading_levels,
                    hyperlinks,
                    style_registry,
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
