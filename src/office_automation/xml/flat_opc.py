"""Flat OPC package parsing and relationship resolution."""

from __future__ import annotations

import base64
import xml.etree.ElementTree as ET

from .constants import NS
from .types import FlatOpc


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
                result.binary_parts[name] = (
                    content_type,
                    base64.b64decode(bin_data.text),
                )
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


def _resolve_media_parts(opc: FlatOpc) -> dict[str, str]:
    """Build rId -> media part name mapping from rels.

    Returns a mapping from relationship IDs to part names
    (e.g. ``rId7`` → ``"/word/media/image1.png"``).
    The caller is responsible for looking up binary data in
    ``opc.binary_parts``.
    """
    rels_el = opc.xml_parts.get("/word/_rels/document.xml.rels")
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
