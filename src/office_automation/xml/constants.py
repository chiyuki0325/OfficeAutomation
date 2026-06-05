"""OpenXML namespace constants and rPr filtering tag sets."""

from __future__ import annotations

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

# rPr child elements that do NOT affect visual rendering
_NON_RENDERING_RPR_TAGS = frozenset({"rPrChange", "ins", "del", "rStyle"})

# rPr child elements handled as semantic HTML tags (not CSS)
_SEMANTIC_RPR_TAGS = frozenset({"b", "bCs", "i", "iCs", "u", "vertAlign"})

# w:rFonts attributes that do NOT affect visual rendering
_NON_RENDERING_RFONTS_ATTRS = frozenset({"hint"})
