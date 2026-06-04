"""Generate a document ID from a filename (without extension).

Rules:
1. Convert Chinese characters to pinyin (normal style, no tone)
2. Lowercase everything
3. Replace spaces with hyphens
4. Strip all non-alphanumeric characters except hyphens
5. Collapse multiple hyphens into one
6. Trim leading/trailing hyphens
"""

import re

from pypinyin import lazy_pinyin, Style


def generate_doc_id(name: str) -> str:
    """Generate a document ID from a filename."""
    converted = " ".join(lazy_pinyin(name, style=Style.NORMAL))
    result = converted.lower()
    result = re.sub(r"\s+", "-", result)
    result = re.sub(r"[^a-z0-9-]", "", result)
    result = re.sub(r"-+", "-", result)
    return result.strip("-")
