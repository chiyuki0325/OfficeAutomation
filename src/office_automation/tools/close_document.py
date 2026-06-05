"""CloseDocument tool — close a Word document and release its COM reference."""

from __future__ import annotations

import json

from mcp.server.fastmcp import FastMCP
from mcp.types import CallToolResult, TextContent

from ..documents import document_manager


def _text(text: str, *, error: bool = False) -> CallToolResult:
    return CallToolResult(
        content=[TextContent(type="text", text=text)],
        isError=error,
    )


def register(mcp: FastMCP, _workspace: str) -> None:
    @mcp.tool()
    def close_document(document: str, save: bool) -> CallToolResult:
        """Close a Word document and release its COM reference.

        Args:
            document: Document ID (from OpenDocument).
            save: Whether to save changes before closing.

        Returns a confirmation message on success, or an error message.
        """
        if not document_manager.has(document):
            return _text(f'Error: document "{document}" is not open', error=True)

        try:
            name = document_manager.get_name(document)
            document_manager.close(document, save)
            data = json.dumps(
                {"id": document, "name": name, "saved": save},
                indent=2,
                ensure_ascii=False,
            )
            return _text(data)
        except Exception as err:
            # Even if COM close fails, remove the stale reference
            document_manager.remove(document)
            return _text(f"Error closing document: {err}", error=True)
