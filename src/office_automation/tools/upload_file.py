"""UploadFile tool — upload a file into the workspace."""

from __future__ import annotations

import base64
import json

from mcp.server.fastmcp import FastMCP
from mcp.types import CallToolResult, TextContent

from ..http_upload import _available_target, _clean_filename, _mime_type


def _text(text: str, *, error: bool = False) -> CallToolResult:
    return CallToolResult(
        content=[TextContent(type="text", text=text)],
        isError=error,
    )


def register(mcp: FastMCP, workspace: str) -> None:
    @mcp.tool()
    def upload_file(filename: str, content: str) -> CallToolResult:
        """Upload a small file into the flat workspace root.

        Args:
            filename: File name to write in the workspace root.
            content: Base64-encoded file content.
        """
        # Decode base64
        try:
            data = base64.b64decode(content, validate=True)
        except Exception:
            return _text("Error: content must be valid base64", error=True)

        clean_filename = _clean_filename(filename)
        target = _available_target(workspace, clean_filename)

        # Write file
        try:
            target.write_bytes(data)
        except OSError as err:
            return _text(f"Error writing file: {err}", error=True)

        stored_name = target.name
        result = {
            "filename": stored_name,
            "path": stored_name,
            "size": len(data),
            "mime_type": _mime_type(stored_name),
            "resource_uri": f"workspace-file://{stored_name}",
        }
        return _text(json.dumps(result, indent=2, ensure_ascii=False))
