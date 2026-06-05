"""UploadFile tool — upload a file into the workspace."""

from __future__ import annotations

import base64

from mcp.server.fastmcp import FastMCP
from mcp.types import CallToolResult, TextContent

from ._security import safe_workspace_path


def _text(text: str, *, error: bool = False) -> CallToolResult:
    return CallToolResult(
        content=[TextContent(type="text", text=text)],
        isError=error,
    )


def register(mcp: FastMCP, workspace: str) -> None:
    @mcp.tool()
    def upload_file(path: str, content: str) -> CallToolResult:
        """Upload a file into the workspace.

        Args:
            path: Relative path within the workspace to write.
            content: Base64-encoded file content.
        """
        try:
            target = safe_workspace_path(workspace, path)
        except ValueError as err:
            return _text(f"Error: {err}", error=True)

        # Decode base64
        try:
            data = base64.b64decode(content)
        except Exception:
            return _text("Error: content must be valid base64", error=True)

        # Ensure parent directory exists
        try:
            target.parent.mkdir(parents=True, exist_ok=True)
        except OSError as err:
            return _text(f"Error creating directory: {err}", error=True)

        # Write file
        try:
            target.write_bytes(data)
        except OSError as err:
            return _text(f"Error writing file: {err}", error=True)

        return _text(f"Uploaded {len(data)} bytes to {path}")
