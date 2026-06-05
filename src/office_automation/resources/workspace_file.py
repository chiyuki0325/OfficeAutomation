"""WorkspaceFile resource — serve workspace files via MCP resource protocol.

Files are returned as raw bytes with a guessed MIME type.  Binary content
stays out of the LLM context — only the resource URI is visible.
"""

from __future__ import annotations

import mimetypes
from pathlib import Path

from mcp.server.fastmcp import FastMCP

from ..tools._security import safe_workspace_path


def _guess_mime(path: str) -> str:
    mime, _ = mimetypes.guess_type(path)
    return mime or "application/octet-stream"


def register(mcp: FastMCP, workspace: str) -> None:

    @mcp.resource(
        "workspace-file://{path}",
        mime_type="application/octet-stream",
    )
    def workspace_file(path: str) -> bytes:
        """Read a workspace file as raw bytes.

        The MCP client can request this resource to download a file from the
        workspace.  The content is NOT injected into the LLM context — only
        the URI is visible to the model.

        Args:
            path: Relative path within the workspace.
        """
        target = safe_workspace_path(workspace, path)
        if target.is_dir():
            raise IsADirectoryError(f"{path!r} is a directory")
        return target.read_bytes()
