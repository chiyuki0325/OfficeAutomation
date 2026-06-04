"""ListWorkspace tool — recursively list all files in the workspace."""

import json
import os
from pathlib import Path

from mcp.server.fastmcp import FastMCP


def register(mcp: FastMCP, workspace: str) -> None:
    @mcp.tool()
    def list_workspace() -> str:
        """List all files in the workspace directory recursively.

        Returns a JSON array of relative file paths.
        """
        ws = Path(workspace)
        files: list[str] = []
        for root, _dirs, filenames in os.walk(ws):
            for fname in filenames:
                full = Path(root) / fname
                files.append(str(full.relative_to(ws)))
        files.sort()
        return json.dumps(files, ensure_ascii=False)
