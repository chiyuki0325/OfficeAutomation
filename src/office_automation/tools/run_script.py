"""RunScript tool — execute custom Python with access to doc (COM) and bench (storage)."""

from __future__ import annotations

import json
from typing import Any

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
    def run_script(document: str, script: str, freeze_screen: bool = True) -> CallToolResult:
        """Run custom Python with access to doc (Word COM object) and bench (per-document storage).

        Args:
            document: Document ID (from OpenDocument).
            script: Python code to execute. Available variables: doc, bench.
                    Set a variable named `result` to return a value.
            freeze_screen: Disable screen updating during execution for performance (default true).
        """
        doc = document_manager.get(document)
        if not doc:
            return _text(f'Error: document "{document}" not found. Use OpenDocument first.', error=True)

        bench = document_manager.get_bench(document)
        if bench is None:
            return _text(f'Error: bench not found for "{document}"', error=True)

        # Optionally freeze screen updating
        app = doc.Application
        prev_screen_updating = None
        if freeze_screen:
            prev_screen_updating = app.ScreenUpdating
            app.ScreenUpdating = False

        try:
            namespace: dict[str, Any] = {"doc": doc, "bench": bench, "result": None}
            exec(script, namespace)  # noqa: S102
            result = namespace.get("result")

            if result is not None:
                text = json.dumps(result, indent=2, default=str, ensure_ascii=False)
                return _text(text)
            return _text("(no return value — set `result` variable to return data)")
        except Exception as err:
            return _text(f"Script error: {err}", error=True)
        finally:
            if prev_screen_updating is not None:
                app.ScreenUpdating = prev_screen_updating
