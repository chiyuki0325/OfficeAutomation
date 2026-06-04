"""RunScript tool — execute custom Python with access to doc (COM) and bench (storage)."""

from __future__ import annotations

import json
from typing import Any

from mcp.server.fastmcp import FastMCP

from ..documents import document_manager


def register(mcp: FastMCP, _workspace: str) -> None:
    @mcp.tool()
    def run_script(document: str, script: str) -> str:
        """Run custom Python with access to doc (Word COM object) and bench (per-document storage).

        Args:
            document: Document ID (from OpenDocument).
            script: Python code to execute. Available variables: doc, bench.
                    Set a variable named `result` to return a value.
        """
        doc = document_manager.get(document)
        if not doc:
            return f'Error: document "{document}" not found. Use OpenDocument first.'

        bench = document_manager.get_bench(document)
        if bench is None:
            return f'Error: bench not found for "{document}"'

        try:
            namespace: dict[str, Any] = {"doc": doc, "bench": bench, "result": None}
            exec(script, namespace)  # noqa: S102
            result = namespace.get("result")

            if result is not None:
                return json.dumps(result, indent=2, default=str, ensure_ascii=False)
            return "(no return value — set `result` variable to return data)"
        except Exception as err:
            return f"Script error: {err}"
