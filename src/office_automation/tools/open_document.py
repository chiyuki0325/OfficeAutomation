"""OpenDocument tool — open a Word document via COM and store its reference."""

import json
from pathlib import Path

import win32com.client
from mcp.server.fastmcp import FastMCP
from mcp.types import CallToolResult, TextContent

from ..doc_id import generate_doc_id
from ..documents import document_manager, is_early_binding
from ._security import safe_workspace_path


def _text(text: str, *, error: bool = False) -> CallToolResult:
    return CallToolResult(
        content=[TextContent(type="text", text=text)],
        isError=error,
    )


def _create_word_app() -> object:
    """Create a Word.Application COM object respecting the current binding mode."""
    if is_early_binding():
        return win32com.client.gencache.EnsureDispatch("Word.Application")
    return win32com.client.Dispatch("Word.Application")


def register(mcp: FastMCP, workspace: str) -> None:
    @mcp.tool()
    def open_document(path: str) -> CallToolResult:
        """Open a Word document and store its reference.

        Args:
            path: Relative path to the document within the workspace.

        Returns JSON with id, name, path on success, or an error message.
        """
        try:
            abs_path = safe_workspace_path(workspace, path)
        except ValueError as err:
            return _text(f"Error: {err}", error=True)

        # Validate file exists
        if not abs_path.exists():
            return _text(f"Error: file not found: {path}", error=True)
        if abs_path.is_dir():
            return _text(f"Error: {path} is a directory, not a file", error=True)

        # Derive document name and ID
        name = abs_path.stem
        doc_id = generate_doc_id(name)

        if document_manager.has(doc_id):
            return _text(f'Document "{name}" (id: {doc_id}) is already open')

        try:
            word = _create_word_app()
            word.Visible = True
            doc = word.Documents.Open(str(abs_path))
            document_manager.add(doc_id, name, doc)
            data = json.dumps({"id": doc_id, "name": name, "path": path}, indent=2, ensure_ascii=False)
            return _text(data)
        except Exception as err:
            return _text(f"Error opening document: {err}", error=True)
