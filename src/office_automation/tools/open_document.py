"""OpenDocument tool — open a Word document via COM and store its reference."""

import json
from pathlib import Path

import win32com.client
from mcp.server.fastmcp import FastMCP

from ..doc_id import generate_doc_id
from ..documents import document_manager


def register(mcp: FastMCP, workspace: str) -> None:
    @mcp.tool()
    def open_document(path: str) -> str:
        """Open a Word document and store its reference.

        Args:
            path: Relative path to the document within the workspace.

        Returns JSON with id, name, path on success, or an error message.
        """
        abs_path = Path(workspace) / path

        # Validate file exists
        if not abs_path.exists():
            return f"Error: file not found: {path}"
        if abs_path.is_dir():
            return f"Error: {path} is a directory, not a file"

        # Derive document name and ID
        name = abs_path.stem
        doc_id = generate_doc_id(name)

        if document_manager.has(doc_id):
            return f'Document "{name}" (id: {doc_id}) is already open'

        try:
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = True
            doc = word.Documents.Open(str(abs_path))
            document_manager.add(doc_id, name, doc)
            return json.dumps({"id": doc_id, "name": name, "path": path}, indent=2, ensure_ascii=False)
        except Exception as err:
            return f"Error opening document: {err}"
