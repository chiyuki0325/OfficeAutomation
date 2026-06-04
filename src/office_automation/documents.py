"""Manages opened document references.

Documents are keyed by a generated ID (from generate_doc_id).
Each document has an associated ReadWindow and bench object.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from .read_window import ReadWindow


@dataclass
class DocumentEntry:
    name: str
    doc: Any  # Word COM object
    read_window: ReadWindow = field(default_factory=ReadWindow)
    bench: dict[str, Any] = field(default_factory=dict)


class DocumentManager:
    def __init__(self) -> None:
        self._docs: dict[str, DocumentEntry] = {}

    def add(self, doc_id: str, name: str, doc: Any) -> None:
        self._docs[doc_id] = DocumentEntry(name=name, doc=doc)

    def get(self, doc_id: str) -> Any | None:
        entry = self._docs.get(doc_id)
        return entry.doc if entry else None

    def get_name(self, doc_id: str) -> str | None:
        entry = self._docs.get(doc_id)
        return entry.name if entry else None

    def get_read_window(self, doc_id: str) -> ReadWindow | None:
        entry = self._docs.get(doc_id)
        return entry.read_window if entry else None

    def get_bench(self, doc_id: str) -> dict[str, Any] | None:
        entry = self._docs.get(doc_id)
        return entry.bench if entry else None

    def has(self, doc_id: str) -> bool:
        return doc_id in self._docs

    def list(self) -> list[dict[str, str]]:
        return [{"id": doc_id, "name": entry.name} for doc_id, entry in self._docs.items()]

    def remove(self, doc_id: str) -> bool:
        if doc_id in self._docs:
            del self._docs[doc_id]
            return True
        return False


# Singleton
document_manager = DocumentManager()
