"""Manages opened document references.

Documents are keyed by a generated ID (from generate_doc_id).
Each document has an associated ReadWindow and bench object.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from .read_window import ReadWindow

# Word COM constants for SaveChanges
WD_SAVE_CHANGES = -1
WD_DO_NOT_SAVE_CHANGES = 0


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

    def close(self, doc_id: str, save: bool) -> None:
        """Close the document via COM and remove it from the manager.

        Args:
            doc_id: Document ID to close.
            save: Whether to save changes before closing.

        Raises:
            KeyError: If the document is not open.
        """
        entry = self._docs.get(doc_id)
        if not entry:
            raise KeyError(f'Document "{doc_id}" is not open')

        save_changes = WD_SAVE_CHANGES if save else WD_DO_NOT_SAVE_CHANGES
        entry.doc.Close(save_changes)
        del self._docs[doc_id]


# Singleton
document_manager = DocumentManager()

# ---------------------------------------------------------------------------
# COM binding mode
# ---------------------------------------------------------------------------

_early_binding = True  # default: use gencache.EnsureDispatch


def set_binding_mode(*, early: bool) -> None:
    """Set the COM binding mode.

    ``early=True`` (default) uses ``gencache.EnsureDispatch`` for early binding
    with cached type libraries.  ``early=False`` uses ``Dispatch`` for late
    binding via ``IDispatch`` only — slower, but avoids ``makepy`` side effects.
    """
    global _early_binding
    _early_binding = early


def is_early_binding() -> bool:
    """Return ``True`` if COM objects should use early binding."""
    return _early_binding
