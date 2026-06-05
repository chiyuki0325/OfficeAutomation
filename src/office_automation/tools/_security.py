"""Shared security helpers for filesystem operations."""

from __future__ import annotations

from pathlib import Path


def safe_workspace_path(workspace: str, user_path: str) -> Path:
    """Resolve *user_path* relative to *workspace* and verify no escape.

    Raises:
        ValueError: If the resolved path escapes the workspace directory.
    """
    ws = Path(workspace).resolve()
    target = (ws / user_path).resolve()
    try:
        target.relative_to(ws)
    except ValueError:
        raise ValueError(
            f"Path traversal denied: {user_path!r} escapes workspace {ws}"
        ) from None
    return target
