"""DEPRECATED: Tracks which paragraph indices have been read for a document.

.. deprecated::
    ReadWindow is no longer used by read_page (now OpenXML-based).
    Kept for backward compatibility with any external consumers.
"""

import bisect


class ReadWindow:
    def __init__(self) -> None:
        self._indices: list[int] = []

    def add_batch(self, new_indices: list[int]) -> None:
        """Add multiple indices, inserting in sorted order with dedup."""
        for idx in new_indices:
            pos = bisect.bisect_left(self._indices, idx)
            if pos >= len(self._indices) or self._indices[pos] != idx:
                self._indices.insert(pos, idx)

    def has(self, index: int) -> bool:
        """Check if an index has been read. O(log n)."""
        pos = bisect.bisect_left(self._indices, index)
        return pos < len(self._indices) and self._indices[pos] == index

    def invalidate(self, from_index: int) -> int:
        """Remove index and all indices >= it. O(1) truncation.

        Returns the number of removed indices.
        """
        pos = bisect.bisect_left(self._indices, from_index)
        removed = len(self._indices) - pos
        self._indices = self._indices[:pos]
        return removed

    def list(self) -> list[int]:
        """List all read indices."""
        return list(self._indices)

    @property
    def size(self) -> int:
        """Count of read indices."""
        return len(self._indices)
