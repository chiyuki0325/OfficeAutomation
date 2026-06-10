"""Unit conversion helpers for OpenXML values exposed in tool output."""

from __future__ import annotations


EMU_PER_PT = 12700
HALF_POINTS_PER_PT = 2
TWIPS_PER_PT = 20


def format_pt(value: float) -> str:
    """Format a point value for compact XML-like output."""
    rounded = round(value, 2)
    if rounded == int(rounded):
        return f"{int(rounded)}pt"
    return f"{rounded:.2f}".rstrip("0").rstrip(".") + "pt"


def emu_to_pt(value: int) -> str:
    """Convert English Metric Units to points."""
    return format_pt(value / EMU_PER_PT)


def half_points_to_pt(value: str) -> str:
    """Convert OpenXML half-point string values to points."""
    return format_pt(int(value) / HALF_POINTS_PER_PT)


def twips_to_pt(value: str) -> str:
    """Convert twentieths-of-a-point string values to points."""
    return format_pt(int(value) / TWIPS_PER_PT)
