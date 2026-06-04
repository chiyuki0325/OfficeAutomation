"""Prompts resource — expose .md files from the prompts/ directory."""

from __future__ import annotations

from pathlib import Path

from mcp.server.fastmcp import FastMCP


def register(mcp: FastMCP, _workspace: str) -> None:
    # Locate prompts/ relative to this file (../../prompts)
    prompts_dir = Path(__file__).resolve().parent.parent.parent.parent / "prompts"

    if not prompts_dir.is_dir():
        return

    for md_file in sorted(prompts_dir.glob("*.md")):
        file_path = md_file

        def make_reader(fp: Path) -> str:
            return fp.read_text(encoding="utf-8")

        @mcp.resource(f"prompt://{md_file.name}")
        def read_prompt() -> str:
            """Read a prompt file."""
            return make_reader(file_path)
