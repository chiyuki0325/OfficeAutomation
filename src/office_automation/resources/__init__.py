"""Resource registration."""

from mcp.server.fastmcp import FastMCP

from .page_screenshot import register as register_page_screenshot
from .prompts import register as register_prompts


def register_all_resources(mcp: FastMCP, workspace: str) -> None:
    register_page_screenshot(mcp, workspace)
    register_prompts(mcp, workspace)
