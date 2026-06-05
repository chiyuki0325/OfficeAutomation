"""Tool registration."""

from mcp.server.fastmcp import FastMCP

from .list_workspace import register as register_list_workspace
from .open_document import register as register_open_document
from .close_document import register as register_close_document
from .read_page import register as register_read_page
from .run_script import register as register_run_script
from .upload_file import register as register_upload_file


def register_all_tools(mcp: FastMCP, workspace: str) -> None:
    register_list_workspace(mcp, workspace)
    register_open_document(mcp, workspace)
    register_close_document(mcp, workspace)
    register_read_page(mcp, workspace)
    register_run_script(mcp, workspace)
    register_upload_file(mcp, workspace)
