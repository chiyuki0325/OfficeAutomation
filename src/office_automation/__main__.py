"""OfficeAutomation MCP server entry point."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from mcp.server.fastmcp import FastMCP

from .tools import register_all_tools
from .resources import register_all_resources


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="office-automation",
        description="MCP server for Office automation via COM",
    )
    parser.add_argument(
        "workspace",
        help="Workspace directory (required)",
    )
    parser.add_argument(
        "-H", "--host",
        default="127.0.0.1",
        help="Listen host (default: 127.0.0.1)",
    )
    parser.add_argument(
        "-p", "--port",
        type=int,
        default=3000,
        help="Listen port (default: 3000)",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    # Expand ~ and resolve
    ws = args.workspace
    if ws.startswith("~"):
        ws = str(Path.home() / ws[1:])
    workspace = str(Path(ws).resolve())

    if not Path(workspace).is_dir():
        print(f"Error: {workspace} is not a directory", file=sys.stderr)
        sys.exit(1)

    print(f"Workspace: {workspace}", file=sys.stderr)
    print(f"Listen:    {args.host}:{args.port}", file=sys.stderr)

    mcp = FastMCP("office-automation")
    register_all_tools(mcp, workspace)
    register_all_resources(mcp, workspace)

    mcp.run(transport="sse", host=args.host, port=args.port)


if __name__ == "__main__":
    main()
